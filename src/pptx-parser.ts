import { mkdir } from 'node:fs/promises';
import { DocumentError } from './errors.js';
import { PptxArtifacts } from './pptx-artifacts.js';
import { PptxEmbeddedWords } from './pptx-embedded-word.js';
import { PPTX_MAPPING_VERSION, PptxPackage } from './pptx-package.js';
import { PptxPictures } from './pptx-pictures.js';
import { PPTX_SERIALIZER_VERSION } from './pptx-serializer.js';
import { PptxSlideReader } from './pptx-slide-reader.js';
import { fillPptxTableCells } from './pptx-table-fill.js';
import type { DocumentConfig } from './service-types.js';
import type { WorkerResult } from './worker-types.js';

export type PptxSelection = { start?: number; end?: number } | { pages: readonly number[] };

function selectedSlides(count: number, selection?: PptxSelection): number[] {
  if (selection && 'pages' in selection) {
    const pages = selection.pages;
    if (Array.isArray(pages) && pages.length && pages.length <= count && pages.every((page, index) =>
      Number.isSafeInteger(page) && page >= 1 && page <= count && (index === 0 || page > pages[index - 1]!))) return [...pages];
  } else {
    const start = selection?.start ?? 1, end = selection?.end ?? selection?.start ?? count;
    if (Number.isSafeInteger(start) && Number.isSafeInteger(end) && start >= 1 && start <= end && end <= count) {
      return Array.from({ length: end - start + 1 }, (_, index) => start + index);
    }
  }
  throw new DocumentError('DOCUMENT_PAGE_OUT_OF_RANGE', `Presentation slide selection must be between 1 and ${count}.`,
    { stage: 'parse', backend: 'native-pptx' });
}

export async function parsePresentation(source: string, outputDir: string, config: DocumentConfig, fingerprint: string,
  selection?: PptxSelection, signal?: AbortSignal): Promise<WorkerResult> {
  if (!Number.isSafeInteger(config.maxLineChars) || config.maxLineChars < 2) {
    throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'Presentation line limit must be an integer of at least 2 characters.',
      { stage: 'parse', backend: 'native-pptx' });
  }
  const pkg = await PptxPackage.open(source, config, signal);
  const { slides, liveSlideCount } = pkg.directory, pageCount = slides.length;
  const truncatedSlideCount = liveSlideCount - pageCount;
  const pages = selectedSlides(pageCount, selection);
  const hiddenSlides: number[] = [];
  await mkdir(outputDir, { recursive: true });
  const output = await PptxArtifacts.open(outputDir, config);
  const pictures = new PptxPictures(pkg.archive, config, signal);
  try {
    const reader = new PptxSlideReader(pkg, pictures, new PptxEmbeddedWords(pkg, config, signal));
    for (const number of pages) {
      pkg.check();
      const { page, structure, items } = await reader.read(number, slides[number - 1]!);
      if (page.hidden) hiddenSlides.push(number);
      const { sources } = fillPptxTableCells(structure);
      await output.append(page, structure, items, new Set(sources));
    }
    if (truncatedSlideCount) reader.warnings.add(
      `Presentation lists ${liveSlideCount} source slides; the first ${pageCount} are recorded in source order and ${truncatedSlideCount} are omitted by the slide budget.`);
    const { alternateCount, mathCount, mathPartial } = reader.compatibility;
    const audit = reader.compatibility.orderedAudit(pkg.archive.physicalNames);
    for (const entry of audit.alerts ?? []) reader.warnings.add(`${entry.code}: ${JSON.stringify(entry)}`);
    if (alternateCount || mathCount || mathPartial || reader.shapeGrids) reader.warnings.add(
      `PPTX reading normalized ${alternateCount} AlternateContent branch(es) and ${mathCount} Office Math object(s) (${mathPartial} partial math conversion(s)), and detected ${reader.shapeGrids} grouped text table(s).`);
    if (!output.hasSourceReadings) reader.warnings.add('No structural text was extracted. Slide image evidence can help confirm the source content.');
    const remaining = await output.finish(audit);
    const manifest = await pictures.write(outputDir, remaining);
    if (manifest) output.names.pictures = manifest;
    pkg.check();
    return { artifacts: output.names, format: 'pptx', pageCount, slideCount: pageCount, liveSlideCount, truncatedSlideCount,
      mappingVersion: PPTX_MAPPING_VERSION, pageMapping: truncatedSlideCount ? 'truncated' : 'source-order-verified', hiddenSlides,
      ...(selection && { selectedSlides: pages }),
      page: selection && pages.length === 1 ? pages[0] : null, pageKind: selection && pages.length === 1 ? 'slide' : null, locationKind: 'slide',
      profile: selection ? 'presentation-slide-selection-v1' : 'whole-document-1', processing: 'complete', totalLines: output.totalLines,
      coverage: { body: 'parser-success', furniture: reader.layers.has('furniture') ? 'extracted' : 'not-extracted',
        notes: reader.layers.has('notes') ? 'extracted' : 'not-extracted', visualObjects: 'placeholders', quality: 'unknown' },
      warnings: [...reader.warnings].sort(), parserFingerprint: fingerprint, serializerVersion: PPTX_SERIALIZER_VERSION,
    };
  } finally {
    pictures.dispose();
    await output.close();
  }
}
