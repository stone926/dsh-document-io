import { mkdir } from 'node:fs/promises';
import { DocumentError, isSourceFailure } from '../errors.js';
import { MAX_EMBEDDED_OFFICE_DEPTH } from '../office/embedded-office-artifacts.js';
import { readOriginalPptTextEvidence } from '../office/legacy-office.js';
import type { OriginalPptOlePlacement } from './legacy-ppt-ole.js';
import { summarizeOriginalPptTextEvidence } from './legacy-ppt-text.js';
import { PptxArtifacts } from './pptx-artifacts.js';
import { PptxEmbeddedWords } from './pptx-embedded-word.js';
import { PptxOleDocuments } from './pptx-ole-documents.js';
import { PptxOleMath } from './pptx-ole-math.js';
import { PPTX_MAPPING_VERSION, PptxPackage } from './pptx-package.js';
import { PptxPictures } from './pptx-pictures.js';
import { PPTX_SERIALIZER_VERSION } from './pptx-serializer.js';
import { PptxSlideReader } from './pptx-slide-reader.js';
import { fillPptxTableCells } from './pptx-table-fill.js';
import type { DocumentConfig } from '../service-types.js';
import type { OriginalPptSource, WorkerResult } from '../worker-types.js';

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

function inspectOriginalPpt(original: OriginalPptSource, config: DocumentConfig, pages: readonly number[], names: boolean) {
  try {
    return { evidence: readOriginalPptTextEvidence(original.file, config, pages, true, names) };
  } catch (error) {
    if (!(error instanceof DocumentError) || !isSourceFailure(error.code, error.reason)) throw error;
    return { failure: error.code };
  }
}

export async function parsePresentation(source: string, outputDir: string, config: DocumentConfig, fingerprint: string,
  selection?: PptxSelection, signal?: AbortSignal, original?: OriginalPptSource, embeddedDepth = 0): Promise<WorkerResult> {
  if (!Number.isSafeInteger(config.readMaxLineLength) || config.readMaxLineLength < 2) {
    throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'Presentation line limit must be an integer of at least 2 characters.',
      { stage: 'parse', backend: 'native-pptx' });
  }
  const pkg = await PptxPackage.open(source, config, signal);
  const { slides, liveSlideCount } = pkg.directory, pageCount = slides.length;
  const truncatedSlideCount = liveSlideCount - pageCount;
  const pages = selectedSlides(pageCount, selection);
  const maxEmbeddedDepth = config.maxEmbeddedDepth ?? MAX_EMBEDDED_OFFICE_DEPTH;
  const originalResult = original && inspectOriginalPpt(original, config, pages, embeddedDepth < maxEmbeddedDepth);
  const originalText = originalResult?.evidence;
  if (original && originalText && originalText.sourceSha256 !== original.sha256) {
    throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Original presentation snapshot failed its source identity check.', { stage: 'inspect' });
  }
  const matchingSlideCounts = originalText?.liveSlideCount === liveSlideCount;
  const originalNames = matchingSlideCounts ? originalText?.ole?.names : undefined;
  const originalSlides = new Map(matchingSlideCounts ? originalText!.slides.map(slide => [slide.order, slide]) : []);
  const originalOle = new Map<number, OriginalPptOlePlacement[]>();
  if (matchingSlideCounts) for (const placement of originalText?.ole?.placements ?? []) {
    const placements = originalOle.get(placement.slide.order) ?? [];
    placements.push(placement);
    originalOle.set(placement.slide.order, placements);
  }
  const hiddenSlides: number[] = [];
  await mkdir(outputDir, { recursive: true });
  const output = await PptxArtifacts.open(outputDir, config);
  const pictures = new PptxPictures(pkg.archive, config, signal);
  try {
    const embeddedDocuments = new PptxOleDocuments(pkg, config, outputDir, bytes => output.reserveEmbedded(bytes), embeddedDepth, signal, Boolean(original));
    const reader = new PptxSlideReader(pkg, pictures, new PptxEmbeddedWords(pkg, config, signal), new PptxOleMath(pkg, config, Boolean(original)),
      embeddedDocuments, Boolean(original), config);
    for (const number of pages) {
      pkg.check();
      const originalSlide = originalSlides.get(number);
      const { page, structure, items, equationPreviews } = await reader.read(number, slides[number - 1]!,
        originalSlide && { slide: originalSlide, fonts: originalText!.fonts, ole: originalOle.get(number), oleNames: originalNames?.placements });
      if (page.hidden) hiddenSlides.push(number);
      const { sources } = fillPptxTableCells(structure, equationPreviews, Boolean(originalSlide));
      const suppressed = new Set(sources);
      for (const previewRef of equationPreviews.values()) suppressed.add(previewRef);
      for (const table of structure.tables) for (const { picture } of table.formulaPreviews ?? []) suppressed.add(picture);
      await output.append(page, structure, items, suppressed);
    }
    if (truncatedSlideCount) reader.warnings.add(
      `Presentation lists ${liveSlideCount} source slides; the first ${pageCount} are recorded in source order and ${truncatedSlideCount} are omitted by the slide budget.`);
    const { alternateCount, mathCount, mathPartial } = reader.compatibility;
    const audit = reader.compatibility.orderedAudit(pkg.archive.physicalNames);
    const ole = originalText?.ole;
    const originalPptText = original && (originalText
      ? { ...summarizeOriginalPptTextEvidence(originalText), normalizedSlideCount: liveSlideCount, matchingSlideCounts }
      : { status: 'unavailable', sourceSha256: original.sha256, reason: originalResult?.failure ?? 'live-slide-evidence-unavailable' });
    const originalPptOle = ole && (ole.placements.length || ole.issues.length) ? {
      originalObjectCount: ole.placements.length, issues: ole.issues, placements: reader.originalOleAudit,
    } : undefined;
    for (const entry of reader.compatibility.readingAlerts()) reader.warnings.add(`${entry.code}: ${JSON.stringify(entry)}`);
    if (alternateCount || mathCount || mathPartial || reader.shapeGrids) reader.warnings.add(
      `PPTX reading normalized ${alternateCount} AlternateContent branch(es) and ${mathCount} Office Math object(s) (${mathPartial} partial math conversion(s)), and detected ${reader.shapeGrids} grouped text table(s).`);
    if (!output.hasSourceReadings) reader.warnings.add('No structural text was extracted. Slide image evidence can help confirm the source content.');
    const remaining = await output.finish(
      { ...audit, ...(originalPptText && { originalPptText }), ...(originalPptOle && { originalPptOle }) },
      pkg.directory.sections,
    );
    const manifest = await pictures.write(outputDir, remaining);
    if (manifest) output.names.pictures = manifest;
    const embeddedManifest = await embeddedDocuments.write(original && (async () =>
      originalNames?.complete ? [...originalNames.placements.values()] : undefined));
    if (embeddedManifest) output.names.embeddedDocuments = embeddedManifest;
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
