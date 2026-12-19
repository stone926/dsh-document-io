import { mkdir, readFile } from 'node:fs/promises';
import { identifyCfbDocument } from '../cfb/cfb-directory.js';
import { DocumentError } from '../errors.js';
import { openOfficeCompound } from '../office/legacy-container.js';
import type { DocumentConfig } from '../service-types.js';
import type { WorkerResult } from '../worker-types.js';
import { binaryDirectory } from './ppt-binary-directory.js';
import { BinarySlideReader } from './ppt-binary-reader.js';
import { PptxArtifacts } from './pptx-artifacts.js';
import { PptxOleDocuments } from './pptx-ole-documents.js';
import { selectedSlides, type PptxSelection } from './pptx-parser.js';
import { PptxPictures } from './pptx-pictures.js';

export async function parseBinaryPresentation(source: string, outputDir: string, config: DocumentConfig,
  fingerprint: string, selection?: PptxSelection, embeddedDepth = 0): Promise<WorkerResult> {
  const file = openOfficeCompound(await readFile(source), config);
  try {
    if (identifyCfbDocument(file, true) !== 'ppt') throw new DocumentError('DOCUMENT_TYPE_MISMATCH', 'Expected a binary presentation.');
    const requested = selection && ('pages' in selection ? [...selection.pages] : selection.start &&
      (!selection.end || selection.end === selection.start) ? [selection.start] : undefined);
    const directory = binaryDirectory(file, config, requested);
    const { pageCount, liveSlideCount, truncatedSlideCount, hiddenSlides, pageMapping } = directory.mapping;
    const pages = selectedSlides(pageCount, selection);
    await mkdir(outputDir, { recursive: true });
    const output = await PptxArtifacts.open(outputDir, config);
    const pictures = new PptxPictures(directory.figures, config);
    try {
      const embedded = new PptxOleDocuments(undefined, config, outputDir, bytes => output.reserveEmbedded(bytes), embeddedDepth);
      const reader = new BinarySlideReader(directory, pictures, embedded, config);
      for (const number of pages) {
        const { page, structure, items } = await reader.read(number);
        await output.append(page, structure, items, new Set());
      }
      if (truncatedSlideCount) reader.warnings.add(
        `Presentation lists ${liveSlideCount} source slides; the first ${pageCount} are recorded in source order and ${truncatedSlideCount} are omitted by the slide budget.`);
      const issues = [...new Set([...directory.text.issues, ...directory.notes.issues, ...directory.ole.issues])].sort();
      const remaining = await output.finish({ binary: { document: directory.text.documentRecord,
        issues, fonts: directory.text.fonts, objects: reader.audit } });
      const manifest = await pictures.write(outputDir, remaining);
      if (manifest) output.names.pictures = manifest;
      const embeddedManifest = await embedded.write(async () => {
        const names = directory.ole.names(!truncatedSlideCount);
        return names.complete ? [...names.placements.values()] : undefined;
      });
      if (embeddedManifest) output.names.embeddedDocuments = embeddedManifest;
      const checked = new Set(pages);
      return { artifacts: output.names, format: 'ppt', pageCount, slideCount: pageCount, liveSlideCount, truncatedSlideCount,
        pageMapping, hiddenSlides: hiddenSlides.filter(n => checked.has(n)),
        ...(selection && { selectedSlides: pages }),
        page: selection && pages.length === 1 ? pages[0] : null, pageKind: selection && pages.length === 1 ? 'slide' : null,
        locationKind: 'slide', processing: 'complete', totalLines: output.totalLines,
        coverage: { source: 'PowerPoint Document', body: issues.length ? 'partial' : 'parser-success',
          notes: reader.hasNotes ? 'extracted' : 'not-extracted', issues, visualObjects: 'selected OfficeArt shapes and source records' },
        warnings: [...file.warnings, ...reader.warnings].sort(), parserFingerprint: fingerprint };
    } finally {
      pictures.dispose();
      await output.close();
    }
  } finally { file.close(); }
}
