import { constants, copyFileSync, mkdirSync, rmSync } from 'node:fs';
import { join } from 'node:path';
import { identifyCfbDocument, type CfbDocumentFormat } from '../cfb/cfb-directory.js';
import { hasCfbSignature, CfbFile } from '../cfb/cfb-file.js';
import { CfbSource } from '../cfb/cfb-source.js';
import { digestLegacyFile, prepareLegacyContainer } from './legacy-container.js';
import { DocumentError } from '../errors.js';
import { corruptLegacy, encryptedLegacy, rejectLegacy } from './legacy-office-errors.js';
import { inspectPptRecords, PPT_COMPLETE_SLIDE_BUDGET, pptMappingUnavailable, readPptSlideMapping } from '../pptx/legacy-ppt.js';
import { PptOleEvidenceReader, type OriginalPptOleNames, type OriginalPptOlePlacement } from '../pptx/legacy-ppt-ole.js';
import { PPT_TEXT_EVIDENCE_VERSION, PptTextEvidenceReader, summarizeOriginalPptTextEvidence,
  type PptTextEvidence } from '../pptx/legacy-ppt-text.js';
import { inspectBiff } from '../xlsx/legacy-xls.js';
import type { DocumentConfig, Selection } from '../service-types.js';
import type { WorkerResult } from '../worker-types.js';

export function inspectDoc(file: CfbFile): void {
  const doc = file.stream('WordDocument');
  if (!doc || doc.size < 32) corruptLegacy('Word binary header is invalid.');
  const header = doc.read(0, 32);
  if (header.readUInt16LE(0) !== 0xa5ec) corruptLegacy('Word binary header is invalid.');
  const flags = header.readUInt16LE(10);
  if (flags & (0x0100 | 0x8000)) encryptedLegacy('Encrypted Word binary files are unsupported.');
  if (!file.stream(flags & 0x0200 ? '1Table' : '0Table')) corruptLegacy('Word binary table stream is missing.');
}

function inspectLegacy(file: CfbFile, config: DocumentConfig, pageLimit: boolean, selection?: Selection): WorkerResult {
  const format = identifyCfbDocument(file, true);
  const warnings = [...file.warnings];
  const result: WorkerResult = {
    format, pageCount: null, slideCount: null, hiddenSlides: [], locationKind: 'normalized-structural', warnings,
    legacyInspection: 'bounded-container-metadata', pageMapping: format === 'ppt' ? 'unavailable' : null,
  };
  if (format === 'doc') {
    inspectDoc(file);
  } else if (format === 'xls') {
    const { sheet } = selection ?? {};
    if (sheet !== undefined && (typeof sheet !== 'string' || !sheet || [...sheet].length > 31)) {
      rejectLegacy('invalid-sheet-name', 'Worksheet inspection requires an exact sheet name.', 'DOCUMENT_INVALID_ARGUMENT');
    }
    const workbook = file.stream('Workbook');
    const book = file.stream('Book');
    const stream = workbook ?? book;
    if (!stream) corruptLegacy('BIFF workbook stream is missing.');
    if (sheet !== undefined && workbook && book) {
      inspectBiff(stream, Number.MAX_SAFE_INTEGER);
      rejectLegacy('worksheet-mapping-unavailable', 'The active BIFF workbook globals could not be verified.',
        'DOCUMENT_PAGE_MAPPING_UNAVAILABLE');
    }
    const inventory = inspectBiff(stream, Number.MAX_SAFE_INTEGER, sheet);
    if (!(workbook && book)) Object.assign(result, inventory);
  } else {
    const stream = file.stream('PowerPoint Document');
    if (!stream) corruptLegacy('PowerPoint record stream is missing.');
    const current = file.stream('Current User');
    inspectPptRecords(stream, current);
    try {
      Object.assign(result, readPptSlideMapping(stream, current, pageLimit ? config.maxDocumentPages : PPT_COMPLETE_SLIDE_BUDGET, pageLimit));
    } catch (error) {
      if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_PAGE_MAPPING_UNAVAILABLE') throw error;
      warnings.push('Live PPT source order or hidden-slide metadata could not be verified; source-slide image mapping is unavailable.');
    }
  }
  return result;
}

function openLegacy(file: string, config: DocumentConfig, writable = false): CfbFile {
  const input = new CfbSource(file, 'streams', config.maxInputBytes, writable);
  try {
    if (!hasCfbSignature(input.read(0, Math.min(8, input.size)))) {
      rejectLegacy('type-mismatch', 'Document signature does not match a supported format.', 'DOCUMENT_TYPE_MISMATCH');
    }
    return new CfbFile(input, { maxEntries: config.maxArchiveEntries });
  } catch (error) {
    input.close();
    throw error;
  }
}

export interface OriginalPptEvidence extends PptTextEvidence {
  ole?: { placements: OriginalPptOlePlacement[]; issues: string[]; names?: OriginalPptOleNames };
}

export function readOriginalPptTextEvidence(
  source: string, config: DocumentConfig, selectedPages?: readonly number[], includeOle = false, discoverOleNames = false,
): OriginalPptEvidence | undefined {
  const file = openLegacy(source, config);
  try {
    const stream = file.stream('PowerPoint Document');
    if (!stream) return;
    const current = file.stream('Current User');
    inspectPptRecords(stream, current);
    const reader = new PptTextEvidenceReader(stream, selectedPages);
    const ole = includeOle ? new PptOleEvidenceReader(stream,
      Math.min(config.maxArtifactBytes ?? config.maxInputBytes, config.maxInputBytes), selectedPages, discoverOleNames) : undefined;
    const mapping = readPptSlideMapping(stream, current, config.maxDocumentPages, false, undefined, {
      document(document, children, persisted) {
        reader.document(document, children);
        ole?.document(document, children, persisted);
      },
      slide(identity, slide, outline, children) {
        reader.slide(identity, slide, outline, children);
        ole?.slide(identity, slide, outline, children);
      },
    });
    if (mapping.truncatedSlideCount && !selectedPages) reader.issues.add('slide-mapping-budget');
    if (selectedPages?.some(page => page > mapping.slideCount)) reader.issues.add('selected-slide-unavailable');
    return {
      version: PPT_TEXT_EVIDENCE_VERSION, stream: 'PowerPoint Document', document: reader.documentRecord!,
      sourceSha256: digestLegacyFile(source, config.maxInputBytes),
      status: reader.issues.size ? 'partial' : 'complete', issues: [...reader.issues].sort(),
      liveSlideCount: mapping.liveSlideCount, fonts: reader.fonts, slides: reader.slides,
      ...(ole && { ole: { placements: ole.placements, issues: [...ole.issues].sort(),
        ...(discoverOleNames && { names: ole.names(mapping.truncatedSlideCount === 0) }) } }),
    };
  } catch (error) {
    if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_PAGE_MAPPING_UNAVAILABLE') throw error;
    return;
  } finally {
    file.close();
  }
}

function prepareSlidePdf(source: string, outputDir: string | undefined, config: DocumentConfig, inspection: WorkerResult): WorkerResult {
  if (inspection.pageMapping !== 'source-order-verified') pptMappingUnavailable();
  const sourceSha256 = digestLegacyFile(source, config.maxInputBytes);
  if (!inspection.hiddenSlides?.length) return { ...inspection, sourceSha256 };
  if (!outputDir) throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'A prepared artifact directory is required.');
  mkdirSync(outputDir, { recursive: true, mode: 0o700 });
  const name = 'visible.ppt';
  const target = join(outputDir, name);
  copyFileSync(source, target, constants.COPYFILE_EXCL);
  let complete = false;
  try {
    if (digestLegacyFile(target, config.maxInputBytes) !== sourceSha256) pptMappingUnavailable();
    const copy = openLegacy(target, config, true);
    try {
      const stream = copy.stream('PowerPoint Document');
      if (!stream) pptMappingUnavailable();
      const current = copy.stream('Current User');
      const offsets: number[] = [];
      const before = readPptSlideMapping(stream, current, PPT_COMPLETE_SLIDE_BUDGET, true, offsets);
      if (before.hiddenSlides.join() !== inspection.hiddenSlides.join() || offsets.length !== new Set(offsets).size) pptMappingUnavailable();
      for (const offset of offsets) {
        const bit = stream.read(offset, 1);
        bit[0] = bit[0]! & ~4;
        stream.write(offset, bit);
      }
      const after = readPptSlideMapping(stream, current, PPT_COMPLETE_SLIDE_BUDGET, true);
      if (after.hiddenSlides.length || before.slideCount !== after.slideCount ||
        before.sourceSlideOrder!.some((slide, index) => slide.slideId !== after.sourceSlideOrder![index]?.slideId ||
          slide.persistId !== after.sourceSlideOrder![index]?.persistId)) pptMappingUnavailable();
    } finally {
      copy.close();
    }
    const preparedSha256 = digestLegacyFile(target, config.maxInputBytes);
    complete = true;
    return { ...inspection, sourceSha256, preparedSha256, artifacts: { source: name } };
  } finally {
    if (!complete) rmSync(target, { force: true });
  }
}

export async function legacyOfficeOperation(
  op: 'inspect' | 'prepare_legacy' | 'prepare_slide_pdf', source: string, format: CfbDocumentFormat,
  outputDir: string | undefined, config: DocumentConfig, pageLimit: boolean, selection?: Selection, page?: number,
): Promise<WorkerResult> {
  if (op === 'prepare_legacy') return prepareLegacyContainer(source, format, outputDir, config);
  const file = openLegacy(source, config);
  let inspection: WorkerResult;
  try {
    inspection = inspectLegacy(file, config, pageLimit && op !== 'prepare_slide_pdf', selection);
  } finally {
    file.close();
  }
  if (op === 'prepare_slide_pdf') return prepareSlidePdf(source, outputDir, config, inspection);
  if (format === 'ppt' && inspection.format === 'ppt' && page !== undefined) {
    if (!Number.isSafeInteger(page) || page < 1) throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'Select a positive slide number.');
    const evidence = readOriginalPptTextEvidence(source, config, [page], true);
    if (evidence) {
      const { ole, ...text } = evidence;
      inspection.pptTextEvidence = summarizeOriginalPptTextEvidence(text);
      if (ole) inspection.pptOleEvidence = { issues: ole.issues,
        placements: ole.placements.map(({ data, ...placement }) => ({ ...placement, ...(data && { bytes: data.length }) })) };
    }
  }
  return inspection;
}
