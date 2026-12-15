import { createHash } from 'node:crypto';
import { join } from 'node:path';
import { readArtifact } from '../cache.js';
import type { DocumentService } from '../document-service.js';
import { DocumentError } from '../errors.js';
import type { ParseMetadata, Selection, Source, SourceSnapshot } from '../service-types.js';
import type { WorkerResult } from '../worker-types.js';
import { WORKSHEET_REVEAL_SCHEMA } from './worksheet-reveal.js';

type RangePreparation = Pick<DocumentService, 'config' | 'workbookWorker' | 'inspectWorker' | 'normalize' | 'prepareLegacySnapshot' | 'preparationWarnings'>;

function worksheetIdentity(inspection: WorkerResult, format: string, sheet: string) {
  const worksheet = inspection.worksheet as { name?: unknown; type?: unknown; state?: unknown; order?: unknown } | null | undefined;
  if (worksheet === null) throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'Requested sheet does not exist. Use an exact name from the workbook inventory.', { stage: 'inspect', reason: 'sheet-not-found' });
  if (inspection.format !== format || worksheet?.name !== sheet || worksheet.type !== 'worksheet' ||
    typeof worksheet.order !== 'number' || !Number.isSafeInteger(worksheet.order) || worksheet.order < 1 ||
    (worksheet.state !== 'visible' && worksheet.state !== 'hidden' && worksheet.state !== 'veryHidden')) {
    throw new DocumentError('DOCUMENT_PAGE_MAPPING_UNAVAILABLE', 'The requested sheet identity and visibility could not be verified.',
      { stage: 'inspect', reason: 'worksheet-mapping-unavailable' });
  }
  return { state: worksheet.state, order: worksheet.order };
}

function invalidPreparation(): never {
  throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Worksheet image preparation did not deliver verified source and artifact metadata.', { stage: 'inspect' });
}

function verification(inspection: WorkerResult, snapshot: SourceSnapshot, imported: ReturnType<typeof worksheetIdentity>) {
  const value = inspection.worksheetRenderPreparation;
  if (!value || typeof value !== 'object' || Array.isArray(value)) return invalidPreparation();
  const preparation = value as Record<string, unknown>;
  const { schema, hiddenSheetRevealed, revealedRowRecords, revealedColumnSpans, defaultRowsHidden, defaultColumnsHidden, worksheetFilterRemoved } = preparation;
  if (schema !== WORKSHEET_REVEAL_SCHEMA || hiddenSheetRevealed !== (imported.state !== 'visible') ||
    typeof revealedRowRecords !== 'number' || !Number.isSafeInteger(revealedRowRecords) || revealedRowRecords < 0 ||
    typeof revealedColumnSpans !== 'number' || !Number.isSafeInteger(revealedColumnSpans) || revealedColumnSpans < 0 ||
    typeof defaultRowsHidden !== 'boolean' || typeof defaultColumnsHidden !== 'boolean' || typeof worksheetFilterRemoved !== 'boolean' ||
    inspection.sourceSha256 !== snapshot.hash) return invalidPreparation();
  return { schema, hiddenSheetRevealed, revealedRowRecords, revealedColumnSpans, defaultRowsHidden, defaultColumnsHidden, worksheetFilterRemoved };
}

export async function prepareWorksheetRaster(service: RangePreparation, source: Source, snapshot: SourceSnapshot, format: string,
  selection: Selection & { sheet: string }, signal: AbortSignal) {
  const workerOptions = { signal, timeoutMs: service.config.totalTimeoutMs };
  const { sheet } = selection;
  let legacy: WorkerResult | undefined;
  let legacyIdentity: ReturnType<typeof worksheetIdentity> | undefined;
  let workbook: SourceSnapshot = snapshot;
  let normalization: ParseMetadata | undefined;
  if (format === 'xls') {
    const original = await service.prepareLegacySnapshot(snapshot, format, signal);
    legacy = await service.inspectWorker(format).request('inspect', { source: original.file, format, selection, config: service.config }, workerOptions);
    legacyIdentity = worksheetIdentity(legacy, format, sheet);
    const normalized = await service.normalize(snapshot, source, format, signal);
    normalization = normalized.manifest;
    workbook = { ...original, ...normalized };
  }
  const outputDir = join(snapshot.directory, 'prepared-range');
  const inspection = await service.workbookWorker.request('prepare_range', {
    source: workbook.file, outputDir, format: 'xlsx', selection, config: service.config,
  }, workerOptions);
  const imported = worksheetIdentity(inspection, 'xlsx', sheet);
  const sourceSheet = legacyIdentity ?? imported;
  if ((sourceSheet.state === 'visible') !== (imported.state === 'visible') || sourceSheet.order !== imported.order) {
    throw new DocumentError('DOCUMENT_PAGE_MAPPING_UNAVAILABLE', 'Workbook normalization changed the selected sheet order or visibility.',
      { stage: 'inspect', reason: 'worksheet-mapping-unavailable' });
  }
  const preparation = verification(inspection, workbook, imported);
  const changed = preparation.hiddenSheetRevealed || preparation.revealedRowRecords || preparation.revealedColumnSpans ||
    preparation.defaultRowsHidden || preparation.defaultColumnsHidden || preparation.worksheetFilterRemoved;
  let rasterSource = workbook;
  if (changed) {
    const fileName = inspection.artifacts?.source;
    if (fileName !== 'visible.xlsx' || typeof inspection.preparedSha256 !== 'string') return invalidPreparation();
    const bytes = await readArtifact(outputDir, fileName, service.config.maxInputBytes);
    if (createHash('sha256').update(bytes).digest('hex') !== inspection.preparedSha256) return invalidPreparation();
    rasterSource = { ...workbook, file: join(outputDir, fileName), hash: inspection.preparedSha256 };
  } else if (inspection.preparedSha256 !== undefined || inspection.artifacts?.source !== undefined) return invalidPreparation();
  return { rasterSource,
    metadata: { worksheetVisibility: sourceSheet.state, sourceWorksheetOrder: sourceSheet.order,
      worksheetRenderPreparation: { ...preparation, sourceSha256: snapshot.hash, inputSha256: workbook.hash, renderedSha256: rasterSource.hash },
      ...(normalization ? { normalization } : {}), ...(workbook.containerPreparation ? { containerPreparation: workbook.containerPreparation } : {}) },
    warnings: [...(legacy?.warnings ?? []), ...(normalization?.warnings ?? []), ...(inspection.warnings ?? []),
      ...service.preparationWarnings(workbook.containerPreparation)] };
}
