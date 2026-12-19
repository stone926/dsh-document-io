import { readerMemoryBytes } from './reader-thread.js';
import { parentPort } from 'node:worker_threads';
import { withRecoveryMode, type RecoveryMode } from './recovery-policy.js';
import { createHash } from 'node:crypto';
import { readFile, open, stat, mkdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { EMBEDDED_OFFICE_DIRECTORY, EMBEDDED_OFFICE_MANIFEST } from './office/embedded-office-artifacts.js';
import { WORKBOOK_IMAGES_DIRECTORY, WORKBOOK_IMAGES_MANIFEST } from './xlsx/xlsx-rich-images.js';
import { prepareBiffRange } from './xlsx/biff-visibility.js';
import { inspectBiffInventory, readBiffWorkbook } from './xlsx/biff-workbook.js';
import { readXlsxWorkbook, inspectXlsx, inspectXlsxInventory, prepareXlsxRange } from './xlsx/xlsx-package.js';
import { inspectOfficeImageInput } from './office/office-image-inspection.js';
import type { WorkbookIR, WorksheetIR, Selection } from './grid-types.js';
import type { DocumentConfig } from './service-types.js';
import { DocumentError } from './errors.js';
import type { WorkerResult } from './worker-types.js';

type Task = { allWorksheets?: true; worksheetProbe?: import('./view/worksheet-reference.js').WorksheetProbe; op: 'inspect' | 'parse' | 'prepare_range' | 'prepare_slide_pdf' | 'workbook_inventory'; source: string; format?: string; pageLimit?: boolean; outputDir: string; valueOrigin?: 'source-file' | 'normalized-file'; selection?: Selection; config: DocumentConfig; fingerprint: string; recoveryMode: RecoveryMode };

const WRITE_BLOCK = 64 * 1024;
const MAX_CELL_BATCH = 256;

function* sheetJson(sheet: WorksheetIR, cellBatch: number): Generator<string> {
  yield '{';
  let first = true;
  for (const [key, value] of Object.entries(sheet)) {
    if (value === undefined) continue;
    yield (first ? '' : ',') + JSON.stringify(key) + ':';
    first = false;
    if (key !== 'cells') { yield JSON.stringify(value); continue; }
    yield '[';
    const cells = sheet.cells ?? [];
    for (let offset = 0; offset < cells.length; offset += cellBatch) {
      if (offset) yield ',';
      if (cellBatch === 1) yield JSON.stringify(cells[offset]);
      else yield JSON.stringify(cells.slice(offset, offset + cellBatch)).slice(1, -1);
    }
    yield ']';
  }
  yield '}';
}

function* workbookJson(book: WorkbookIR, cellBatch: number): Generator<string> {
  yield '{';
  let first = true;
  for (const [key, value] of Object.entries(book)) {
    if (value === undefined) continue;
    yield (first ? '' : ',') + JSON.stringify(key) + ':';
    first = false;
    if (key !== 'sheets') { yield JSON.stringify(value); continue; }
    yield '[';
    for (const [index, sheet] of book.sheets.entries()) { if (index) yield ','; yield* sheetJson(sheet, cellBatch); }
    yield ']';
  }
  yield '}';
}

async function writeWorkbook(file: string, book: WorkbookIR, limit: number, maxCellJsonBytes: number) {
  const cellBatch = Math.min(MAX_CELL_BATCH, Math.max(1, Math.floor(WRITE_BLOCK / maxCellJsonBytes)));
  const handle = await open(file, 'wx', 0o600);
  let pending = '', bytes = 0;
  try {
    for (const part of workbookJson(book, cellBatch)) {
      bytes += Buffer.byteLength(part);
      if (bytes > limit) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Workbook IR exceeds its artifact budget; choose a smaller selection.', { stage: 'parse', reason: 'workbook-budget-exceeded' });
      pending += part;
      if (pending.length >= WRITE_BLOCK) { await handle.writeFile(pending); pending = ''; }
    }
    if (pending) await handle.writeFile(pending);
  } finally { await handle.close(); }
}

async function run(task: Task): Promise<WorkerResult> {
  if ((await stat(task.source)).size > task.config.maxInputBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Workbook exceeds the input byte limit.');
  const bytes = await readFile(task.source);
  if (task.op === 'prepare_range' || task.op === 'prepare_slide_pdf') {
    const slides = task.op === 'prepare_slide_pdf';
    const { metadata, prepared } = slides ? await inspectOfficeImageInput(bytes, 'pptx', task.config, false, true)
      : task.format === 'xls' ? prepareBiffRange(bytes, task.config, task.selection)
      : await prepareXlsxRange(bytes, task.config, task.selection);
    const name = slides ? 'visible.pptx' : task.format === 'xls' ? 'visible.xls' : 'visible.xlsx';
    const sourceSha256 = createHash('sha256').update(bytes).digest('hex');
    if (!prepared) return { ...metadata, sourceSha256 };
    await mkdir(task.outputDir, { mode: 0o700 });
    await writeFile(join(task.outputDir, name), prepared, { flag: 'wx', mode: 0o600 });
    return { ...metadata, sourceSha256, preparedSha256: createHash('sha256').update(prepared).digest('hex'), artifacts: { source: name } };
  }
  if (task.op === 'inspect') {
    if (task.format === 'docx' || task.format === 'pptx') return (await inspectOfficeImageInput(bytes, task.format, task.config, task.pageLimit)).metadata;
    return inspectXlsx(bytes, task.config, undefined, task.selection?.sheet);
  }
  if (task.op === 'workbook_inventory') {
    const inventory = task.format === 'xls' ? inspectBiffInventory : inspectXlsxInventory;
    return { format: task.format ?? 'xlsx', ...await inventory(bytes, task.config, task.worksheetProbe), parserFingerprint: task.fingerprint };
  }
  const { book, warnings, maxCellJsonBytes, embeddedDocuments, embeddedFiles, mediaImages, mediaImageFiles } = task.format === 'xls'
    ? await readBiffWorkbook(bytes, task.config, task.selection, task.allWorksheets)
    : await readXlsxWorkbook(bytes, task.config, task.selection, task.valueOrigin, undefined, task.allWorksheets);
  await mkdir(task.outputDir, { recursive: true, mode: 0o700 });
  await writeWorkbook(join(task.outputDir, 'workbook.json'), book, task.config.maxArtifactBytes, maxCellJsonBytes);
  let embeddedManifest: string | undefined;
  if (embeddedDocuments.length) {
    await mkdir(join(task.outputDir, EMBEDDED_OFFICE_DIRECTORY), { recursive: true, mode: 0o700 });
    for (const [file, data] of embeddedFiles) {
      await writeFile(join(task.outputDir, file), data, { flag: 'wx', mode: 0o600 });
    }
    await writeFile(
      join(task.outputDir, EMBEDDED_OFFICE_MANIFEST),
      JSON.stringify({ documents: embeddedDocuments }),
      { flag: 'wx', mode: 0o600 },
    );
    embeddedManifest = EMBEDDED_OFFICE_MANIFEST;
  }
  let imagesManifest: string | undefined;
  if (mediaImages.length) {
    await mkdir(join(task.outputDir, WORKBOOK_IMAGES_DIRECTORY), { recursive: true, mode: 0o700 });
    for (const [file, data] of mediaImageFiles) {
      await writeFile(join(task.outputDir, file), data, { flag: 'wx', mode: 0o600 });
    }
    await writeFile(
      join(task.outputDir, WORKBOOK_IMAGES_MANIFEST),
      JSON.stringify({ images: mediaImages }),
      { flag: 'wx', mode: 0o600 },
    );
    imagesManifest = WORKBOOK_IMAGES_MANIFEST;
  }
  return { format: task.format ?? 'xlsx', pageCount: null, locationKind: 'worksheet-cell', selection: book.selection ?? {},
    coverage: book.coverage ?? {}, warnings, parserFingerprint: task.fingerprint,
    artifacts: {
      document: 'workbook.json',
      ...(embeddedManifest ? { embeddedDocuments: embeddedManifest } : {}),
      ...(imagesManifest ? { workbookImages: imagesManifest } : {}),
    } };
}

parentPort!.on('message', async (task: Task) => {
  try {
    const result = await withRecoveryMode(task.recoveryMode ?? 'strict', () => run(task));
    parentPort!.postMessage({ result, usedBytes: readerMemoryBytes() });
  } catch (error) {
    const failure = error instanceof DocumentError ? error : new DocumentError('DOCUMENT_OPERATION_FAILED', 'Workbook processing failed.', { stage: 'parse', backend: 'node-xlsx' });
    parentPort!.postMessage({ error: { code: failure.code, message: failure.message, details: { ...failure.details, stage: failure.stage, retryable: failure.retryable } } });
  }
});
