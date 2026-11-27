import { parentPort } from 'node:worker_threads';
import { createHash } from 'node:crypto';
import { readFile, open, stat, mkdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { readXlsxWorkbook, inspectXlsx, prepareXlsxRange } from './xlsx-package.js';
import { inspectOfficeImageInput } from './office-image-inspection.js';
import type { WorkbookIR, WorksheetIR, Selection } from './grid-types.js';
import type { DocumentConfig } from './service-types.js';
import { DocumentError } from './errors.js';
import type { WorkerResult } from './worker-types.js';

type Task = { op: 'inspect' | 'parse' | 'prepare_range' | 'prepare_slide_pdf'; source: string; format?: string; pageLimit?: boolean; outputDir: string; valueOrigin?: 'source-file' | 'normalized-file'; selection?: Selection; config: DocumentConfig; fingerprint: string };

function* sheetJson(sheet: WorksheetIR): Generator<string> {
  yield '{';
  let first = true;
  for (const [key, value] of Object.entries(sheet)) {
    if (value === undefined) continue;
    yield (first ? '' : ',') + JSON.stringify(key) + ':';
    first = false;
    if (key !== 'cells') { yield JSON.stringify(value); continue; }
    yield '[';
    let comma = '';
    for (const cell of sheet.cells ?? []) { yield comma + JSON.stringify(cell); comma = ','; }
    yield ']';
  }
  yield '}';
}

function* workbookJson(book: WorkbookIR): Generator<string> {
  yield '{';
  let first = true;
  for (const [key, value] of Object.entries(book)) {
    if (value === undefined) continue;
    yield (first ? '' : ',') + JSON.stringify(key) + ':';
    first = false;
    if (key !== 'sheets') { yield JSON.stringify(value); continue; }
    yield '[';
    for (const [index, sheet] of book.sheets.entries()) { if (index) yield ','; yield* sheetJson(sheet); }
    yield ']';
  }
  yield '}';
}

async function writeWorkbook(file: string, book: WorkbookIR, limit: number) {
  const handle = await open(file, 'wx', 0o600);
  let pending = '', bytes = 0;
  try {
    for (const part of workbookJson(book)) {
      bytes += Buffer.byteLength(part);
      if (bytes > limit) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Workbook IR exceeds its artifact budget; choose a smaller selection.', { stage: 'parse', reason: 'workbook-budget-exceeded' });
      pending += part;
      if (pending.length >= 64 * 1024) { await handle.writeFile(pending); pending = ''; }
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
      : await prepareXlsxRange(bytes, task.config, task.selection);
    const name = slides ? 'visible.pptx' : 'visible.xlsx';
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
  const { book, warnings } = await readXlsxWorkbook(bytes, task.config, task.selection, task.valueOrigin);
  await mkdir(task.outputDir, { recursive: true, mode: 0o700 });
  await writeWorkbook(join(task.outputDir, 'workbook.json'), book, Math.min(task.config.maxArtifactBytes, 64 * 1024 ** 2));
  return { format: 'xlsx', pageCount: null, locationKind: 'worksheet-cell', selection: book.selection ?? {},
    coverage: book.coverage ?? {}, warnings, parserFingerprint: task.fingerprint, serializerVersion: 'xlsx-ir-node-1',
    artifacts: { document: 'workbook.json' } };
}

parentPort!.on('message', async (task: Task) => {
  try {
    const result = await run(task);
    parentPort!.postMessage({ result, reusable: process.memoryUsage().heapUsed < 48 * 1024 ** 2 });
  } catch (error) {
    const failure = error instanceof DocumentError ? error : new DocumentError('DOCUMENT_OPERATION_FAILED', 'Workbook processing failed.', { stage: 'parse', backend: 'node-xlsx' });
    parentPort!.postMessage({ error: { code: failure.code, message: failure.message, details: { ...failure.details, stage: failure.stage, retryable: failure.retryable } } });
  }
});
