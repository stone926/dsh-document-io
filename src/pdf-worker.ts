import { realpath } from 'node:fs/promises';
import { dirname, basename, isAbsolute, join, relative, sep } from 'node:path';
import { createInterface } from 'node:readline';
import { DocumentError, MEMORY_EXHAUSTED } from './errors.js';
import { WORKER_PROTOCOL_VERSION } from './worker-supervisor.js';
import { extractNativePdf, nativePdfHealth, type PdfNativeConfig } from './pdf-native-extraction.js';
import { inspectNativePdf, nativePdfRasterHealth, renderNativePdfPage, type PdfRasterConfig } from './pdfium-raster.js';
import type { Crop } from './resource-types.js';

interface Request {
  id: string; protocolVersion: number; op: string; format?: string; config: PdfNativeConfig & PdfRasterConfig;
  source?: string; outputDir?: string; page?: number; parserFingerprint?: string;
  backend?: string; renderFingerprint?: string; crop?: Crop; pageLimit?: boolean; expectedPageCount?: number;
}

const root = await realpath(process.env.DSH_DOCUMENT_WORKER_ROOT!);
const protocolError = () => new DocumentError('DOCUMENT_PROTOCOL_ERROR', 'Invalid PDF worker request.', { stage: 'ipc' });

async function ownedPath(path: string | undefined, allowMissing: boolean): Promise<string> {
  if (!path || !isAbsolute(path)) throw protocolError();
  const canonical = await realpath(path).catch(async (error: NodeJS.ErrnoException) => {
    if (!allowMissing || error.code !== 'ENOENT') throw error;
    return join(await realpath(dirname(path)), basename(path));
  });
  const inside = relative(root, canonical);
  if (!inside || inside === '..' || inside.startsWith('..' + sep) || isAbsolute(inside)) throw protocolError();
  return canonical;
}

async function run(task: Request) {
  if (task.protocolVersion !== WORKER_PROTOCOL_VERSION || !task.id || task.format !== 'pdf') throw protocolError();
  if (task.op === 'health') {
    if (task.backend === 'rasterize' || task.backend === 'inspect') return nativePdfRasterHealth(task.config);
    if (task.backend === 'pdf-text') return nativePdfHealth(task.config);
    throw protocolError();
  }
  const source = await ownedPath(task.source, false);
  if (task.op === 'inspect') return inspectNativePdf(source, task.config, task.pageLimit);
  const output = await ownedPath(task.outputDir, true);
  if (source === output) throw protocolError();
  if (task.op === 'render_page') return renderNativePdfPage(source, output, task.config, task.page, task.crop, task.renderFingerprint, task.expectedPageCount);
  if (!['pdf_text_document', 'pdf_text_page'].includes(task.op) || (task.op === 'pdf_text_page') !== (task.page !== undefined)) throw protocolError();
  return extractNativePdf(source, output, task.config, task.page, task.parserFingerprint);
}

for await (const line of createInterface({ input: process.stdin, crlfDelay: Infinity })) {
  let id: string | undefined;
  try {
    if (Buffer.byteLength(line) > 65536) throw protocolError();
    const task = JSON.parse(line) as Request;
    id = task.id;
    const result = await run(task);
    process.stdout.write(JSON.stringify({ id, protocolVersion: WORKER_PROTOCOL_VERSION, ok: true, result }) + '\n');
  } catch (error) {
    const failure = error instanceof DocumentError ? error
      : new DocumentError('DOCUMENT_OPERATION_FAILED', 'PDF worker operation failed.', { stage: 'document' });
    process.stdout.write(JSON.stringify({ id, protocolVersion: WORKER_PROTOCOL_VERSION, ok: false,
      retireWorker: failure.reason === MEMORY_EXHAUSTED,
      error: { ...failure.details, stage: failure.stage, retryable: failure.retryable, code: failure.code, message: failure.message } }) + '\n');
  }
}
