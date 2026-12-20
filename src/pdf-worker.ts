import { isMainThread, parentPort, workerData } from 'node:worker_threads';
import { DocumentError, memoryFailure } from './errors.js';
import { serveWorker, ownedPath, type WorkerFrame } from './node-worker-server.js';
import { PdfPageCache } from './pdf/pdf-native-page-cache.js';
import { extractPdfFigure } from './pdf/pdfium-figure.js';
import { copyPdfPages } from './pdf/pdf-native-page-export.js';
import { extractNativePdf, extractNativePdfChunk, nativePdfHealth, type PdfChunkRequest, type PdfNativeConfig } from './pdf/pdf-native-extraction.js';
import { inspectNativePdf, nativePdfInspectHealth, nativePdfRasterHealth, renderNativePdfPage, renderNativePdfPages, type PdfRasterConfig } from './pdf/pdfium-raster.js';
import type { Crop } from './resource-types.js';
import { withSharpOperation } from './image/sharp-runtime.js';
import { withRecoveryMode } from './recovery-policy.js';

interface Request extends WorkerFrame {
  format?: string; config: PdfNativeConfig & PdfRasterConfig;
  source?: string; outputDir?: string; page?: number; figure?: number; pages?: import('./view/pages.js').PageSelection; maxImages?: number; maxTotalBytes?: number;
  parserFingerprint?: string;
  backend?: string; renderFingerprint?: string; crop?: Crop; pageLimit?: boolean; expectedPageCount?: number;
}

const protocolError = () => new DocumentError('DOCUMENT_PROTOCOL_ERROR', 'Invalid PDF worker request.', { stage: 'ipc' });

const pageCache = new PdfPageCache();

async function run(task: Request, root: string) {
  if (task.op !== 'pdf_text_page' && task.op !== 'health') pageCache.clear();
  if (task.format !== 'pdf') throw protocolError();
  if (task.op === 'health') {
    if (task.backend === 'rasterize') return nativePdfRasterHealth(task.config);
    if (task.backend === 'inspect') return nativePdfInspectHealth();
    if (task.backend === 'pdf-text') return nativePdfHealth(task.config);
    throw protocolError();
  }
  const source = await ownedPath(root, task.source, false);
  if (task.op === 'inspect') return inspectNativePdf(source, task.config, task.pageLimit);
  const output = await ownedPath(root, task.outputDir, true);
  if (source === output) throw protocolError();
  if (task.op === 'pdf_figure' && task.page && task.figure) return extractPdfFigure(source, output, task.page, task.figure, task.config);
  if (task.op === 'pdf_annotations' && Array.isArray(task.pages)) {
    const { extractPdfAnnotationAnchors } = await import('./pdf/pdf-native-annotation-index.js');
    return extractPdfAnnotationAnchors(source, output, task.pages, task.config);
  }
  if (task.op === 'pdf_attachments') {
    const { extractPdfAttachments } = await import('./pdf/pdf-native-attachments.js');
    return extractPdfAttachments(source, output, task.config as import('./service-types.js').DocumentConfig);
  }
  if (task.op === 'pdf_copy_pages' && task.pages) return copyPdfPages(source, output, task.pages, task.config);
  if (task.op === 'render_page') return renderNativePdfPage(source, output, task.config, task.page, task.crop, task.renderFingerprint, task.expectedPageCount);
  if (task.op === 'render_pages') return renderNativePdfPages(source, output, task.config, task.pages, {
    maxImages: task.maxImages,
    maxTotalBytes: task.maxTotalBytes,
    expectedFingerprint: task.renderFingerprint,
    expectedPageCount: task.expectedPageCount,
  });
  if (!['pdf_text_document', 'pdf_text_page'].includes(task.op) || (task.op === 'pdf_text_page') !== (task.page !== undefined)) throw protocolError();
  try {
    const result = await extractNativePdf(source, output, task.config, task.page, task.parserFingerprint,
      task.op === 'pdf_text_page' ? pageCache : undefined);
    pageCache.release(task.config);
    return result;
  } catch (error) {
    pageCache.clear();
    throw error;
  }
}

if (!isMainThread && workerData && typeof workerData === 'object' && (workerData as { mode?: unknown }).mode === 'pdf-chunk') {
  try {
    const request = workerData as PdfChunkRequest;
    await withRecoveryMode(request.recoveryMode ?? 'strict', () => extractNativePdfChunk(request));
    parentPort?.postMessage({ ok: true });
  } catch (error) {
    const normalized = error instanceof DocumentError ? error
      : memoryFailure(error) ?? new DocumentError('DOCUMENT_PARSE_FAILED', error instanceof Error ? error.message : 'PDF chunk extraction failed.', { stage: 'pdf-text' });
    parentPort?.postMessage({ ok: false, error: { code: normalized.code, message: normalized.message, details: normalized.details } });
  }
} else {
  await serveWorker<Request>('PDF', (task, root) => withSharpOperation(() => run(task, root)));
}
