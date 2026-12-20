import { rm } from 'node:fs/promises';
import type { DocumentService } from '../document-service.js';
import type { BoundResource } from '../resource-types.js';
import type { WorkerOperation, WorkerRequestData, WorkerResult } from '../worker-types.js';
import { aborted } from '../errors.js';
import { fail } from '../resource-projection-utils.js';

export async function pdfJob<T>(service: DocumentService, bound: BoundResource,
  operation: Extract<WorkerOperation, 'inspect' | 'pdf_copy_pages' | 'pdf_attachments' | 'pdf_annotations' | 'pdf_figure'>,
  options: WorkerRequestData, timeoutMs: number, consume: (result: WorkerResult, directory: string) => Promise<T>,
  signal = bound.args.signal): Promise<T> {
  const worker = service.pdfTextWorker;
  const snapshot = await service.snapshot(bound.source, 'pdf', signal);
  try {
    if (snapshot.hash !== bound.state.source.sourceHash) fail('SOURCE_CHANGED', 'The PDF changed before processing.');
    const result = await worker.request(operation, { ...options, format: 'pdf', source: snapshot.file, outputDir: snapshot.outputDir },
      { signal, timeoutMs });
    aborted(signal);
    if ((operation !== 'inspect' && result.sourceSha256 !== snapshot.hash) || result.format !== 'pdf'
      || !Number.isSafeInteger(result.pageCount) || !result.pageCount || result.pageCount < 1
      || bound.state.sourcePageCount != null && bound.state.sourcePageCount !== result.pageCount) {
      fail('WORKER_PROTOCOL', 'PDF worker result does not match its source.');
    }
    const output = await consume(result, snapshot.outputDir!);
    aborted(signal);
    if ((await bound.source.stat(signal))?.version !== snapshot.version) fail('SOURCE_CHANGED', 'The PDF changed during processing.');
    return output;
  } finally {
    if (!worker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
  }
}
