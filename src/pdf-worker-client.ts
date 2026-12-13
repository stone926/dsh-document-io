import { pdfStructurePolicy } from './pdf-native-policy.js';
import { nodeWorkerLaunch } from './node-worker-launch.js';
import { WorkerSupervisor } from './worker-supervisor.js';
import type { DocumentConfig } from './service-types.js';
import type { WorkerClient, WorkerOperation, WorkerRequestData, WorkerRequestOptions } from './worker-types.js';
import { currentRecoveryMode } from './recovery-policy.js';

export class PdfWorker extends WorkerSupervisor {
  constructor(private readonly limits: DocumentConfig, root: string) {
    super({ root, maxQueuedJobs: limits.maxQueuedJobs, workerThreads: limits.workerThreads },
      nodeWorkerLaunch(new URL('./pdf-worker.js', import.meta.url), 'PDF', limits, { windowsProcessTree: false }));
  }

  override request(op: WorkerOperation, data: WorkerRequestData = {}, options: WorkerRequestOptions = {}) {
    const merged = { ...this.limits, ...data.config };
    if (op === 'pdf_attachments') return super.request(op, { ...data, format: 'pdf', config: merged }, options);
    const text = op === 'pdf_text_document' || op === 'pdf_text_page' || op === 'health' && data.backend === 'pdf-text';
    const recoveryMode = text ? data.recoveryMode ?? currentRecoveryMode(merged.recoveryMode) : 'strict';
    const { maxInputBytes, maxDocumentPages, maxArtifactBytes, maxViewBytes, readMaxLineLength, lineWidth, renderDpi, maxImagePixels, maxImageDimension, maxImageBytes, maxXmlTextChars } = merged;
    return super.request(op, { ...data, format: 'pdf', recoveryMode, config: {
      maxInputBytes, maxDocumentPages, maxArtifactBytes, maxViewBytes, readMaxLineLength, lineWidth,
      renderDpi, maxImagePixels, maxImageDimension, maxImageBytes, maxXmlTextChars,
      ...pdfStructurePolicy(merged), pdfGlyphRunMin: merged.pdfGlyphRunMin,
      pdfPageCacheMemoryMb: merged.pdfPageCacheMemoryMb, workerIdleMs: merged.workerIdleMs,
      pdfMaxWorkers: merged.pdfMaxWorkers, pdfPagesPerWorker: merged.pdfPagesPerWorker,
    } }, options);
  }
}

export function sharePdfWorkers(textWorker: PdfWorker, rendererWorker: PdfWorker) {
  const workers = [textWorker, rendererWorker] as const;
  const lanes: [PdfWorker, PdfWorker] = [...workers];
  let closing: Promise<void> | undefined;
  const idle = (worker: PdfWorker) => !worker.closed && !worker.current && !worker.queue.length && !worker.failure;
  const lane = (index: 0 | 1, sibling: 0 | 1): WorkerClient => {
    let last = lanes[index], generation = last.generation, revision = 0;
    return {
      get generation() {
        const worker = lanes[index];
        if (last !== worker || generation !== worker.generation) {
          last = worker;
          generation = worker.generation;
          revision++;
        }
        return revision;
      },
      get cleanupFailure() { return lanes[index].cleanupFailure; },
      request(op, data, options) {
        const current = lanes[index], other = lanes[sibling];
        if (!closing && !options?.signal?.aborted && !current.child && idle(current) && !current.stopping && idle(other) && !other.stopping
          && other.child?.exitCode === null && other.child.signalCode === null) {
          lanes[index] = other;
          lanes[sibling] = current;
        }
        return lanes[index].request(op, data, options);
      },
      dispose() {
        closing ??= Promise.allSettled(workers.map(worker => worker.dispose())).then(results => {
          const failure = results.find(result => result.status === 'rejected');
          if (failure) throw failure.reason;
        });
        return closing;
      },
    };
  };
  return {
    text: lane(0, 1), renderer: lane(1, 0),
    async releaseIdle() {
      if (!closing) await Promise.allSettled(workers.filter(worker => worker.child && idle(worker))
        .map(worker => worker.stopping ?? worker.stopProcess()));
    },
  };
}
