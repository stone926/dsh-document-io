import { nodeWorkerLaunch } from './node-worker-launch.js';
import { WorkerSupervisor } from './worker-supervisor.js';
import type { DocumentConfig } from './service-types.js';
import type { WorkerOperation, WorkerRequestData, WorkerRequestOptions } from './worker-types.js';

export class PdfWorker extends WorkerSupervisor {
  constructor(private readonly limits: DocumentConfig, root: string) {
    super({ root, maxQueuedJobs: limits.maxQueuedJobs }, nodeWorkerLaunch(new URL('./pdf-worker.js', import.meta.url), 'PDF', limits));
  }

  override request(op: WorkerOperation, data: WorkerRequestData = {}, options: WorkerRequestOptions = {}) {
    const { maxInputBytes, maxDocumentPages, maxArtifactBytes, maxViewBytes, maxLineChars, lineWidth, renderDpi, maxImagePixels, maxImageDimension, maxImageBytes } = { ...this.limits, ...data.config };
    return super.request(op, { ...data, format: 'pdf', config: {
      maxInputBytes, maxDocumentPages, maxArtifactBytes, maxViewBytes, maxLineChars, lineWidth: lineWidth ?? maxLineChars,
      renderDpi, maxImagePixels, maxImageDimension: maxImageDimension ?? 8192, maxImageBytes,
    } }, options);
  }
}
