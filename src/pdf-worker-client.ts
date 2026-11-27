import { dirname, isAbsolute, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { DocumentError } from './errors.js';
import { WorkerSupervisor } from './worker-supervisor.js';
import type { DocumentConfig } from './service-types.js';
import type { WorkerOperation, WorkerRequestData, WorkerRequestOptions } from './worker-types.js';

const DESKTOP_NODE_STARTUP = 'The bundled Node runtime could not start the PDF worker. Repair the DSH Desktop installation.';

export class PdfWorker extends WorkerSupervisor {
  constructor(private readonly limits: DocumentConfig, root: string) {
    const entry = fileURLToPath(new URL('./pdf-worker.js', import.meta.url));
    const heapMb = Math.min(2048, Math.max(256, Math.ceil(limits.maxArtifactBytes / 524288)));
    const desktop = Boolean(process.versions.electron);
    super({ root, maxQueuedJobs: limits.maxQueuedJobs }, {
      get executable() {
        if (!desktop) return process.execPath;
        const runtime = process.env.DSH_PRIMARY_RUNTIME;
        if (!runtime || !isAbsolute(runtime)) throw new DocumentError('DOCUMENT_BACKEND_UNAVAILABLE', DESKTOP_NODE_STARTUP, { stage: 'startup' });
        return join(runtime, 'dependencies', 'node', 'bin', process.platform === 'win32' ? 'node.exe' : 'node');
      },
      args: [`--max-old-space-size=${heapMb}`, entry], cwd: dirname(entry),
      startupMessage: desktop ? DESKTOP_NODE_STARTUP : 'The Node PDF worker could not start. Verify the plugin installation and run doctor.',
    });
  }

  override request(op: WorkerOperation, data: WorkerRequestData = {}, options: WorkerRequestOptions = {}) {
    const { maxInputBytes, maxDocumentPages, maxArtifactBytes, maxViewBytes, maxLineChars, lineWidth, renderDpi, maxImagePixels, maxImageDimension, maxImageBytes } = { ...this.limits, ...data.config };
    return super.request(op, { ...data, format: 'pdf', config: {
      maxInputBytes, maxDocumentPages, maxArtifactBytes, maxViewBytes, maxLineChars, lineWidth: lineWidth ?? maxLineChars,
      renderDpi, maxImagePixels, maxImageDimension: maxImageDimension ?? 8192, maxImageBytes,
    } }, options);
  }
}
