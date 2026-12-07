import { docReadingLimits } from './doc-reading-limits.js';
import type { DocumentConfig } from './service-types.js';
import { aborted } from './errors.js';
import { nodeWorkerLaunch } from './node-worker-launch.js';
import { officeParseConfig, officeParseFingerprint } from './office-parse-identity.js';
import { unpackOfficeResult } from './office-result.js';
import { WorkerSupervisor } from './worker-supervisor.js';
import type { WorkerOperation, WorkerRequestData, WorkerRequestOptions } from './worker-types.js';

export class OfficeWorker extends WorkerSupervisor {
  constructor(private readonly limits: DocumentConfig, root: string) {
    super({ root, maxQueuedJobs: limits.maxQueuedJobs, idleMs: 2500, workerThreads: limits.workerThreads },
      nodeWorkerLaunch(new URL('./office-worker.js', import.meta.url), 'Office', limits, { windowsProcessTree: false }));
  }
  override async request(op: WorkerOperation, data: WorkerRequestData = {}, options: WorkerRequestOptions = {}) {
    const limits = { ...this.limits, ...data.config };
    const config = { ...officeParseConfig(limits), ...(data.format === 'doc' && docReadingLimits(limits)), parseTimeoutMs: limits.parseTimeoutMs, metadataTimeoutMs: limits.metadataTimeoutMs };
    if (op === 'health') {
      aborted(options.signal);
      const parseFingerprint = await officeParseFingerprint(config);
      aborted(options.signal);
      return { parseFingerprint, backend: 'node-office', format: data.format ?? 'pptx' };
    }
    const result = await unpackOfficeResult(await super.request(op, { ...data, config }, options), data.source);
    const completedDeck = op === 'parse' && data.page === undefined;
    const handingOffToOffice = op === 'inspect' || op === 'prepare_slide_pdf';
    if ((completedDeck || handingOffToOffice) && !this.current && !this.queue.length) await this.stopProcess();
    return result;
  }
}
