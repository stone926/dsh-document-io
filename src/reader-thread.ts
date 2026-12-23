import { Worker, type ResourceLimits } from 'node:worker_threads';
import { aborted } from './errors.js';
import { IdleTimer } from './node-document-jobs.js';
import type { DocumentConfig } from './service-types.js';

export interface ReaderThreadClient {
  acquire(url: URL, limits: ResourceLimits, signal?: AbortSignal, key?: string): Promise<Worker>;
  release(worker: Worker, usedBytes?: number): Promise<void>;
  dispose(): Promise<void>;
}

// Owned by one serial NodeDocumentJobs queue. The caller marks a thread
// reusable only after accepting the final reply for the current request.
export class ReaderThread implements ReaderThreadClient {
  live?: Worker;
  private key?: string;
  private readonly idleTimer = new IdleTimer();
  private stopping?: Promise<void>;

  constructor(private readonly config: Pick<DocumentConfig, 'workerIdleMs' | 'workerIdleMemoryMb'>) {}

  async acquire(url: URL, limits: ResourceLimits, signal?: AbortSignal, key = '') {
    this.idleTimer.cancel();
    if (this.live && key !== this.key) await this.dispose();
    await this.stopping;
    aborted(signal);
    if (!this.live) {
      const worker = new Worker(url, { execArgv: [], resourceLimits: limits });
      this.live = worker;
      this.key = key;
      const reset = () => {
        if (this.live === worker) {
          this.idleTimer.cancel();
          this.live = undefined;
        }
      };
      worker.on('error', reset).once('exit', reset);
    }
    this.live.ref();
    return this.live;
  }

  async release(worker: Worker, usedBytes?: number) {
    if (worker !== this.live) return this.stopping;
    if (!this.config.workerIdleMs || !usedBytes || !Number.isSafeInteger(usedBytes) || usedBytes < 0 || usedBytes >= this.config.workerIdleMemoryMb * 1024 ** 2) {
      return this.dispose();
    }
    this.idleTimer.arm(this.config.workerIdleMs, () => { void this.dispose(); });
    worker.unref();
  }

  async dispose() {
    this.idleTimer.cancel();
    const worker = this.live;
    this.live = undefined;
    if (worker) this.stopping = worker.terminate().then(() => {});
    return this.stopping;
  }
}

export function readerMemoryBytes() {
  const { heapUsed, external } = process.memoryUsage();
  return heapUsed + external;
}
