import { aborted, abortError, DocumentError } from './errors.js';
import { currentRecoveryMode, withRecoveryMode } from './recovery-policy.js';

interface PendingJob { start(): void; cancel(): void }

export class NodeDocumentJobs {
  private active = false;
  private pending: PendingJob[] = [];
  constructor(private readonly maxQueued: number) {}

  run<T>(work: () => Promise<T>, signal?: AbortSignal): Promise<T> {
    aborted(signal);
    const recoveryMode = currentRecoveryMode();
    if (this.active && this.pending.length >= this.maxQueued) {
      return Promise.reject(new DocumentError('DOCUMENT_BUSY', 'Document worker input queue is full.', { retryable: true }));
    }
    return new Promise<T>((resolve, reject) => {
      const job: PendingJob = {
        cancel: () => {
          const position = this.pending.indexOf(job);
          if (position < 0) return;
          this.pending.splice(position, 1);
          signal?.removeEventListener('abort', job.cancel);
          reject(abortError());
        },
        start: () => {
          this.active = true;
          signal?.removeEventListener('abort', job.cancel);
          void Promise.resolve().then(() => { aborted(signal); return withRecoveryMode(recoveryMode, work); }).then(resolve, reject).finally(() => {
            this.active = false;
            this.pending.shift()?.start();
          });
        },
      };
      if (this.active) {
        this.pending.push(job);
        signal?.addEventListener('abort', job.cancel, { once: true });
        if (signal?.aborted) job.cancel();
      } else job.start();
    });
  }
}
