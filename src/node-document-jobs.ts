import { aborted, abortError, DocumentError, workerTimeoutError } from './errors.js';
import { currentRecoveryMode, withRecoveryMode } from './recovery-policy.js';

export class IdleTimer {
  private timer?: ReturnType<typeof setTimeout>;

  arm(ms: number, onIdle: () => void): void {
    this.cancel();
    if (!ms || ms <= 0) return;
    this.timer = setTimeout(() => {
      this.timer = undefined;
      onIdle();
    }, ms);
    this.timer.unref();
  }

  cancel(): void {
    if (this.timer !== undefined) {
      clearTimeout(this.timer);
      this.timer = undefined;
    }
  }
}

export interface DocumentJobOptions {
  signal?: AbortSignal;
  timeoutMs?: number;
}

interface PendingJob {
  start(): void;
  abort(error: unknown): void;
}

export class NodeDocumentJobs {
  private running = false;
  private pending: PendingJob[] = [];
  private readonly busyMessage: string;

  constructor(
    private readonly maxQueued: number,
    options: { busyMessage?: string } = {},
  ) {
    this.busyMessage = options.busyMessage ?? 'Document worker input queue is full.';
  }

  get active(): boolean {
    return this.running;
  }

  get queuedCount(): number {
    return this.pending.length;
  }

  get idle(): boolean {
    return !this.running && this.pending.length === 0;
  }

  abortPending(error: unknown): void {
    for (const job of this.pending.splice(0)) {
      job.abort(error);
    }
  }

  run<T>(
    work: (signal: AbortSignal) => Promise<T>,
    signalOrOptions?: AbortSignal | DocumentJobOptions,
  ): Promise<T> {
    const signal = signalOrOptions instanceof AbortSignal ? signalOrOptions : signalOrOptions?.signal;
    const timeoutMs = signalOrOptions instanceof AbortSignal ? undefined : signalOrOptions?.timeoutMs;
    aborted(signal);
    const recoveryMode = currentRecoveryMode();
    if (this.running && this.pending.length >= this.maxQueued) {
      return Promise.reject(new DocumentError('DOCUMENT_BUSY', this.busyMessage, { retryable: true }));
    }
    return new Promise<T>((resolve, reject) => {
      const jobController = new AbortController();
      let settled = false;
      let started = false;
      let timer: ReturnType<typeof setTimeout> | undefined;

      const clearResources = () => {
        if (timer !== undefined) {
          clearTimeout(timer);
          timer = undefined;
        }
        signal?.removeEventListener('abort', onCallerAbort);
      };

      const cancel = (error: unknown) => {
        if (settled) return;
        if (!started) {
          const position = this.pending.indexOf(job);
          if (position >= 0) this.pending.splice(position, 1);
          settled = true;
          clearResources();
          reject(error);
          return;
        }
        if (!jobController.signal.aborted) {
          jobController.abort(error);
        }
      };

      const onCallerAbort = () => {
        const reason = signal?.reason as { name?: unknown } | undefined;
        cancel(reason?.name === 'TimeoutError' ? workerTimeoutError() : abortError());
      };

      if (timeoutMs !== undefined) {
        timer = setTimeout(() => cancel(workerTimeoutError()), timeoutMs);
      }
      signal?.addEventListener('abort', onCallerAbort, { once: true });

      const job: PendingJob = {
        abort: error => cancel(error),
        start: () => {
          if (settled) return;
          started = true;
          this.running = true;
          void Promise.resolve()
            .then(() => {
              if (jobController.signal.aborted) throw jobController.signal.reason;
              aborted(signal);
              return withRecoveryMode(recoveryMode, () => work(jobController.signal));
            })
            .then(
              value => {
                if (!settled) {
                  settled = true;
                  clearResources();
                  resolve(value);
                }
              },
              error => {
                if (!settled) {
                  settled = true;
                  clearResources();
                  reject(error);
                }
              },
            )
            .finally(() => {
              this.running = false;
              this.pending.shift()?.start();
            });
        },
      };

      if (this.running) {
        this.pending.push(job);
        if (signal?.aborted) onCallerAbort();
      } else {
        job.start();
      }
    });
  }
}
