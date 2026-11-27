import { addAbortListener } from 'node:events';
import { isAbsolute } from 'node:path';
import { DocumentError, aborted, abortError, workerTimeoutError } from './errors.js';
import { NodeDocumentJobs } from './node-document-jobs.js';
import { SetupError } from './setup-storage.js';
import type { SetupManager } from './setup-manager.js';
import type { BoundEnvironment, SetupCapability } from './setup-types.js';
import { WORKER_REQUEST_TIMEOUT_MS } from './worker-types.js';
import type { WorkerClient, WorkerOperation, WorkerRequestData, WorkerRequestOptions, WorkerResult } from './worker-types.js';

type BindingSource = Pick<SetupManager, 'resolveBinding'>;

function setupRequired(reason: string, message: string) {
  return new DocumentError('DOCUMENT_SETUP_REQUIRED', message,
    { stage: 'setup', reason, requiresUserAction: true, setup: { bundle: 'dsh-document-io', action: 'open-bundle' } });
}

export async function resolvePythonBinding(setup: BindingSource, capability: SetupCapability, signal: AbortSignal): Promise<BoundEnvironment> {
  aborted(signal);
  let listener: Disposable | undefined;
  let binding: BoundEnvironment;
  try {
    const cancelled = new Promise<never>((_resolve, reject) => {
      listener = addAbortListener(signal, () => reject(abortError()));
    });
    binding = await Promise.race([cancelled, Promise.resolve().then(() => { aborted(signal); return setup.resolveBinding(); })]);
  } catch (error) {
    aborted(signal);
    throw setupRequired(error instanceof SetupError ? error.code.toLowerCase().replaceAll('_', '-') : 'setup-unavailable',
      'Prepare or repair the document environment in the dsh-document-io plugin details before reading this document.');
  } finally { listener?.[Symbol.dispose](); }
  aborted(signal);
  if (binding && binding.capabilities?.[capability]?.ready !== true) throw setupRequired('capability-not-ready',
    `The ${capability} capability needs environment verification in the dsh-document-io plugin details.`);
  if (!binding || typeof binding.pythonExecutable !== 'string' || !isAbsolute(binding.pythonExecutable)) {
    throw setupRequired('setup-binding-invalid', 'The verified document environment needs repair in the dsh-document-io plugin details.');
  }
  return binding;
}

interface Generation {
  id: string;
  executable: string;
  worker: WorkerClient;
  requests: Set<Promise<WorkerResult>>;
  retirementFailure?: unknown;
}

export class ProfileWordWorker implements WorkerClient {
  private readonly lifetime = new AbortController();
  private readonly admissions: NodeDocumentJobs;
  private current?: Generation;
  private readonly retiring = new Map<Generation, Promise<void>>();
  private closing?: Promise<void>;

  constructor(private readonly setup: BindingSource, private readonly createWorker: (path: string) => WorkerClient, maxQueuedJobs: number) {
    this.admissions = new NodeDocumentJobs(maxQueuedJobs);
  }

  get cleanupFailure(): unknown {
    if (this.current?.worker.cleanupFailure) return this.current.worker.cleanupFailure;
    for (const entry of this.retiring.keys()) {
      const failure = entry.worker.cleanupFailure ?? entry.retirementFailure;
      if (failure) return failure;
    }
  }

  async request(op: WorkerOperation, data?: WorkerRequestData, options?: WorkerRequestOptions): Promise<WorkerResult> {
    aborted(options?.signal);
    aborted(this.lifetime.signal);
    if (op !== 'word_binary' && op !== 'word_legacy' && op !== 'word_prepare_doc') {
      throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Unexpected Python operation in the native document service.');
    }
    const budget = options?.timeoutMs ?? WORKER_REQUEST_TIMEOUT_MS;
    const deadline = performance.now() + budget;
    const timeout = new AbortController();
    const signal = AbortSignal.any([timeout.signal, this.lifetime.signal, ...(options?.signal ? [options.signal] : [])]);
    const timer = setTimeout(() => timeout.abort(), budget);
    try {
      const result = await this.dispatch(op, data, signal, deadline);
      aborted(signal);
      if (performance.now() >= deadline) throw workerTimeoutError();
      return result;
    } catch (error) {
      if (error instanceof DocumentError && error.code === 'DOCUMENT_PROCESS_CLEANUP_FAILED') throw error;
      if (signal.aborted && signal.reason === timeout.signal.reason) throw workerTimeoutError();
      aborted(signal);
      throw error;
    } finally { clearTimeout(timer); }
  }

  private async dispatch(op: WorkerOperation, data: WorkerRequestData | undefined, signal: AbortSignal, deadline: number): Promise<WorkerResult> {
    const { response } = await this.admissions.run(async () => {
      const failure = this.cleanupFailure;
      if (failure) throw failure;
      if (performance.now() >= deadline) throw workerTimeoutError();
      let binding: BoundEnvironment;
      try { binding = await resolvePythonBinding(this.setup, 'word', signal); }
      catch (error) {
        if (!signal.aborted) this.retire();
        throw error;
      }
      aborted(signal);
      if (performance.now() >= deadline) throw workerTimeoutError();
      if (this.current?.id !== binding.generation || this.current.executable !== binding.pythonExecutable) {
        this.retire();
        this.current = { id: binding.generation, executable: binding.pythonExecutable,
          worker: this.createWorker(binding.pythonExecutable), requests: new Set() };
      }
      const entry = this.current;
      const remaining = Math.ceil(deadline - performance.now());
      if (remaining <= 0) throw workerTimeoutError();
      const response = entry.worker.request(op, data, { signal, timeoutMs: remaining });
      entry.requests.add(response);
      const done = () => { entry.requests.delete(response); };
      void response.then(done, done);
      return { response };
    }, signal);
    return response;
  }

  private retire() {
    const entry = this.current;
    if (!entry) return;
    this.current = undefined;
    const stop = Promise.allSettled([...entry.requests]).then(() => entry.worker.dispose()).catch(error => {
      entry.retirementFailure = error;
      throw error;
    });
    this.retiring.set(entry, stop);
    void stop.then(() => this.retiring.delete(entry), () => {});
  }

  dispose(): Promise<void> {
    if (this.closing) return this.closing;
    this.lifetime.abort();
    this.retire();
    return this.closing = Promise.allSettled(this.retiring.values()).then(results => {
      const failed = results.find(result => result.status === 'rejected');
      if (failed) throw failed.reason;
    });
  }
}
