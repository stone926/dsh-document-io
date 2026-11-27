import { spawn, type ChildProcessWithoutNullStreams } from 'node:child_process';
import { once } from 'node:events';
import { randomUUID } from 'node:crypto';
import { resolve } from 'node:path';
import { DocumentError, aborted, abortError, workerTimeoutError } from './errors.js';
import { resolveUserPath } from './paths.js';
import { packagePath } from './package-root.js';
import { WORKER_REQUEST_TIMEOUT_MS } from './worker-types.js';
import type { WorkerClient, WorkerOperation, WorkerRequestData, WorkerRequestOptions, WorkerResult } from './worker-types.js';
export type { WorkerClient, WorkerOperation, WorkerRequestData, WorkerRequestOptions, WorkerResult } from './worker-types.js';
interface WorkerConfig { workerThreads?: number }
interface SupervisorOptions extends WorkerConfig { root: string; pythonPath?: string; maxQueuedJobs?: number; idleMs?: number }
interface WorkerLaunch { windowsProcessTree?: boolean; executable?: string; args?: string[]; cwd?: string; startupMessage?: string }
interface QueueItem {
  op: WorkerOperation; data: WorkerRequestData; signal?: AbortSignal;
  resolve: (value: WorkerResult) => void; reject: (reason: unknown) => void; id: string;
  cancel: () => void; timer?: ReturnType<typeof setTimeout>; settling?: boolean;
}
function isRecord(value: unknown): value is Record<string, unknown> { return !!value && typeof value === 'object' && !Array.isArray(value); }
const WORKER_SENTENCE_CAP = 300;
const WORKER_FAILURE_SENTENCE = 'Document worker reported a failure.';
const WORKER_SENTENCE_CONTROL = /[\u0000-\u001F\u007F-\u009F\u2028\u2029]/u;
function isWorkerSentence(message: string): boolean {
  return message.length > 0 && message.length <= WORKER_SENTENCE_CAP && !WORKER_SENTENCE_CONTROL.test(message);
}
function workerReportedError(reported: Record<string, unknown>, code: string, message: string): DocumentError {
  const { backend, reason, failedPage, checkedPages } = reported;
  const options = {
    stage: typeof reported.stage === 'string' ? reported.stage : undefined,
    retryable: reported.retryable === true,
    ...(typeof backend === 'string' ? { backend } : {}),
    ...(typeof reason === 'string' ? { reason } : {}),
    ...(typeof failedPage === 'number' && Number.isSafeInteger(failedPage) && failedPage > 0 ? { failedPage } : {}),
    ...(typeof checkedPages === 'number' && Number.isSafeInteger(checkedPages) && checkedPages >= 0
      ? { checkedPages } : {}),
  };
  if (isWorkerSentence(message)) {
    return new DocumentError(code, message, options);
  }
  return new DocumentError(code, WORKER_FAILURE_SENTENCE, { ...options, workerMessage: message });
}
function readResult(value: unknown): WorkerResult {
  if (!isRecord(value)) throw new Error('Invalid worker result');
  for (const key of ['pdfTextFingerprint', 'parseFingerprint', 'workbookFingerprint', 'renderFingerprint',
    'parserFingerprint', 'serializerVersion', 'format', 'locationKind', 'profile', 'processing', 'renderer',
    'sourceSha256', 'preparedSha256']) {
    if (value[key] !== undefined && typeof value[key] !== 'string') throw new Error('Invalid worker result field');
  }
  for (const key of ['totalLines', 'width', 'height', 'paddingBytes', 'payloadBytes']) {
    if (value[key] !== undefined && typeof value[key] !== 'number') throw new Error('Invalid worker result number');
  }
  for (const key of ['page', 'pageCount', 'slideCount']) {
    if (value[key] !== undefined && value[key] !== null && typeof value[key] !== 'number') throw new Error('Invalid worker result count');
  }
  if (value.artifacts !== undefined && (!isRecord(value.artifacts) || !Object.values(value.artifacts).every(name => typeof name === 'string'))) throw new Error('Invalid worker artifacts');
  if (value.warnings !== undefined && (!Array.isArray(value.warnings) || !value.warnings.every(warning => typeof warning === 'string'))) throw new Error('Invalid worker warnings');
  return value as WorkerResult;
}


const workerDirectory = packagePath('worker');
const MAX_MESSAGE_BYTES = 64 * 1024;
const IDLE_MS = 120_000;
export const WORKER_PROTOCOL_VERSION = 3;

export function workerEnvironment(root: string, config: WorkerConfig = {}) {
  const env: NodeJS.ProcessEnv = {};
  for (const key of ['SystemRoot', 'WINDIR', 'COMSPEC', 'PATH', 'PATHEXT', 'TEMP', 'TMP', 'HOME', 'USERPROFILE', 'LOCALAPPDATA', 'APPDATA', 'LANG']) {
    if (process.env[key] !== undefined) env[key] = process.env[key];
  }
  return Object.assign(env, {
    PYTHONUNBUFFERED: '1', PYTHONUTF8: '1', PYTHONDONTWRITEBYTECODE: '1', PYTHONNOUSERSITE: '1',
    DO_NOT_TRACK: '1', OMP_NUM_THREADS: String(config.workerThreads ?? 2),
    DSH_DOCUMENT_WORKER_ROOT: resolve(root),
    TEMP: resolve(root), TMP: resolve(root), TMPDIR: resolve(root),
  });
}

export class WorkerSupervisor implements WorkerClient {
  generation = 0;
  root: string;
  pythonPath: string;
  config: WorkerConfig;
  launch: WorkerLaunch;
  maxQueuedJobs: number;
  idleMs: number;
  queue: QueueItem[] = [];
  current: QueueItem | null = null;
  child: ChildProcessWithoutNullStreams | null = null;
  closed = false;
  stopping: Promise<void> | null = null;
  failure: Promise<void> | null = null;
  cleanupFailure: unknown = null;
  private idle?: ReturnType<typeof setTimeout>;
  constructor({ root, pythonPath = 'python', maxQueuedJobs = 32, idleMs = IDLE_MS, ...config }: SupervisorOptions, launch: WorkerLaunch = {}) {
    this.root = root;
    this.pythonPath = /[/\\]/.test(pythonPath) ? resolveUserPath(pythonPath) : pythonPath;
    this.config = config;
    this.launch = launch;
    this.maxQueuedJobs = maxQueuedJobs;
    this.idleMs = idleMs;
    this.queue = [];
    this.current = null;
    this.child = null;
    this.closed = false;
    this.stopping = null;
    this.failure = null;
    this.cleanupFailure = null;
  }

  request(op: WorkerOperation, data: WorkerRequestData = {}, { signal, timeoutMs = WORKER_REQUEST_TIMEOUT_MS }: WorkerRequestOptions = {}): Promise<WorkerResult> {
    try {
      aborted(signal);
      if (this.cleanupFailure) throw this.cleanupFailure;
      if (this.closed) throw abortError();
      if (this.current && this.queue.length >= this.maxQueuedJobs) {
        throw new DocumentError('DOCUMENT_BUSY', 'Document queue is full; retry after current work finishes.', { retryable: true });
      }
    } catch (error) { return Promise.reject(error); }
    return new Promise((resolveRequest, reject) => {
      const item: QueueItem = { op, data, signal, resolve: resolveRequest, reject, id: randomUUID(), cancel: () => {} };
      const interrupt = (error: DocumentError) => {
        if (item === this.current) { void this.failCurrent(error); return; }
        const index = this.queue.indexOf(item);
        if (index < 0) return;
        this.queue.splice(index, 1);
        clearTimeout(item.timer);
        signal?.removeEventListener('abort', item.cancel);
        reject(error);
      };
      item.cancel = () => interrupt(abortError());
      item.timer = setTimeout(() => interrupt(workerTimeoutError()), timeoutMs);
      signal?.addEventListener('abort', item.cancel, { once: true });
      this.queue.push(item);
      void this.drain();
    });
  }

  async start() {
    if (this.stopping) await this.stopping;
    if (this.child) return;
    const child = spawn(this.launch.executable ?? this.pythonPath, this.launch.args ?? ['-I', '-B', '-c', "import runpy,sys;sys.path.insert(0,sys.argv.pop(1));runpy.run_module('dsh_document_worker',run_name='__main__')", workerDirectory], {
      cwd: this.launch.cwd ?? workerDirectory, env: workerEnvironment(this.root, this.config),
      windowsHide: true, detached: process.platform !== 'win32', stdio: ['pipe', 'pipe', 'pipe'],
    });
    this.child = child;
    this.generation++;
    const owned = () => this.child === child;
    child.stderr.on('data', () => {});
    let buffer = Buffer.alloc(0);
    child.stdout.on('data', chunk => {
      if (!owned()) return;
      buffer = Buffer.concat([buffer, chunk]);
      if (buffer.length > MAX_MESSAGE_BYTES) {
        this.failCurrent(new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Worker response exceeded protocol budget.'));
        return;
      }
      let newline;
      while ((newline = buffer.indexOf(10)) >= 0) {
        const line = buffer.subarray(0, newline).toString('utf8');
        buffer = buffer.subarray(newline + 1);
        try {
          const message: unknown = JSON.parse(line);
          if (!isRecord(message)) throw new Error('Invalid worker response');
          const item = this.current;
          if (!item || item.settling || message.id !== item.id || message.protocolVersion !== WORKER_PROTOCOL_VERSION || typeof message.ok !== 'boolean') {
            throw new Error('Invalid worker response');
          }
          if (!message.ok) {
            if (!isRecord(message.error) || typeof message.error.code !== 'string' || typeof message.error.message !== 'string') throw new Error('Invalid worker error');
            const error = workerReportedError(message.error, message.error.code, message.error.message);
            if (message.retireWorker === true) void this.failCurrent(error);
            else this.finish(item, error);
          } else this.finish(item, null, readResult(message.result));
        } catch {
          this.failCurrent(new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Worker sent an invalid protocol response.'));
        }
      }
    });
    child.on('error', () => { if (owned()) void this.failCurrent(new DocumentError('DOCUMENT_BACKEND_UNAVAILABLE', this.launch.startupMessage ?? 'Python worker could not start. Run document-io setup and doctor.', { stage: 'startup' })); });
    child.on('exit', () => {
      if (!owned()) return;
      if (this.current && !this.current.settling) void this.failCurrent(new DocumentError('DOCUMENT_WORKER_CRASH', 'Document worker exited before completing its job.', { retryable: true }));
      else if (!this.current) void this.stopProcess().catch(() => {});
    });
    child.stdin.on('error', () => { if (owned()) void this.failCurrent(new DocumentError('DOCUMENT_WORKER_CRASH', 'Worker input channel closed.', { retryable: true })); });
    await new Promise<void>((resolveStart, reject) => {
      child.once('spawn', () => resolveStart());
      child.once('error', reject);
    });
  }

  async drain(): Promise<void> {
    if (this.current || this.closed) return;
    if (this.stopping) {
      await this.stopping.catch(() => {});
      return this.drain();
    }
    const item = this.queue.shift();
    if (!item) {
      this.stopWhenIdle();
      return;
    }
    clearTimeout(this.idle);
    this.current = item;
    try {
      await this.start();
      if (item !== this.current || item.settling) return;
      aborted(item.signal);
      const message = JSON.stringify({ ...item.data, id: item.id, protocolVersion: WORKER_PROTOCOL_VERSION, op: item.op });
      if (Buffer.byteLength(message) > MAX_MESSAGE_BYTES) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Worker request exceeded protocol budget.');
      if (!this.child) throw new Error('Worker missing after start');
      this.child.stdin.write(message + '\n');
    } catch (error) {
      if (item === this.current && !item.settling) await this.failCurrent(error instanceof DocumentError ? error : new DocumentError('DOCUMENT_BACKEND_UNAVAILABLE', this.launch.startupMessage ?? 'Python worker could not start; run setup and doctor.'));
    }
  }

  finish(item: QueueItem, error: unknown, result?: WorkerResult) {
    if (item !== this.current) return;
    clearTimeout(item.timer);
    item.signal?.removeEventListener('abort', item.cancel);
    this.current = null;
    if (error) item.reject(error); else if (result) item.resolve(result);
    queueMicrotask(() => void this.drain());
  }

  async failCurrent(error: unknown): Promise<void> {
    if (this.failure) return this.failure;
    const item = this.current;
    if (item) { item.settling = true; clearTimeout(item.timer); }
    this.failure = (async () => {
      let failure = error;
      try { await this.stopProcess(); }
      catch (cleanupError) { failure = cleanupError; }
      if (item) this.finish(item, failure);
    })();
    try { await this.failure; }
    finally { this.failure = null; }
  }

  private stopWhenIdle() {
    clearTimeout(this.idle);
    if (!this.child) return;
    this.idle = setTimeout(() => {
      if (!this.current && !this.queue.length && !this.closed) void this.stopProcess().catch(() => {});
    }, this.idleMs);
    this.idle.unref();
  }

  async stopProcess(): Promise<void> {
    clearTimeout(this.idle);
    if (this.stopping) return this.stopping;
    const child = this.child;
    if (!child) return;
    this.stopping = (async () => {
      if (!child.pid) return;
      const alreadyExited = child.exitCode !== null || child.signalCode !== null;
      const exited = alreadyExited ? Promise.resolve() : once(child, 'exit').catch(() => {});
      if (process.platform === 'win32' && this.launch.windowsProcessTree === false) {
        if (!alreadyExited) child.kill();
      } else if (process.platform === 'win32') {
        if (alreadyExited) return;
        await new Promise<void>(resolveKill => {
          const killer = spawn('taskkill.exe', ['/PID', String(child.pid), '/T', '/F'], { windowsHide: true, stdio: 'ignore' });
          const timer = setTimeout(() => { killer.kill(); child.kill(); resolveKill(); }, 5000);
          killer.once('error', () => { clearTimeout(timer); child.kill(); resolveKill(); });
          killer.once('exit', code => { clearTimeout(timer); if (code !== 0 && child.exitCode === null) child.kill(); resolveKill(); });
        });
      } else {
        try { process.kill(-child.pid, 'SIGKILL'); } catch { child.kill('SIGKILL'); }
      }
      let deadline: ReturnType<typeof setTimeout> | undefined;
      try {
        await Promise.race([exited, new Promise((_, reject) => {
          deadline = setTimeout(() => reject(new DocumentError('DOCUMENT_PROCESS_CLEANUP_FAILED', 'Owned worker did not exit after termination; its private artifacts were retained for cleanup.')), 10000);
        })]);
      } finally { clearTimeout(deadline); }
    })();
    try {
      await this.stopping;
      if (this.child === child) { this.child = null; this.generation++; }
      this.cleanupFailure = null;
    } catch (error) {
      this.cleanupFailure = error;
      this.closed = true;
      for (const item of this.queue.splice(0)) {
        clearTimeout(item.timer);
        item.signal?.removeEventListener('abort', item.cancel);
        item.reject(error);
      }
      throw error;
    } finally { this.stopping = null; }
  }

  async dispose() {
    this.closed = true;
    for (const item of this.queue.splice(0)) {
      clearTimeout(item.timer);
      item.signal?.removeEventListener('abort', item.cancel);
      item.reject(abortError());
    }
    if (this.current) await this.failCurrent(abortError()); else await this.stopProcess();
  }
}
