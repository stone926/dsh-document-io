import { constants } from 'node:fs';
import { copyFile, mkdir, open, readFile, writeFile, rename, rm, lstat, realpath } from 'node:fs/promises';
import { join, resolve, relative, isAbsolute } from 'node:path';
import { createHash, randomUUID } from 'node:crypto';
import { DocumentError, abortError, aborted, assertWorkerProtocol, sizeBudgetError } from './errors.js';

export function cachedArtifact(value: { artifacts: Record<string, Buffer> }, name: string): Buffer {
  const bytes = value.artifacts[name];
  assertWorkerProtocol(Buffer.isBuffer(bytes));
  return bytes;
}

export function inside(root: string, filename: string) {
  const remainder = relative(resolve(root), resolve(filename));
  return remainder !== '' && remainder !== '..' && !remainder.startsWith(`..${process.platform === 'win32' ? '\\' : '/'}`) && !isAbsolute(remainder);
}

async function artifactPath(directory: string, filename: unknown, maxBytes: number) {
  if (typeof filename !== 'string' || !filename || isAbsolute(filename) || filename.includes('\\') || filename.split('/').some(p => p === '..' || p === '.' || !p)) {
    throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Worker returned an unsafe artifact name.');
  }
  const pathname = resolve(directory, filename);
  if (!inside(directory, pathname)) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Artifact escaped the job directory.');
  const info = await lstat(pathname);
  if (!info.isFile() || info.isSymbolicLink() || !inside(await realpath(directory), await realpath(pathname))) {
    throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Worker artifact is invalid.');
  }
  if (info.size > maxBytes) throw sizeBudgetError('Worker artifact exceeds its size budget', info.size, maxBytes);
  return {pathname,info};
}

export async function readArtifact(directory: string, filename: unknown, maxBytes: number) {
  const {pathname} = await artifactPath(directory, filename, maxBytes);
  const bytes = await readFile(pathname);
  if (bytes.length > maxBytes) throw sizeBudgetError('Worker artifact exceeds its size budget', bytes.length, maxBytes);
  return bytes;
}

export async function readArtifactRange(directory: string, filename: string, offset: number, length: number, maxFileBytes: number, signal?: AbortSignal) {
  aborted(signal);
  const { pathname, info } = await artifactPath(directory, filename, maxFileBytes);
  const changed = () => new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Artifact changed while reading a byte range.');
  if (!Number.isSafeInteger(offset) || offset < 0 || !Number.isSafeInteger(length) || length < 1 || length > info.size - offset) {
    throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid artifact byte range.');
  }
  const handle = await open(pathname, 'r');
  try {
    const pinned = await handle.stat();
    if (!pinned.isFile() || pinned.dev !== info.dev || pinned.ino !== info.ino || pinned.size !== info.size) throw changed();
    const bytes = Buffer.allocUnsafe(length);
    for (let read = 0; read < length;) {
      aborted(signal);
      const piece = await handle.read(bytes, read, Math.min(length - read, 1024 * 1024), offset + read);
      if (!piece.bytesRead) throw changed();
      read += piece.bytesRead;
    }
    const after = await handle.stat(), current = await lstat(pathname);
    if (after.size !== pinned.size || after.mtimeMs !== pinned.mtimeMs || !current.isFile() || current.isSymbolicLink() || current.dev !== pinned.dev || current.ino !== pinned.ino) throw changed();
    aborted(signal);
    return bytes;
  } finally { await handle.close(); }
}

export async function readArtifactsWithin(
  directory: string,
  files: readonly { name: string; filename: unknown; maxBytes: number }[],
  totalBytes: number,
  subject: string,
): Promise<Record<string, Buffer>> {
  const artifacts: Record<string, Buffer> = {};
  let used = 0;
  for (const { name, filename, maxBytes } of files) {
    const { pathname, info } = await artifactPath(directory, filename, maxBytes);
    const admit = (size: number) => {
      if (size > maxBytes) throw sizeBudgetError('Worker artifact exceeds its size budget', size, maxBytes);
      if (used + size > totalBytes) throw sizeBudgetError(`${subject} exceed their total byte budget`, used + size, totalBytes);
    };
    admit(info.size);
    const bytes = await readFile(pathname);
    admit(bytes.length);
    artifacts[name] = bytes;
    used += bytes.length;
  }
  return artifacts;
}

export async function hashArtifact(directory: string, filename: unknown, maxBytes: number, observe?: (chunk: Buffer) => void) {
  const {pathname,info} = await artifactPath(directory, filename, maxBytes);
  const handle = await open(pathname, 'r');
  try {
    const pinned = await handle.stat();
    if (!pinned.isFile() || pinned.dev !== info.dev || pinned.ino !== info.ino || pinned.size !== info.size) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Worker artifact changed while opening.');
    const hash = createHash('sha256'), buffer = Buffer.allocUnsafe(1024 * 1024);
    let size = 0;
    for (;;) {
      const {bytesRead} = await handle.read(buffer, 0, buffer.length, size);
      if (!bytesRead) break;
      size += bytesRead;
      if (size > maxBytes) throw sizeBudgetError('Worker artifact exceeds its size budget', size, maxBytes);
      const chunk = buffer.subarray(0, bytesRead);
      hash.update(chunk);
      observe?.(chunk);
    }
    const after = await handle.stat(), current = await lstat(pathname);
    if (size !== pinned.size || after.size !== pinned.size || after.mtimeMs !== pinned.mtimeMs || !current.isFile() || current.isSymbolicLink() || current.dev !== pinned.dev || current.ino !== pinned.ino) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Worker artifact changed while hashing.');
    return hash.digest('hex');
  } finally { await handle.close(); }
}

export interface CacheValue<M> { metadata: M; artifacts: Record<string, Buffer> }
interface CacheEntry<M> { metadata: M; sizes: Record<string, number>; bytes: number; pins: number }
export class ArtifactCache<M = Record<string, unknown>> {
  root: string;
  maxBytes: number;
  entries = new Map<string, CacheEntry<M>>();
  constructor(root: string, maxBytes: number) {
    this.root = root;
    this.maxBytes = maxBytes;
  }

  private pin(key: string, entry: CacheEntry<M>) {
    entry.pins++;
    this.entries.delete(key);
    this.entries.set(key, entry);
  }

  async get(key: string, names?: string[], admit?: (entry: { metadata: M; sizes: Readonly<Record<string, number>> }) => void): Promise<CacheValue<M> | null> {
    const entry = this.entries.get(key);
    if (!entry) return null;
    admit?.(entry);
    this.pin(key, entry);
    try {
      const artifacts: Record<string, Buffer> = {};
      for (const [name, size] of Object.entries(entry.sizes)) {
        if (names && !names.includes(name)) continue;
        artifacts[name] = await readArtifact(join(this.root, key), name, size);
      }
      return { metadata: structuredClone(entry.metadata), artifacts };
    } finally { entry.pins--; }
  }

  async copyArtifact(key: string, name: string, destination: string, signal?: AbortSignal): Promise<M | undefined> {
    aborted(signal);
    const entry = this.entries.get(key);
    if (!entry || !Object.hasOwn(entry.sizes, name)) return;
    this.pin(key, entry);
    let copied = false;
    try {
      const size = entry.sizes[name]!;
      const { pathname, info } = await artifactPath(join(this.root, key), name, size);
      const changed = () => new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Cached artifact changed while copying.');
      if (info.size !== size) throw changed();
      aborted(signal);
      await copyFile(pathname, destination, constants.COPYFILE_EXCL | constants.COPYFILE_FICLONE);
      copied = true;
      const current = await lstat(pathname);
      if (!current.isFile() || current.isSymbolicLink() || current.dev !== info.dev || current.ino !== info.ino
        || current.size !== info.size || current.mtimeMs !== info.mtimeMs || (await lstat(destination)).size !== size) throw changed();
      aborted(signal);
      return structuredClone(entry.metadata);
    } catch (error) {
      if (copied) await rm(destination, { force: true });
      throw error;
    } finally { entry.pins--; }
  }

  async put(key: string, metadata: M, artifacts: Record<string, Uint8Array>) {
    if (!/^[a-f0-9]{64}$/.test(key)) throw new TypeError('Invalid cache key');
    if (this.entries.has(key)) return;
    const sizes: Record<string, number> = {};
    let bytes = 0;
    for (const [name, value] of Object.entries(artifacts)) {
      if (!/^[\w.-]+$/.test(name)) throw new TypeError('Invalid cached artifact name');
      sizes[name] = value.length;
      bytes += value.length;
    }
    if (bytes > this.maxBytes) return;
    const manifest = JSON.stringify({ protocolVersion: 3, complete: true, metadata, sizes });
    bytes += Buffer.byteLength(manifest);
    if (bytes > this.maxBytes) return;
    await mkdir(this.root, { recursive: true, mode: 0o700 });
    const temporary = join(this.root, `.partial-${randomUUID()}`);
    const destination = join(this.root, key);
    await mkdir(temporary, { mode: 0o700 });
    try {
      for (const [name, value] of Object.entries(artifacts)) {
        await writeFile(join(temporary, name), value, { flag: 'wx', mode: 0o600 });
      }
      await writeFile(join(temporary, '.cache-manifest.json'), manifest, { flag: 'wx', mode: 0o600 });
      await rename(temporary, destination);
      this.entries.set(key, { metadata: structuredClone(metadata), sizes, bytes, pins: 0 });
      await this.evict();
    } finally { await rm(temporary, { recursive: true, force: true }); }
  }

  async evict() {
    let total = [...this.entries.values()].reduce((sum, entry) => sum + entry.bytes, 0);
    for (const [key, entry] of this.entries) {
      if (total <= this.maxBytes) break;
      if (entry.pins) continue;
      this.entries.delete(key);
      total -= entry.bytes;
      await rm(join(this.root, key), { recursive: true, force: true });
    }
  }
}

interface FlightEntry { controller: AbortController; waiters: number; done: boolean; promise: Promise<unknown> }
export class SingleFlight {
  flights = new Map<string, FlightEntry>();
  active = new Set<FlightEntry>();
  maxFlights: number;
  closed = false;
  constructor(maxFlights = 33) { this.maxFlights = maxFlights; }

  run<T>(key: string, work: (signal: AbortSignal) => T | PromiseLike<T>, signal?: AbortSignal): Promise<T> {
    aborted(signal);
    if (this.closed) return Promise.reject(abortError());
    let entry = this.flights.get(key);
    if (!entry) {
      if (this.active.size >= this.maxFlights) return Promise.reject(new DocumentError('DOCUMENT_BUSY', 'Document queue is full.', { retryable: true }));
      entry = { controller: new AbortController(), waiters: 0, done: false, promise: Promise.resolve() };
      const created = entry;
      this.flights.set(key, entry);
      try { entry.promise = Promise.resolve(work(entry.controller.signal)); }
      catch (error) { entry.promise = Promise.reject(error); }
      entry.promise = entry.promise.finally(() => {
        created.done = true;
        this.active.delete(created);
        if (this.flights.get(key) === created) this.flights.delete(key);
      });
      this.active.add(entry);
      entry.promise.catch(() => {});
    }
    const flight = entry;
    flight.waiters++;
    return new Promise((resolveWaiter, reject) => {
      let settled = false;
      const settle = (error: unknown, result?: T) => {
        if (settled) return;
        settled = true;
        signal?.removeEventListener('abort', cancel);
        flight.waiters--;
        if (!flight.waiters && !flight.done) {
          flight.controller.abort();
          if (this.flights.get(key) === flight) this.flights.delete(key);
        }
        if (error) reject(error); else resolveWaiter(result as T);
      };
      const cancel = () => settle(abortError());
      signal?.addEventListener('abort', cancel, { once: true });
      if (signal?.aborted) cancel();
      flight.promise.then(result => settle(null, result as T), error => settle(error));
    });
  }

  async close() {
    this.closed = true;
    const entries = [...this.active];
    for (const entry of entries) entry.controller.abort();
    await Promise.allSettled(entries.map(entry => entry.promise));
  }
}
