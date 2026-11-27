import { mkdir, lstat, realpath, readFile, writeFile, rename, rm, open, readdir } from 'node:fs/promises';
import { resolve, join, relative, isAbsolute, dirname } from 'node:path';
import { randomUUID, createHash } from 'node:crypto';
import { retryLockOpen } from './lock-file.js';

export const setupHash = (value: string | Uint8Array) => createHash('sha256').update(value).digest('hex');
export class SetupError extends Error {
  readonly isDocioSetupError = true;
  constructor(public code: string, message: string, public retryable = false) { super(message); this.name = 'SetupError'; }
}
export function isSetupError(error: unknown): error is SetupError {
  return isRecord(error) && error.isDocioSetupError === true && error.name === 'SetupError' &&
    typeof error.code === 'string' && /^SETUP_[A-Z_]{1,80}$/.test(error.code) && typeof error.message === 'string' &&
    error.message.length <= 2048 && typeof error.retryable === 'boolean';
}
export const isRecord = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value);
export function processAlive(pid: number): boolean {
  if (!Number.isSafeInteger(pid) || pid < 1) return false;
  try { process.kill(pid, 0); return true; } catch (error) { return isRecord(error) && error.code === 'EPERM'; }
}
export function checkSignal(signal?: AbortSignal) {
  if (signal?.aborted) throw new SetupError('SETUP_CANCELLED', 'Environment preparation was cancelled.');
}
export async function delay(ms: number, signal?: AbortSignal): Promise<void> {
  checkSignal(signal);
  await new Promise<void>((done, reject) => {
    const abort = () => { clearTimeout(timer); reject(new SetupError('SETUP_CANCELLED', 'Environment preparation was cancelled.')); };
    const timer = setTimeout(() => { signal?.removeEventListener('abort', abort); done(); }, ms);
    signal?.addEventListener('abort', abort, { once: true });
  });
}

interface LockClaim {
  pid: number;
  token: string;
  choosing: boolean;
  ticket: number;
}

export class SetupStorage {
  readonly root: string;
  constructor(home: string) { this.root = resolve(home, 'document-io'); }
  async path(name: string, createParent = false): Promise<string> {
    if (!name || name.includes('\\') || name.split('/').some(part => !part || part === '.' || part === '..') || isAbsolute(name) || /^[a-z]:/i.test(name)) throw new SetupError('SETUP_STORAGE_UNSAFE', 'Invalid private storage path.');
    if (createParent) await mkdir(dirname(this.root), { recursive: true });
    let current = this.root;
    const directories = [this.root, ...name.split('/').slice(0, -1).map(part => current = join(current, part))];
    for (const directory of directories) {
      if (createParent) await mkdir(directory).catch(error => { if (!isRecord(error) || error.code !== 'EEXIST') throw error; });
      const info = await lstat(directory).catch(error => { if (isRecord(error) && error.code === 'ENOENT') return null; throw error; });
      if (info && (!info.isDirectory() || info.isSymbolicLink())) throw new SetupError('SETUP_STORAGE_UNSAFE', 'Private storage contains a redirected directory.');
    }
    const target = join(this.root, ...name.split('/'));
    const info = await lstat(target).catch(error => { if (isRecord(error) && error.code === 'ENOENT') return null; throw error; });
    if (info?.isSymbolicLink()) throw new SetupError('SETUP_STORAGE_UNSAFE', 'Private storage contains a redirected file.');
    return target;
  }
  async read<T>(name: string): Promise<T | null> {
    try { return JSON.parse(await readFile(await this.path(name), 'utf8')) as T; }
    catch (error) { if (isRecord(error) && error.code === 'ENOENT') return null; throw error; }
  }
  async write(name: string, value: unknown): Promise<void> {
    const filename = await this.path(name, true);
    const temporary = `${filename}.${randomUUID()}.tmp`;
    try {
      await writeFile(temporary, JSON.stringify(value, null, 2) + '\n', { flag: 'wx', mode: 0o600 });
      for (let attempt = 0; ; attempt++) {
        await this.path(name);
        try { await rename(temporary, filename); break; }
        catch (error) {
          if (process.platform !== 'win32' || attempt >= 30 || !isRecord(error) || !['EPERM', 'EBUSY', 'EACCES'].includes(String(error.code))) throw error;
          await delay(Math.min(10 + attempt * 5, 100));
        }
      }
    } finally { await rm(temporary, { force: true }); }
  }
  async remove(name: string): Promise<void> { await rm(await this.path(name), { force: true }); }
  async directory(name: string): Promise<string> {
    const marker = await this.path(`${name}/.directory`, true);
    return dirname(marker);
  }
  async list(name: string): Promise<string[]> {
    const target = await this.path(name);
    return readdir(target).catch(error => { if (isRecord(error) && error.code === 'ENOENT') return []; throw error; });
  }
  async removeGeneration(generation: string, token: string): Promise<void> {
    if (!/^[a-f0-9-]{36}$/.test(generation)) throw new SetupError('SETUP_STORAGE_UNSAFE', 'Invalid environment generation.');
    const prefix = `environments/${generation}`;
    const owner = await this.read<{ token: string; state: string }>(`${prefix}/owner.json`);
    if (!owner || owner.token !== token || owner.state !== 'preparing') throw new SetupError('SETUP_STORAGE_UNSAFE', 'Only an owned uncommitted candidate can be removed.');
    const directory = await this.path(prefix);
    const canonicalRoot = await realpath(this.root), actual = await realpath(directory);
    if (relative(canonicalRoot, actual).replaceAll('\\', '/') !== prefix) throw new SetupError('SETUP_STORAGE_UNSAFE', 'Candidate escaped private storage.');
    const visit = async (dir: string): Promise<void> => {
      for (const entry of await readdir(dir, { withFileTypes: true })) {
        if (entry.isSymbolicLink()) {
          const target = await import('node:fs/promises').then(fs => fs.stat(join(dir, entry.name))).catch(() => null);
          if (target?.isDirectory()) throw new SetupError('SETUP_STORAGE_UNSAFE', 'Candidate contains a redirected directory.');
        } else if (entry.isDirectory()) await visit(join(dir, entry.name));
      }
    };
    await visit(directory);
    await rm(directory, { recursive: true, force: true });
  }
  async lock(key: string, signal?: AbortSignal, timeoutMs = 30 * 60_000): Promise<() => Promise<void>> {
    if (!/^[a-z0-9-]{1,128}$/.test(key)) throw new SetupError('SETUP_STORAGE_UNSAFE', 'Invalid lock identity.');
    const prefix = 'locks/' + key;
    const token = randomUUID(), filename = process.pid + '-' + token + '.json';
    const name = prefix + '/' + filename;
    const target = await this.path(name, true);
    const handle = await open(target, 'wx', 0o600);
    try {
      try { await handle.writeFile(JSON.stringify({ pid: process.pid, token, choosing: true, ticket: 0 })); }
      finally { await handle.close(); }
    } catch (error) {
      await rm(target, { force: true });
      throw error;
    }
    const deadline = Date.now() + timeoutMs;
    let waitedForPeer = false;
    const checkWait = () => {
      checkSignal(signal);
      if (waitedForPeer && Date.now() >= deadline) {
        throw new SetupError('SETUP_BUSY', 'Another preparation owns this resource. Retry after it finishes.', true);
      }
    };
    const waitForPeer = async (ms: number) => {
      waitedForPeer = true;
      const remaining = deadline - Date.now();
      if (remaining > 0) await delay(Math.min(ms, remaining), signal);
      checkWait();
    };
    const peers = async () => {
      checkWait();
      const records: Array<{ name: string; choosing: boolean; ticket: number }> = [];
      for (const entry of await this.list(prefix)) {
        const match = /^(\d+)-([a-f0-9-]{36})\.json$/.exec(entry);
        if (!match || entry === filename || !processAlive(Number(match[1]))) continue;
        let value: LockClaim | null;
        try {
          value = await retryLockOpen(() => this.read<LockClaim>(prefix + '/' + entry), waitForPeer);
        } catch (error) {
          if (!(error instanceof SyntaxError)) throw error;
          records.push({ name: entry, choosing: true, ticket: 0 });
          continue;
        }
        if (!value) continue;
        if (value.pid !== Number(match[1]) || value.token !== match[2] || typeof value.choosing !== 'boolean' || !Number.isSafeInteger(value.ticket) || value.ticket < 0) throw new SetupError('SETUP_LOCK_INVALID', 'An active resource lock has an invalid ownership record.');
        records.push({ name: entry, choosing: value.choosing, ticket: value.ticket });
      }
      return records;
    };
    const release = async () => {
      const value = await this.read<{ token: string }>(name);
      if (value?.token === token) await this.remove(name);
    };
    try {
      const ticket = Math.max(0, ...(await peers()).map(peer => peer.ticket)) + 1;
      checkWait();
      if (!Number.isSafeInteger(ticket)) throw new SetupError('SETUP_LOCK_INVALID', 'Resource lock counter exceeded its safe range.');
      await this.write(name, { pid: process.pid, token, choosing: false, ticket });
      for (;;) {
        const blocked = (await peers()).some(peer => peer.choosing || (peer.ticket > 0 && (peer.ticket < ticket || (peer.ticket === ticket && peer.name < filename))));
        checkWait();
        if (!blocked) return release;
        await waitForPeer(50);
      }
    } catch (error) { await release(); throw error; }
  }
}
