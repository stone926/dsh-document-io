import { createHash, randomBytes } from 'node:crypto';
import { constants, createReadStream } from 'node:fs';
import { copyFile, lstat, readFile, rename, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { aborted, DocumentError } from './errors.js';

const errorCode = (error: unknown) => (error as NodeJS.ErrnoException | undefined)?.code;

export async function replaceFile(staging: string, target: string, signal?: AbortSignal): Promise<void> {
  for (let attempt = 0; ; attempt++) {
    aborted(signal);
    try {
      await rename(staging, target);
      return;
    } catch (error) {
      const transient = process.platform === 'win32' && ['EPERM', 'EACCES', 'EBUSY'].includes(String(errorCode(error)));
      if (!transient || attempt >= 8) throw error;
      await new Promise(resolve => setTimeout(resolve, Math.min(5 * (attempt + 1), 40)));
    }
  }
}

export function addressedDigestName(digest: string, suffix: string): string {
  return `${digest}.${suffix}`;
}

export function addressedDigest(name: string): string | undefined {
  return /^([0-9a-f]{64})\.[a-z0-9]+$/.exec(name)?.[1];
}

export function addressedName(bytes: Uint8Array, suffix: string): string {
  return addressedDigestName(createHash('sha256').update(bytes).digest('hex'), suffix);
}

async function holds(path: string, bytes: Buffer): Promise<boolean> {
  const info = await lstat(path);
  if (!info.isFile() || info.isSymbolicLink()) {
    throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Stored content is not a regular file.', { stage: 'register' });
  }
  return info.size === bytes.length && (await readFile(path)).equals(bytes);
}

async function replaceWith(directory: string, path: string, bytes: Buffer): Promise<void> {
  const staging = join(directory, `.addressed-${randomBytes(12).toString('hex')}`);
  let moved = false;
  try {
    await writeFile(staging, bytes, { flag: 'wx', mode: 0o600 });
    try {
      await replaceFile(staging, path);
      moved = true;
    } catch (error) {
      if (!await holds(path, bytes).catch(() => false)) throw error;
    }
  } finally {
    if (!moved) await rm(staging, { force: true });
  }
}

const storing = new Map<string, Promise<void>>();

export function storeAddressed(directory: string, name: string, bytes: Buffer): Promise<void> {
  const path = join(directory, name);
  let store = storing.get(path);
  if (!store) {
    store = writeAddressed(directory, path, bytes).finally(() => { storing.delete(path); });
    storing.set(path, store);
  }
  return store;
}

async function writeAddressed(directory: string, path: string, bytes: Buffer): Promise<void> {
  try {
    if (await holds(path, bytes)) return;
  } catch (error) {
    if (errorCode(error) !== 'ENOENT') throw error;
  }
  await replaceWith(directory, path, bytes);
}

async function fileDigest(path: string): Promise<string | undefined> {
  const info = await lstat(path).catch(error => {
    if (errorCode(error) === 'ENOENT') return undefined;
    throw error;
  });
  if (!info) return undefined;
  if (!info.isFile() || info.isSymbolicLink()) {
    throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Stored content is not a regular file.', { stage: 'register' });
  }
  const digest = createHash('sha256');
  for await (const chunk of createReadStream(path)) digest.update(chunk as Buffer);
  return digest.digest('hex');
}

export function storeAddressedFile(directory: string, name: string, source: string): Promise<void> {
  const path = join(directory, name);
  const pending = storing.get(path);
  if (pending) return pending.then(() => rm(source, { force: true }));
  const store = moveAddressed(directory, path, addressedDigest(name)!, source).finally(() => { storing.delete(path); });
  storing.set(path, store);
  return store;
}

async function moveAddressed(directory: string, path: string, digest: string, source: string): Promise<void> {
  if (await fileDigest(path) !== digest) {
    try {
      await replaceFile(source, path);
      return;
    } catch (error) {
      if (errorCode(error) === 'EXDEV') {
        const staging = join(directory, `.addressed-${randomBytes(12).toString('hex')}`);
        try {
          await copyFile(source, staging, constants.COPYFILE_EXCL);
          await replaceFile(staging, path);
        } finally {
          await rm(staging, { force: true });
        }
      } else if (await fileDigest(path).catch(() => undefined) !== digest) {
        throw error;
      }
    }
  }
  await rm(source, { force: true });
}
