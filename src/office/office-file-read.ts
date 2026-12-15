import { createHash, randomUUID } from 'node:crypto';
import { constants, type Stats } from 'node:fs';
import { lstat, open, realpath } from 'node:fs/promises';
import { isAbsolute } from 'node:path';
import { inside } from '../cache.js';
import { DocumentError, aborted, sizeBudgetError } from '../errors.js';
import type { OfficeHostSource } from './office-host.js';
import type { OfficeSnapshot } from './office-types.js';

function sameFile(a: Stats, b: Stats) {
  return b.isFile() && a.dev === b.dev && a.ino === b.ino && a.size === b.size
    && a.mtimeMs === b.mtimeMs && a.ctimeMs === b.ctimeMs;
}

async function ownedPath(root: string, file: string, invalid: () => Error) {
  if (!isAbsolute(root) || !isAbsolute(file) || !inside(root, file)) throw invalid();
  const [directory, path] = await Promise.all([realpath(root), realpath(file)]);
  if (!inside(directory, path)) throw invalid();
  return path;
}

interface OfficeFileReadOptions {
  signal?: AbortSignal;
  invalid: () => Error;
  admit: (size: number) => void;
}

export async function readOwnedOfficeFile(root: string, file: string, { signal, invalid, admit }: OfficeFileReadOptions) {
  aborted(signal);
  const path = await ownedPath(root, file, invalid);
  const entry = await lstat(file);
  if (!entry.isFile() || entry.isSymbolicLink()) throw invalid();
  admit(entry.size);
  const handle = await open(path, constants.O_RDONLY | (constants.O_NOFOLLOW ?? 0) | (constants.O_NONBLOCK ?? 0));
  try {
    const pinned = await handle.stat();
    if (!sameFile(entry, pinned) || await ownedPath(root, file, invalid) !== path) throw invalid();
    const bytes = Buffer.allocUnsafe(pinned.size);
    let offset = 0;
    while (offset < bytes.length) {
      aborted(signal);
      const { bytesRead } = await handle.read(bytes, offset, Math.min(bytes.length - offset, 1024 * 1024), offset);
      if (!bytesRead) throw invalid();
      offset += bytesRead;
    }
    const after = await handle.stat();
    if (!sameFile(pinned, after) || !sameFile(pinned, await lstat(file)) || await ownedPath(root, file, invalid) !== path) throw invalid();
    aborted(signal);
    return bytes;
  } finally { await handle.close(); }
}

export async function snapshotHostSource(snapshot: OfficeSnapshot, maxInputBytes: number, signal?: AbortSignal,
  validateInput?: (bytes: Uint8Array) => void): Promise<OfficeHostSource> {
  const invalid = () => new DocumentError('DOCUMENT_SOURCE_CHANGED', 'The Office input snapshot is no longer available in its original form.',
    { stage: 'inspect', reason: 'source-changed', retryable: true });
  const admit = (size: number, limit: number) => {
    if (size > limit) throw sizeBudgetError('Office snapshot exceeds its input budget', size, limit, { stage: 'inspect', reason: 'input-too-large' });
  };
  aborted(signal);
  await ownedPath(snapshot.directory, snapshot.file, invalid);
  const entry = await lstat(snapshot.file);
  if (!entry.isFile() || entry.isSymbolicLink()) throw invalid();
  admit(entry.size, maxInputBytes);
  aborted(signal);
  const key = `document-io-snapshot:${snapshot.hash}:${randomUUID()}`;
  const version = snapshot.version ?? snapshot.hash;
  return { key, version, bytes: entry.size, read: async (activeSignal, limit) => {
    const bytes = await readOwnedOfficeFile(snapshot.directory, snapshot.file, {
      signal: activeSignal, invalid, admit: size => {
        admit(size, Math.min(limit, maxInputBytes));
        if (size !== entry.size) throw invalid();
      },
    });
    if (createHash('sha256').update(bytes).digest('hex') !== snapshot.hash) throw invalid();
    validateInput?.(bytes);
    return { bytes, version };
  } };
}
