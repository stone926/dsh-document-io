import { randomUUID } from 'node:crypto';
import { link, lstat, open, rm } from 'node:fs/promises';
import { basename, dirname, join } from 'node:path';
import { FsError } from '@deepseek-ai/dsh-fs';

export interface PublishedFileId {
  dev: bigint;
  ino: bigint;
  mtimeNs: bigint;
}

export async function isPublishedFile(path: string, id: PublishedFileId): Promise<boolean> {
  try {
    const info = await lstat(path, { bigint: true });
    return info.isFile() && info.dev === id.dev && info.ino === id.ino
      && info.mtimeNs === id.mtimeNs;
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'ENOENT') return false;
    throw error;
  }
}

export async function publishLocalBinary(
  path: string, data: Buffer, signal: AbortSignal | undefined, onPublished: (id: PublishedFileId) => void,
): Promise<void> {
  signal?.throwIfAborted();
  const staging = join(dirname(path), `.${basename(path)}.${randomUUID()}.stage`);
  const handle = await open(staging, 'wx', 0o600);
  try {
    try {
      await handle.writeFile(data, { signal });
      await handle.sync();
    } finally {
      await handle.close();
    }
    const identity = await lstat(staging, { bigint: true });
    signal?.throwIfAborted();
    try {
      await link(staging, path);
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === 'EEXIST') {
        throw new FsError('Export target was concurrently created.', 'FS_NOT_OBSERVED');
      }
      throw error;
    }
    onPublished(identity);
  } finally {
    await rm(staging, { force: true });
  }
}
