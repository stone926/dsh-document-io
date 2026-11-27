import { setImmediate as yieldLoop } from 'node:timers/promises';
import { createInflateRaw } from 'node:zlib';
import { aborted, abortError } from './errors.js';

const CHUNK_BYTES = 64 * 1024;

export async function* zipMemberChunks(packed: Buffer, method: number, signal?: AbortSignal): AsyncGenerator<Buffer> {
  aborted(signal);
  if (method === 0) {
    for (let offset = 0; offset < packed.length; offset += CHUNK_BYTES) {
      aborted(signal);
      yield packed.subarray(offset, offset + CHUNK_BYTES);
      await yieldLoop();
    }
    return;
  }
  const inflater = createInflateRaw({ chunkSize: CHUNK_BYTES });
  const closed = new Promise<void>(resolve => inflater.once('close', () => resolve()));
  const cancel = () => inflater.destroy(abortError());
  inflater.on('error', () => {});
  signal?.addEventListener('abort', cancel, { once: true });
  try {
    aborted(signal);
    inflater.end(packed);
    for await (const content of inflater) {
      aborted(signal);
      const chunk = content as Buffer;
      for (let offset = 0; offset < chunk.length; offset += CHUNK_BYTES) {
        yield chunk.subarray(offset, offset + CHUNK_BYTES);
        await yieldLoop();
      }
    }
    if (inflater.bytesWritten !== packed.length) throw new Error('Unconsumed compressed member data.');
  } finally {
    signal?.removeEventListener('abort', cancel);
    if (!inflater.destroyed) inflater.destroy();
    await closed;
  }
}
