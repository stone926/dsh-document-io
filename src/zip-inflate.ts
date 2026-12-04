import { setImmediate as yieldLoop } from 'node:timers/promises';
import { createInflateRaw, inflateRawSync, type InflateRaw } from 'node:zlib';
import { aborted, abortError, memoryFailure } from './errors.js';

const CHUNK_BYTES = 64 * 1024;

function inflateSmallMember(packed: Buffer, size: number): Buffer | undefined {
  try {
    const { buffer, engine } = inflateRawSync(packed, { maxOutputLength: size, info: true }) as unknown as { buffer: Buffer; engine: InflateRaw };
    if (engine.bytesWritten === packed.length) return buffer;
  } catch (error) {
    const exhausted = memoryFailure(error);
    if (exhausted) throw exhausted;
    return undefined;
  }
}

export async function* zipMemberChunks(packed: Buffer, method: number, size: number, signal?: AbortSignal): AsyncGenerator<Buffer> {
  aborted(signal);
  if (method === 0) {
    for (let offset = 0; offset < packed.length; offset += CHUNK_BYTES) {
      aborted(signal);
      yield packed.subarray(offset, offset + CHUNK_BYTES);
      await yieldLoop();
    }
    return;
  }
  if (size > 0 && size <= CHUNK_BYTES && packed.length <= CHUNK_BYTES) {
    const content = inflateSmallMember(packed, size);
    if (content) {
      await yieldLoop();
      aborted(signal);
      if (content.length) yield content;
      aborted(signal);
      return;
    }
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
