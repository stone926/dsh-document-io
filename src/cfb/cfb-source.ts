import { closeSync, fstatSync, openSync, readSync, writeSync } from 'node:fs';
import { DocumentError, sizeBudgetError } from '../errors.js';

export const CFB_SIGNATURE = Buffer.from('d0cf11e0a1b11ae1', 'hex');
const CACHE_BLOCK = 64 * 1024;
const CACHE_BLOCKS = 8;

export function hasCfbSignature(bytes: Uint8Array): boolean {
  return CFB_SIGNATURE.every((byte, position) => bytes[position] === byte);
}

export type CfbMode = 'directory' | 'streams' | 'padding' | 'append-proof';

export class CfbProofError extends Error {
  constructor(readonly code: string, message: string, readonly details: Record<string, unknown> = {}) {
    super(message);
  }
}

export function cfbError(message: string, mode: CfbMode, reason = 'legacy-container-invalid'): never {
  if (mode === 'append-proof') throw new CfbProofError('DOC_BOOKMARK_CFB_INVALID', message);
  if (mode === 'directory') throw new DocumentError('DOCUMENT_CORRUPT', 'Document container cannot be read to identify its format.');
  throw new DocumentError('DOCUMENT_CORRUPT', message, {
    stage: 'inspect', backend: 'legacy-container', reason: mode === 'padding' ? 'legacy-container-padding-unproven' : reason,
  });
}

export function cfbBudget(message: string, mode?: CfbMode): never {
  if (mode === 'append-proof') throw new CfbProofError('DOC_BOOKMARK_BUDGET_EXCEEDED', message);
  throw new DocumentError('DOCUMENT_TOO_LARGE', message, {
    stage: 'inspect', backend: 'legacy-container', reason: 'legacy-budget-exceeded',
  });
}

export class CfbSource {
  readonly size: number;
  private data?: Buffer;
  private handle?: number;
  private readonly blocks = new Map<number, Buffer>();

  constructor(source: string | Uint8Array, private readonly mode: CfbMode, maximum: number, private readonly writable: boolean) {
    if (typeof source === 'string') {
      this.handle = openSync(source, writable ? 'r+' : 'r');
      try {
        const info = fstatSync(this.handle);
        if (!info.isFile()) cfbError('Input snapshot is unavailable.', mode);
        this.size = info.size;
        this.checkSize(maximum);
      } catch (error) {
        this.close();
        throw error;
      }
    } else {
      if (writable) throw new TypeError('Writable CFB sources must be files.');
      this.data = Buffer.from(source.buffer, source.byteOffset, source.byteLength);
      this.size = this.data.length;
      this.checkSize(maximum);
    }
  }

  private checkSize(maximum: number): void {
    if (this.size > maximum) throw sizeBudgetError('Document exceeds the input byte limit.', this.size, maximum, {
      stage: 'inspect', backend: 'legacy-container',
    });
  }

  close(): void {
    const handle = this.handle;
    this.handle = undefined;
    this.data = undefined;
    this.blocks.clear();
    if (handle !== undefined) closeSync(handle);
  }

  private block(index: number): Buffer {
    const cached = this.blocks.get(index);
    if (cached !== undefined) {
      this.blocks.delete(index);
      this.blocks.set(index, cached);
      return cached;
    }
    if (this.handle === undefined) throw new TypeError('CFB file is closed.');
    const start = index * CACHE_BLOCK;
    const size = Math.min(CACHE_BLOCK, this.size - start);
    const bytes = Buffer.allocUnsafe(size);
    for (let offset = 0; offset < size;) {
      const read = readSync(this.handle, bytes, offset, size - offset, start + offset);
      if (!read) cfbError('CFB file ended before its declared length.', this.mode);
      offset += read;
    }
    if (this.blocks.size >= CACHE_BLOCKS) this.blocks.delete(this.blocks.keys().next().value!);
    this.blocks.set(index, bytes);
    return bytes;
  }

  read(offset: number, length: number): Buffer {
    this.checkRange(offset, length);
    if (this.data !== undefined) return this.data.subarray(offset, offset + length);
    if (!length) return Buffer.alloc(0);
    const index = Math.floor(offset / CACHE_BLOCK);
    const start = offset % CACHE_BLOCK;
    if (start + length <= CACHE_BLOCK) return this.block(index).subarray(start, start + length);
    const result = Buffer.allocUnsafe(length);
    this.readInto(offset, length, result, 0);
    return result;
  }

  private checkRange(offset: number, length: number): void {
    if (offset < 0 || length < 0 || offset + length > this.size) cfbError('CFB sector reference is outside the existing file.', this.mode);
  }

  readInto(offset: number, length: number, destination: Buffer, start: number): void {
    this.checkRange(offset, length);
    if (start < 0 || start + length > destination.length) throw new RangeError('CFB destination does not contain the requested range.');
    if (this.data !== undefined) {
      this.data.copy(destination, start, offset, offset + length);
      return;
    }
    for (let copied = 0; copied < length;) {
      const position = offset + copied;
      const within = position % CACHE_BLOCK;
      const block = this.block(Math.floor(position / CACHE_BLOCK));
      copied += block.copy(destination, start + copied, within, Math.min(within + length - copied, block.length));
    }
  }

  write(offset: number, bytes: Buffer): void {
    if (!this.writable || this.handle === undefined) throw new TypeError('CFB file was not opened for writing.');
    for (let written = 0; written < bytes.length;) {
      const count = writeSync(this.handle, bytes, written, bytes.length - written, offset + written);
      if (!count) cfbError('The CFB preparation copy could not be written.', this.mode);
      written += count;
    }
    for (let index = Math.floor(offset / CACHE_BLOCK); index < Math.ceil((offset + bytes.length) / CACHE_BLOCK); index++) {
      this.blocks.delete(index);
    }
  }
}
