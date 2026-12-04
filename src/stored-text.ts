import { promisify } from 'node:util';
import { gzip, gzipSync, gunzip, gunzipSync } from 'node:zlib';
import { DocumentError, memoryFailure } from './errors.js';

const MIN_COMPRESS_BYTES = 4 * 1024;
const SYNC_COMPRESSION_BYTES = 256 * 1024;
const compress = promisify(gzip);
const expand = promisify(gunzip);

export async function encodeStoredText(bytes: Buffer): Promise<Buffer> {
  if (bytes.length < MIN_COMPRESS_BYTES) return bytes;
  const options = { level: 1 };
  const encoded = bytes.length <= SYNC_COMPRESSION_BYTES ? gzipSync(bytes, options) : await compress(bytes, options);
  return encoded.length <= bytes.length * 0.85 ? encoded : bytes;
}

export async function decodeStoredText(bytes: Buffer, maxBytes: number): Promise<Buffer> {
  if (bytes.length > maxBytes) throw tooLarge();
  if (bytes[0] !== 0x1f || bytes[1] !== 0x8b) return bytes;
  if (bytes.length < 18) throw invalid();
  const size = bytes.readUInt32LE(bytes.length - 4);
  if (size > maxBytes) throw tooLarge();
  if (size < MIN_COMPRESS_BYTES) throw invalid();
  const options = { maxOutputLength: size, chunkSize: size + 1 };
  let decoded: Buffer;
  try {
    decoded = size <= SYNC_COMPRESSION_BYTES ? gunzipSync(bytes, options) : await expand(bytes, options);
  } catch (error) {
    throw memoryFailure(error) ?? invalid();
  }
  if (decoded.length !== size) throw invalid();
  return decoded;
}

function invalid() { return new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Stored text failed decompression.'); }

function tooLarge() {
  return new DocumentError('DOCUMENT_TOO_LARGE', 'Stored text exceeds its size budget.', { reason: 'payload-budget-exceeded' });
}
