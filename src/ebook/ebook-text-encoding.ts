import { DocumentError } from '../errors.js';

// Only traversed after the fatal decoder rejected the stream. A scalar may span MOBI records.
function invalidUtf8Offset(parts: readonly Uint8Array[]): number {
  let offset = 0, start = 0, remaining = 0, low = 0x80, high = 0xbf;
  for (const part of parts) for (const byte of part) {
    if (remaining) {
      if (byte < low || byte > high) return start;
      remaining--; low = 0x80; high = 0xbf;
    } else if (byte >= 0x80) {
      start = offset;
      if (byte < 0xc2 || byte > 0xf4) return start;
      remaining = byte < 0xe0 ? 1 : byte < 0xf0 ? 2 : 3;
      if (byte === 0xe0) low = 0xa0;
      if (byte === 0xed) high = 0x9f;
      if (byte === 0xf0) low = 0x90;
      if (byte === 0xf4) high = 0x8f;
    }
    offset++;
  }
  return remaining ? start : offset;
}

function invalidUtf16Offset(bytes: Uint8Array, littleEndian: boolean): number {
  const data = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let at = 0;
  while (at + 1 < bytes.length) {
    const unit = data.getUint16(at, littleEndian);
    if (unit >= 0xdc00 && unit <= 0xdfff) return at;
    if (unit >= 0xd800 && unit <= 0xdbff) {
      if (at + 3 >= bytes.length) return at;
      const next = data.getUint16(at + 2, littleEndian);
      if (next < 0xdc00 || next > 0xdfff) return at;
      at += 2;
    }
    at += 2;
  }
  return at;
}

export function ebookEncodingFailure(source: string, parts: readonly Uint8Array[], encoding = 'utf-8'): never {
  const offset = encoding === 'utf-8' ? invalidUtf8Offset(parts) : invalidUtf16Offset(parts[0]!, encoding === 'utf-16le');
  throw new DocumentError('DOCUMENT_CORRUPT', `Invalid ${encoding.toUpperCase()} in ${source} at byte ${offset}.`,
    { backend: 'node-ebook', source, encoding, byteOffset: offset });
}
