import { crc32, inflateSync } from 'node:zlib';
import { DocumentError, memoryFailure } from '../errors.js';
import type { DocByteRange } from './doc-fields-types.js';

export class DocPictureError extends Error {
  readonly stream = 'Data';
  constructor(message: string, readonly offset = 0, readonly reason: 'malformed' | 'unsupported' = 'malformed') { super(message); }
}

export function docByteRange(offset: number, endExclusive: number): DocByteRange {
  return { offset, endExclusive, byteLength: endExclusive - offset };
}

export function docPictureBudget(condition: boolean, name: string): void {
  if (condition) throw new DocumentError('DOCUMENT_TOO_LARGE', `Word picture exceeds ${name} budget.`);
}

export interface DocPngLimits {
  maxWordPicturePngChunks: number;
  maxWordPicturePixels: number;
  maxWordPictureBitmapBytes: number;
}

const SIGNATURE = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
const TYPES = new Set(['IHDR', 'sRGB', 'pHYs', 'IDAT', 'IEND']);

function verifyScanlines(idats: readonly Buffer[], stride: number, expected: number, offset: number) {
  const data = Buffer.concat(idats);
  let decoded;
  try {
    decoded = inflateSync(data, { info: true, maxOutputLength: expected + 1 }) as unknown as {
      buffer: Buffer;
      engine: { bytesWritten: number };
    };
  } catch (error) {
    const memory = memoryFailure(error);
    if (memory) throw memory;
    const code = (error as NodeJS.ErrnoException).code;
    if (code === 'ERR_BUFFER_TOO_LARGE') throw new DocPictureError('PNG inflated bytes exceed declared scanlines.', offset);
    if (code === 'Z_BUF_ERROR') throw new DocPictureError('PNG zlib data is truncated or disagrees with its dimensions.', offset);
    if (code === 'Z_DATA_ERROR' || code === 'Z_NEED_DICT') throw new DocPictureError('PNG IDAT compression is invalid.', offset);
    throw error;
  }
  if (decoded.engine.bytesWritten !== data.length) throw new DocPictureError('PNG zlib stream contains trailing bytes.', offset);
  const { buffer } = decoded;
  if (buffer.length > expected) throw new DocPictureError('PNG inflated bytes exceed declared scanlines.', offset);
  if (buffer.length !== expected) throw new DocPictureError('PNG zlib data is truncated or disagrees with its dimensions.', offset);
  for (let index = 0; index < buffer.length; index += stride) {
    if (buffer[index]! > 4) throw new DocPictureError('PNG scanline filter is invalid.', offset);
  }
}

export function verifyDocPicfPng(data: Buffer, start: number, end: number, limits: DocPngLimits) {
  if (!data.subarray(start, Math.min(start + 8, end)).equals(SIGNATURE)) {
    throw new DocPictureError('Embedded BLIP payload is not a PNG at its declared start.', start);
  }
  const chunks: (DocByteRange & { chunkType: string; dataBytes: number })[] = [], idats: Buffer[] = [];
  const seen = new Set<string>();
  let cursor = start + 8, width = 0, height = 0, expected = 0;
  while (cursor < end) {
    docPictureBudget(chunks.length >= limits.maxWordPicturePngChunks, 'PNG chunk count');
    if (cursor + 12 > end) throw new DocPictureError('PNG chunk header or CRC is truncated.', cursor);
    const length = data.readUInt32BE(cursor), kind = data.toString('latin1', cursor + 4, cursor + 8);
    const chunkEnd = cursor + 12 + length, body = cursor + 8;
    if (length > 0x7fffffff || chunkEnd > end) throw new DocPictureError('PNG chunk exceeds its BLIP boundary.', cursor);
    if (crc32(data.subarray(cursor + 4, chunkEnd - 4)) !== data.readUInt32BE(chunkEnd - 4)) {
      throw new DocPictureError('PNG chunk CRC is invalid.', cursor);
    }
    if (!TYPES.has(kind)) throw new DocPictureError('PNG chunk is outside the verified static RGB8 profile.', cursor, 'unsupported');
    if (!chunks.length && kind !== 'IHDR') throw new DocPictureError('PNG must begin with IHDR.', cursor);
    if (kind !== 'IDAT' && seen.has(kind)) throw new DocPictureError('PNG contains a duplicate singleton chunk.', cursor);
    if (kind === 'IHDR') {
      if (chunks.length || length !== 13) throw new DocPictureError('PNG IHDR order or size is invalid.', cursor);
      width = data.readUInt32BE(body); height = data.readUInt32BE(body + 4);
      if (!width || !height || width > 0x7fffffff || height > 0x7fffffff) throw new DocPictureError('PNG dimensions are invalid.', cursor);
      if (data[body + 8] !== 8 || data[body + 9] !== 2 || data[body + 10] || data[body + 11] || data[body + 12]) {
        throw new DocPictureError('PNG requires non-interlaced RGB8 with standard compression and filtering.', cursor, 'unsupported');
      }
      docPictureBudget(width * height > limits.maxWordPicturePixels, 'PNG pixel count');
      expected = (width * 3 + 1) * height;
      docPictureBudget(expected > limits.maxWordPictureBitmapBytes, 'PNG bitmap bytes');
    } else if (kind === 'IDAT') {
      idats.push(data.subarray(body, body + length));
    } else if (kind === 'IEND') {
      if (length || !idats.length || chunkEnd !== end) throw new DocPictureError('PNG IEND is invalid or does not close the BLIP payload.', cursor);
    } else {
      if (idats.length) throw new DocPictureError('PNG metadata must precede IDAT in this profile.', cursor);
      if (kind === 'sRGB' && (length !== 1 || data[body]! > 3)) throw new DocPictureError('PNG sRGB chunk is invalid.', cursor);
      if (kind === 'pHYs' && (length !== 9 || data[body + 8]! > 1)) throw new DocPictureError('PNG pHYs chunk is invalid.', cursor);
    }
    chunks.push({ ...docByteRange(cursor, chunkEnd), chunkType: kind, dataBytes: length });
    seen.add(kind);
    cursor = chunkEnd;
  }
  if (!seen.has('IEND')) throw new DocPictureError('PNG is missing IEND.', end);
  verifyScanlines(idats, width * 3 + 1, expected, start);
  return { width, height, bitDepth: 8, colourType: 2, interlace: 0,
    inflatedScanlineBytes: expected, crcVerified: true, zlibVerified: true, chunks };
}
