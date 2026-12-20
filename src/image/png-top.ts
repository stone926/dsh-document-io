import { crc32, deflateSync } from 'node:zlib';
import { inflatePngRows, inspectPngContainer, pngChunk, pngPredictor } from './png-image.js';

interface Limits { maxImagePixels: number; maxImageBytes: number; maxImageDimension?: number }

function imageData(filtered: Buffer) {
  const payload = deflateSync(filtered);
  const idat = Buffer.allocUnsafe(payload.length + 12);
  idat.writeUInt32BE(payload.length);
  idat.write('IDAT', 4);
  payload.copy(idat, 8);
  idat.writeUInt32BE(crc32(idat.subarray(4, -4)), idat.length - 4);
  return idat;
}

// Palette indices stay packed. Each row filter depends only on the same
// row and the previous row. A prefix therefore needs no full-frame RGBA
// allocation or resampling. Verify the original stream before slicing.
export function indexedPngTop(bytes: Buffer, height: number, limits: Limits) {
  if (bytes.length < 45 || bytes.length > limits.maxImageBytes || bytes.readUInt32BE(0) !== 0x89504e47
      || bytes.readUInt32BE(4) !== 0x0d0a1a0a || bytes[25] !== 3 || bytes[28] !== 0) return;
  const input = inspectPngContainer(bytes);
  if (!input || input.frames !== 1 || input.defaultIsFirstFrame !== undefined || (input.orientation ?? 1) !== 1) return;
  const { width, height: originalHeight } = input;
  if (!Number.isSafeInteger(height) || height < 1 || height >= originalHeight
      || Math.max(width, originalHeight) > (limits.maxImageDimension ?? 65535)
      || width * height > limits.maxImagePixels) return;
  const depth = bytes[24]!, stride = 1 + Math.ceil(width * depth / 8);
  if (stride * originalHeight > limits.maxImageBytes) return;
  let size = 0, alpha: Buffer | undefined, started = false;
  const header = Buffer.from(bytes.subarray(0, 33)), pre: Buffer[] = [header];
  for (let at = 33; at < bytes.length;) {
    const chunk = pngChunk(bytes, at)!;
    if (chunk.type === 'IDAT') started = true;
    else if (chunk.type === 'IEND') break;
    else {
      if (started || !['PLTE', 'tRNS', 'pHYs', 'sRGB', 'gAMA', 'cHRM'].includes(chunk.type)) return;
      if (chunk.type === 'PLTE') {
        if (size || chunk.length % 3 || chunk.length > (1 << depth) * 3) return;
        size = chunk.length / 3;
      }
      if (chunk.type === 'tRNS') {
        if (alpha || !chunk.length || chunk.length > size) return;
        alpha = bytes.subarray(chunk.start, chunk.end);
      }
      pre.push(bytes.subarray(at, chunk.next));
    }
    at = chunk.next;
  }
  if (!size) return;
  const packed = inflatePngRows(bytes, stride * originalHeight);
  if (!packed) return;
  const row = new Uint8Array(stride - 1), ink = new Uint8Array(height), mask = (1 << depth) - 1;
  for (let y = 0; y < originalHeight; y++) {
    const at = y * stride, filter = packed[at]!;
    if (filter > 4) return;
    if (y >= height) continue;
    let left = 0, diagonal = 0;
    for (let i = 0; i < row.length; i++) {
      const up = row[i]!;
      left = (packed[at + 1 + i]! + pngPredictor(filter, left, up, diagonal)) & 255;
      row[i] = left;
      diagonal = up;
      for (let start = 0; start < 8 && i * 8 + start < width * depth; start += depth) {
        const index = (left >>> (8 - start - depth)) & mask;
        if (index >= size) return;
        if ((alpha?.[index] ?? 255) > 0) ink[y] = 1;
      }
    }
  }
  header.writeUInt32BE(height, 20);
  header.writeUInt32BE(crc32(header.subarray(12, 29)), 29);
  const idat = imageData(packed.subarray(0, stride * height));
  if (pre.reduce((total, part) => total + part.length, idat.length + 12) > limits.maxImageBytes) return;
  const png = Buffer.concat([...pre, idat, bytes.subarray(-12)]);
  return { png, ink, width, height, originalHeight };
}
