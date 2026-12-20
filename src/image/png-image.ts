import { crc32, inflateSync, type Inflate } from 'node:zlib';
import { memoryFailure } from '../errors.js';
import { exifOrientation } from './image-exif.js';
import type { ImageContainer } from './image-container-types.js';

const PNG_DEPTHS = new Map<number, number[]>([[0, [1, 2, 4, 8, 16]], [2, [8, 16]], [3, [1, 2, 4, 8]], [4, [8, 16]], [6, [8, 16]]]);

export function pngChunk(bytes: Buffer, at: number) {
  if (at + 12 > bytes.length) return;
  const length = bytes.readUInt32BE(at), start = at + 8, end = start + length, next = end + 4;
  if (length > 0x7fff_ffff || next > bytes.length) return;
  const type = bytes.toString('latin1', at + 4, start);
  const verified = () => crc32(bytes.subarray(at + 4, end)) === bytes.readUInt32BE(end);
  return { type, length, start, end, next, verified };
}

export function inspectPngContainer(bytes: Buffer): (ImageContainer & { defaultIsFirstFrame?: boolean }) | undefined {
  const header = pngChunk(bytes, 8);
  if (header?.type !== 'IHDR' || header.length !== 13 || !header.verified()) return;
  const width = bytes.readUInt32BE(16), height = bytes.readUInt32BE(20), color = bytes[25]!;
  if (!width || !height || Math.max(width, height) > 0x7fff_ffff || !PNG_DEPTHS.get(color)?.includes(bytes[24]!) ||
      bytes[26] !== 0 || bytes[27] !== 0 || bytes[28]! > 1) return;

  let orientation: number | undefined, hasPalette = false, sawDefault = false, endedDefault = false;
  let defaultBytes = 0, declaredFrames = 0, frameCount = 0, sequence = 0, frameHasData = false;
  let defaultIsFirstFrame = false, alpha = color === 4 || color === 6;
  for (let at = header.next; at < bytes.length;) {
    const chunk = pngChunk(bytes, at);
    if (!chunk || !chunk.verified()) return;
    const { type, length, start, end, next } = chunk;
    if (!sawDefault && type === 'tRNS') alpha = true;
    if (sawDefault && type !== 'IDAT') endedDefault = true;
    if (type === 'IEND') {
      if (length || !defaultBytes || next !== bytes.length ||
          (declaredFrames && (!frameHasData || frameCount !== declaredFrames))) return;
      return { width, height, frames: declaredFrames || 1, orientation, ...(!declaredFrames && alpha && { staticAlpha: true as const }), ...(declaredFrames && { defaultIsFirstFrame }) };
    }
    if (type === 'IDAT') {
      if (endedDefault || color === 3 && !hasPalette) return;
      sawDefault = true;
      defaultBytes += length;
      if (defaultIsFirstFrame && length) frameHasData = true;
    } else if (type === 'acTL') {
      if (declaredFrames || sawDefault || length !== 8) return;
      declaredFrames = bytes.readUInt32BE(start);
      if (!declaredFrames) return;
    } else if (type === 'fcTL') {
      if (!declaredFrames || (frameCount && !frameHasData) || length !== 26 ||
          bytes.readUInt32BE(start) !== sequence++ || bytes[start + 24]! > 2 || bytes[start + 25]! > 1) return;
      const frameWidth = bytes.readUInt32BE(start + 4), frameHeight = bytes.readUInt32BE(start + 8);
      const left = bytes.readUInt32BE(start + 12), top = bytes.readUInt32BE(start + 16);
      if (!frameWidth || !frameHeight || left + frameWidth > width || top + frameHeight > height) return;
      if (!sawDefault) {
        if (frameWidth !== width || frameHeight !== height) return;
        defaultIsFirstFrame = true;
      }
      frameCount++;
      frameHasData = false;
    } else if (type === 'fdAT') {
      if (!sawDefault || !frameCount || defaultIsFirstFrame && frameCount === 1 || length < 4 ||
          bytes.readUInt32BE(start) !== sequence++) return;
      frameHasData ||= length > 4;
    } else if (type === 'eXIf') {
      orientation ??= exifOrientation(bytes.subarray(start, end));
    } else if (type === 'PLTE') {
      if (hasPalette || sawDefault || !length || length > 768 || length % 3) return;
      hasPalette = true;
    } else if (!(type.charCodeAt(0) & 0x20)) {
      return;
    }
    at = next;
  }
}

function paethPredictor(left: number, above: number, diagonal: number): number {
  const leftDistance = Math.abs(above - diagonal), aboveDistance = Math.abs(left - diagonal);
  const diagonalDistance = Math.abs(left + above - 2 * diagonal);
  return leftDistance <= aboveDistance && leftDistance <= diagonalDistance ? left
    : aboveDistance <= diagonalDistance ? above : diagonal;
}

export function pngPredictor(filter: number, left: number, above: number, diagonal: number): number {
  switch (filter) {
    case 1: return left;
    case 2: return above;
    case 3: return (left + above) >>> 1;
    case 4: return paethPredictor(left, above, diagonal);
    default: return 0;
  }
}

export function inflatePngRows(bytes: Buffer, length: number) {
  const compressed: Buffer[] = [];
  for (let offset = 8; offset < bytes.length;) {
    const chunk = pngChunk(bytes, offset)!;
    if (chunk.type === 'IDAT') compressed.push(bytes.subarray(chunk.start, chunk.end));
    offset = chunk.next;
  }
  let pixels: Buffer;
  try {
    const input = Buffer.concat(compressed);
    const result = inflateSync(input, { maxOutputLength: length, info: true }) as unknown as { buffer: Buffer; engine: Inflate };
    if (result.engine.bytesWritten !== input.length || result.buffer.length !== length) return;
    pixels = result.buffer;
  } catch (error) {
    const exhausted = memoryFailure(error);
    if (exhausted) throw exhausted;
    return;
  }
  return pixels;
}

export function pngAlphaRows(bytes: Buffer, maxPixels: number): { width: number; height: number; rows: Uint8Array } | undefined {
  if (bytes.length < 33 || bytes.readUInt32BE(0) !== 0x89504e47 || bytes.readUInt32BE(4) !== 0x0d0a1a0a
    || bytes[24] !== 8 || bytes[28] !== 0 || (bytes[25] !== 4 && bytes[25] !== 6)) return;
  const image = inspectPngContainer(bytes);
  if (!image || image.frames !== 1 || image.defaultIsFirstFrame !== undefined || (image.orientation ?? 1) !== 1) return;
  const { width, height } = image;
  if (width * height > maxPixels) return;
  const channels = bytes[25] === 4 ? 2 : 4;
  const stride = 1 + width * channels;
  const pixels = inflatePngRows(bytes, stride * height);
  if (!pixels) return;
  const rows = new Uint8Array(height), alpha = new Uint8Array(width);
  for (let y = 0; y < height; y++) {
    const filter = pixels[y * stride]!;
    if (filter > 4) return;
    let left = 0, upperLeft = 0;
    for (let x = 0; x < width; x++) {
      const up = alpha[x]!;
      const predictor = pngPredictor(filter, left, up, upperLeft);
      left = (pixels[y * stride + (x + 1) * channels]! + predictor) & 255;
      if (left) rows[y] = 1;
      alpha[x] = left;
      upperLeft = up;
    }
  }
  return { width, height, rows };
}
