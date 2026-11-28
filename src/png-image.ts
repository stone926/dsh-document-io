import { crc32 } from 'node:zlib';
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
  let defaultIsFirstFrame = false;
  for (let at = header.next; at < bytes.length;) {
    const chunk = pngChunk(bytes, at);
    if (!chunk || !chunk.verified()) return;
    const { type, length, start, end, next } = chunk;
    if (sawDefault && type !== 'IDAT') endedDefault = true;
    if (type === 'IEND') {
      if (length || !defaultBytes || next !== bytes.length ||
          (declaredFrames && (!frameHasData || frameCount !== declaredFrames))) return;
      return { width, height, frames: declaredFrames || 1, orientation, ...(declaredFrames && { defaultIsFirstFrame }) };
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
