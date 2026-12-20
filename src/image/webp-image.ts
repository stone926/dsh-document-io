import { exifOrientation } from './image-exif.js';
import type { ImageContainer, ImageDimensions } from './image-container-types.js';

function webpChunk(data: Buffer, at: number, limit: number) {
  if (at + 8 > limit) return;
  const length = data.readUInt32LE(at + 4), start = at + 8, end = start + length, next = end + (length & 1);
  if (next > limit) return;
  return { type: data.toString('latin1', at, at + 4), length, start, end, next };
}

function bitstreamSize(data: Buffer, type: string, start: number, length: number): ImageDimensions | undefined {
  if (type === 'VP8L' && length > 5 && data[start] === 0x2f) {
    const header = data.readUInt32LE(start + 1);
    if (header >>> 29 === 0) return { width: (header & 0x3fff) + 1, height: (header >>> 14 & 0x3fff) + 1 };
  } else if (type === 'VP8 ' && length > 10 && data.readUIntBE(start + 3, 3) === 0x9d012a) {
    const frameTag = data.readUIntLE(start, 3), partitionSize = frameTag >>> 5;
    const width = data.readUInt16LE(start + 6) & 0x3fff, height = data.readUInt16LE(start + 8) & 0x3fff;
    if (!(frameTag & 1) && partitionSize && partitionSize <= length - 10 && width && height) return { width, height };
  }
}

function canvasSize(data: Buffer, at: number): ImageDimensions {
  return { width: data.readUIntLE(at, 3) + 1, height: data.readUIntLE(at + 3, 3) + 1 };
}

function matchesSize(a: ImageDimensions, b: ImageDimensions): boolean {
  return a.width === b.width && a.height === b.height;
}

function validFrame(data: Buffer, start: number, end: number, canvas: ImageDimensions): boolean {
  if (start + 16 > end) return false;
  const left = data.readUIntLE(start, 3) * 2, top = data.readUIntLE(start + 3, 3) * 2;
  const size = canvasSize(data, start + 6);
  if (left + size.width > canvas.width || top + size.height > canvas.height) return false;
  let bitstream: ImageDimensions | undefined;
  for (let at = start + 16; at < end;) {
    const chunk = webpChunk(data, at, end);
    if (!chunk) return false;
    if (chunk.type === 'VP8 ' || chunk.type === 'VP8L') {
      if (bitstream) return false;
      bitstream = bitstreamSize(data, chunk.type, chunk.start, chunk.length);
      if (!bitstream) return false;
    }
    at = chunk.next;
  }
  return !!bitstream && matchesSize(bitstream, size);
}

export function inspectWebpContainer(data: Buffer): ImageContainer | undefined {
  if (data.length < 20 || data.readUInt32LE(4) + 8 !== data.length) return;
  let canvas: ImageDimensions | undefined, bitstream: ImageDimensions | undefined;
  let alpha = false, animated = false, hasAnimationHeader = false, frames = 0, orientation: number | undefined;
  for (let at = 12; at < data.length;) {
    const chunk = webpChunk(data, at, data.length);
    if (!chunk) return;
    if (chunk.type === 'VP8X') {
      if (at !== 12 || chunk.length !== 10) return;
      canvas = canvasSize(data, chunk.start + 4);
      if (canvas.width * canvas.height > 0xffff_ffff) return;
      animated = !!(data[chunk.start]! & 2);
      alpha = !!(data[chunk.start]! & 16);
    } else if (chunk.type === 'VP8 ' || chunk.type === 'VP8L') {
      if (bitstream || animated) return;
      bitstream = bitstreamSize(data, chunk.type, chunk.start, chunk.length);
      if (!bitstream || canvas && !matchesSize(bitstream, canvas)) return;
      if (chunk.type === 'VP8L' && (data[chunk.start + 4]! & 16)) alpha = true;
    } else if (chunk.type === 'ANIM') {
      if (!animated || hasAnimationHeader || chunk.length !== 6) return;
      hasAnimationHeader = true;
    } else if (chunk.type === 'ANMF') {
      if (!canvas || !hasAnimationHeader || !validFrame(data, chunk.start, chunk.end, canvas)) return;
      frames++;
    } else if (chunk.type === 'EXIF') {
      orientation ??= exifOrientation(data.subarray(chunk.start, chunk.end));
    }
    at = chunk.next;
  }
  const size = animated ? frames && canvas : bitstream;
  if (size) return { ...size, frames: frames || 1, orientation, ...(!animated && alpha && { staticAlpha: true as const }) };
}
