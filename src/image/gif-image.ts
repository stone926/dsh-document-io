import type { ImageContainer } from './image-container-types.js';

function colorTableBytes(flags: number): number {
  return flags & 0x80 ? 3 * 2 ** ((flags & 7) + 1) : 0;
}

function skipSubBlocks(data: Buffer, start: number): number {
  for (let at = start; at < data.length;) {
    const length = data[at++]!;
    if (!length) return at;
    at += length;
  }
  return -1;
}

export function inspectGifContainer(data: Buffer): ImageContainer | undefined {
  if (data.length < 13) return;
  const width = data.readUInt16LE(6), height = data.readUInt16LE(8);
  if (!width || !height) return;
  let frames = 0, alpha = false;
  for (let at = 13 + colorTableBytes(data[10]!); at < data.length;) {
    const marker = data[at++]!;
    if (marker === 0x3b) {
      const padding = data.length - at;
      if (frames && (!padding || (padding < 4 && data.length % 4 === 0 && data.subarray(at).every(byte => byte === 0)))) {
        return { width, height, frames, ...(frames === 1 && alpha && { staticAlpha: true as const }) };
      }
      return;
    }
    if (marker === 0x21) {
      if (data[at] === 0xf9 && data[at + 1] === 4 && (data[at + 2]! & 1)) alpha = true;
      at = skipSubBlocks(data, at + 1);
      if (at < 0) return;
      continue;
    }
    if (marker !== 0x2c || at + 9 > data.length) return;
    const left = data.readUInt16LE(at), top = data.readUInt16LE(at + 2);
    const frameWidth = data.readUInt16LE(at + 4), frameHeight = data.readUInt16LE(at + 6);
    if (!frameWidth || !frameHeight || left + frameWidth > width || top + frameHeight > height) return;
    at += 9 + colorTableBytes(data[at + 8]!);
    const codeSize = data[at++]!;
    if (codeSize < 2 || codeSize > 8 || !data[at]) return;
    at = skipSubBlocks(data, at);
    if (at < 0) return;
    frames++;
  }
}
