import { crc32 } from 'node:zlib';

export function pngAnimation(bytes: Buffer): { frames: number; defaultIsFirstFrame: boolean } | undefined {
  let frames = 0, defaultIsFirstFrame = false;
  const verified = (start: number, end: number) => crc32(bytes.subarray(start + 4, end - 4)) === bytes.readUInt32BE(end - 4);
  for (let at = 8; at + 12 <= bytes.length;) {
    const length = bytes.readUInt32BE(at), end = at + 12 + length, type = bytes.toString('latin1', at + 4, at + 8);
    if (end > bytes.length || type === 'IDAT') break;
    if (type === 'acTL' && length === 8 && verified(at, end)) frames = bytes.readUInt32BE(at + 8);
    if (frames && type === 'fcTL' && length === 26 && bytes.readUInt32BE(at + 8) === 0 && verified(at, end)) {
      defaultIsFirstFrame = true;
    }
    at = end;
  }
  return frames ? { frames, defaultIsFirstFrame } : undefined;
}
