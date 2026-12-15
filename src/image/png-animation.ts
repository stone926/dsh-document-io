import { pngChunk } from './png-image.js';

export function pngAnimation(bytes: Buffer): { frames: number; defaultIsFirstFrame: boolean } | undefined {
  let frames = 0, defaultIsFirstFrame = false;
  for (let at = 8; at < bytes.length;) {
    const chunk = pngChunk(bytes, at);
    if (!chunk || chunk.type === 'IDAT') break;
    const { type, length, start, next, verified } = chunk;
    if (type === 'acTL' && length === 8 && verified()) frames = bytes.readUInt32BE(start);
    if (frames && type === 'fcTL' && length === 26 && bytes.readUInt32BE(start) === 0 && verified()) {
      defaultIsFirstFrame = true;
    }
    at = next;
  }
  return frames ? { frames, defaultIsFirstFrame } : undefined;
}
