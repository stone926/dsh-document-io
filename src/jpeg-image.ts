import { exifOrientation } from './image-exif.js';
import type { ImageContainer } from './image-container-types.js';

const FRAME_MARKERS = new Set([0xc0, 0xc1, 0xc2, 0xc3, 0xc5, 0xc6, 0xc7, 0xc9, 0xca, 0xcb, 0xcd, 0xce, 0xcf]);

export function inspectJpegContainer(data: Buffer): ImageContainer | undefined {
  let width = 0, height = 0, orientation: number | undefined;
  let inScan = false, hasScanData = false;
  for (let at = 2; at < data.length;) {
    if (inScan) {
      const next = data.indexOf(0xff, at);
      if (next < 0) return;
      hasScanData ||= next > at;
      at = next;
    }
    if (data[at++] !== 0xff) return;
    while (data[at] === 0xff) at++;
    const marker = data[at++]!;
    if (inScan && (marker === 0 || marker >= 0xd0 && marker <= 0xd7)) {
      hasScanData ||= marker === 0;
      continue;
    }
    inScan = false;
    if (marker === 0xd9) {
      if (width && height && hasScanData) return { width, height, frames: 1, orientation };
      return;
    }
    if (marker === 0x01) continue;
    if (marker < 0xc0 || (marker >= 0xd0 && marker <= 0xd8) || at + 2 > data.length) return;
    const length = data.readUInt16BE(at), start = at + 2, end = at + length;
    if (length < 2 || end > data.length) return;
    if (FRAME_MARKERS.has(marker)) {
      if (width || length < 11 || length !== 8 + 3 * data[start + 5]!) return;
      height = data.readUInt16BE(start + 1);
      width = data.readUInt16BE(start + 3);
      if (!width) return;
    } else if (marker === 0xe1 && data.toString('latin1', start, Math.min(start + 6, end)) === 'Exif\0\0') {
      orientation ??= exifOrientation(data.subarray(start, end));
    } else if (marker === 0xdc) {
      if (length !== 4 || !width || height || !hasScanData) return;
      height = data.readUInt16BE(start);
    } else if (marker === 0xda) {
      if (!width || length < 8 || length !== 6 + 2 * data[start]!) return;
      inScan = true;
    }
    at = end;
  }
}
