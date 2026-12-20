import type { OfficeBox } from './office-reading-order.js';
import { validatePlaceableWmf } from './office-metafile.js';

// A harpoon has a single sloping stroke at one end. Two opposed,
// congruent harpoons can be transcribed as a sign without assigning
// logical or chemical meaning to it.
export function pairedArrows(lines: OfficeBox[]) {
  if (lines.length !== 4) return;
  const axes = lines.filter(([, y, , v]) => y === v).sort((a, b) => a[1] - b[1]);
  const ticks = lines.filter(([, y, , v]) => y !== v);
  const [top, bottom] = axes;
  if (!top || !bottom || ticks.length !== 2) return;
  const left = Math.min(top[0], top[2]), right = Math.max(top[0], top[2]);
  const width = right - left, gap = bottom[1] - top[1];
  if (!(gap > 0 && gap < width / 2) || left !== Math.min(bottom[0], bottom[2])
    || right !== Math.max(bottom[0], bottom[2])) return;
  const ends = [];
  for (const [i, [, y]] of axes.entries()) {
    const at = ticks.filter(t => t[1] === y || t[3] === y);
    if (at.length !== 1) return;
    const [x1, y1, x2, y2] = at[0]!;
    const tip = y1 === y ? x1 : x2, inner = y1 === y ? x2 : x1;
    const rise = (y1 === y ? y2 - y1 : y1 - y2) * (i ? 1 : -1);
    const length = Math.abs(tip - inner);
    if (tip !== left && tip !== right || inner <= left || inner >= right
      || length < width * .05 || length > width / 3 || rise < length / 4 || rise > length * 1.5) return;
    ends.push({ tip, rise, length });
  }
  const upper = ends[0]!, lower = ends[1]!;
  if (upper.tip === lower.tip || Math.abs(upper.rise - lower.rise) > 1 || Math.abs(upper.length - lower.length) > 1) return;
  return upper.tip === right ? '⇌' : '⇋';
}

const bad = Symbol();
const reject = (): never => { throw bad; };
const settings = new Set([0, 0x102, 0x12d, 0x1f0, 0x2fb, 0x2fc]);

// The preview of a Word drawing is independent of the embedded file.
// Admit only a complete placeable WMF with a matching logical window.
export function wmfPairedArrows(data: Buffer) {
  if (data.length < 44 || data.length > 65536 || data.readUInt32LE(6)) return;
  const width = data.readInt16LE(10), height = data.readInt16LE(12);
  if (width <= 0 || height <= 0) return;
  const lines: OfficeBox[] = [], offsets: number[] = [];
  let framed = false, pen = false;
  try {
    validatePlaceableWmf(data, reject, (pos, type, words) => {
      if (type === 0x20b) {
        if (words !== 5 || data.readUInt32LE(pos + 6)) reject();
      } else if (type === 0x20c) {
        if (words !== 5 || data.readInt16LE(pos + 6) !== height || data.readInt16LE(pos + 8) !== width) reject();
        framed = true;
      } else if (type === 0x2fa) {
        if (words < 8 || data.readUInt16LE(pos + 6) || data.readUInt32LE(pos + 12)) reject();
        pen = true;
      } else if (type === 0x325) {
        if (!framed || !pen || words !== 8 || data.readUInt16LE(pos + 6) !== 2 || lines.length >= 4) reject();
        const line: OfficeBox = [data.readInt16LE(pos + 8), data.readInt16LE(pos + 10),
          data.readInt16LE(pos + 12), data.readInt16LE(pos + 14)];
        if (line.some((v, i) => v < 0 || v > (i % 2 ? height : width))) reject();
        lines.push(line);
        offsets.push(pos);
      } else if (type === 0x626) {
        if (data.readUInt16LE(pos + 6) !== 15) reject();
      } else if (!settings.has(type)) reject();
    });
    const symbol = pairedArrows(lines);
    if (symbol) return { symbol, offsets, width, height };
  } catch (error) {
    if (error !== bad) throw error;
  }
}
