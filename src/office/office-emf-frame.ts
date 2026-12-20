import { OFFICE_CROP_UNITS, type OfficeImageCrop } from './office-image-crop.js';
import type { EmfRecord } from './office-emf-records.js';
import type { OfficeBox } from './office-reading-order.js';

const graphicPaint = new Set([62, 63, 64, 81, 84, 85, 86, 87, 88, 89, 90, 91]);
const graphicState = new Set([14, 18, 19, 21, 22, 24, 25, 27, 28, 30, 33, 34, 35, 36, 37, 38, 39, 40, 48, 58, 59, 60, 61, 70, 75, 82, 95, 98]);

// Document copies sometimes put the complete picture to the right of
// the prose, after the last clipped paragraph. Keep the picture for
// those marks. Record bounds are in device units, including when GDI
// has switched to local coordinates or explicit glyph indices.
export function separateIllustration(records: EmfRecord[]) {
  let last = -1;
  for (const [i, r] of records.entries()) if (r.type === 84 && r.raw.length >= 76 && r.raw.readUInt32LE(52) === 4) last = i;
  if (last < 0 || !records.slice(last + 1).some(r => r.type === 81 || r.type === 85 || r.type === 86)) return;
  const bounds: OfficeBox[] = [];
  let depth = 0;
  for (let i = last + 1; i < records.length; i++) {
    const { type, raw } = records[i]!;
    if (type === 33) depth++;
    if (type === 34 && (raw.length < 12 || raw.readInt32LE(8) !== -1 || --depth < 0)) return;
    if (type === 70 && raw.readUInt32LE(12) === 0x43494447) return;
    if (graphicState.has(type)) continue;
    if (type === 76 && raw.length === 100 && raw.readUInt32LE(40) === 0xaa0029) continue;
    if (!graphicPaint.has(type) || raw.length < 24 || bounds.length >= 512) return;
    const [x, y, r, b] = [raw.readInt32LE(8), raw.readInt32LE(12), raw.readInt32LE(16), raw.readInt32LE(20)];
    if (x === 0 && y === 0 && r === -1 && b === -1) continue;
    if (r <= x || b <= y) return;
    bounds.push([x, y, r, b]);
  }
  if (depth || !bounds.length) return;
  return { bounds, until: last + 1 };
}

export function textFrame(width: number, height: number, crop?: OfficeImageCrop, illustration?: ReturnType<typeof separateIllustration>) {
  if (width <= 0 || height <= 0 || width > 1e6 || height > 1e6
    || crop && (crop[0] || crop[2] || crop[1] < 0 || crop[3] < 0)) return;
  const top = height * (crop?.[1] ?? 0) / OFFICE_CROP_UNITS, bottom = height * (1 - (crop?.[3] ?? 0) / OFFICE_CROP_UNITS);
  const marks = illustration?.bounds.filter(([, y, , b]) => y < bottom && b > top);
  if (marks?.some(([x]) => x < width * .4)) return;
  // A crop selects complete text bands only. Allow for EMF group borders
  // and the integer rounding of the destination rectangle (two units).
  function clip([x, y, right, base]: OfficeBox) {
    if (right <= x || base <= y || x < -4 || right > width + 4) return 'partial';
    if (base < top || y >= bottom) return 'outside';
    if (y < top - 2 || base > bottom + 2) return 'partial';
    if (marks?.some(([l, t, , b]) => right > l && base > t && y < b)) return 'partial';
    return 'inside';
  }
  const rightMargin = (y: number, em: number) => marks?.reduce((edge, [x, t, , b]) =>
    y + em * .5 >= t && y - em * 1.5 <= b ? Math.min(edge, x) : edge, width) ?? width;
  return { clip, rightMargin, illustrated: !!marks?.length };
}
