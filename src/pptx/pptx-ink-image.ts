import { aborted, memoryFailure } from '../errors.js';
import { requireSharp } from '../image/sharp-runtime.js';
import { encodeStaticPng } from '../office/office-static-png.js';
import { union } from './pptx-geometry.js';
import type { InkPlacement } from './pptx-layout-types.js';

interface Limits { maxImagePixels: number; maxImageBytes: number }
export interface InkInput { width: number; height: number; mimeType: string; bytes: Buffer }
type Surface = { data: Buffer; width: number; height: number };

// A saved mask-pen preview may have been rendered against zero-valued
// pixels. Use its coverage and the declared brush, then apply the AND
// operation to the destination. Ordinary pens use straight-alpha over.
function paint(canvas: Surface, src: Surface, left: number, top: number, maskPen?: string) {
  const mask = maskPen && Buffer.from(maskPen.slice(1), 'hex');
  const to = canvas.data, from = src.data;
  let visible = 0;
  for (let y = 0; y < src.height; y++) {
    let dest = ((y + top) * canvas.width + left) * 4;
    for (let x = 0, at = y * src.width * 4; x < src.width; x++, at += 4, dest += 4) {
      const alpha = from[at + 3]!;
      if (!alpha) continue;
      visible++;
      const covered = to[dest + 3]!, behind = covered * (1 - alpha / 255), total = alpha + behind;
      for (let c = 0; c < 3; c++) {
        const old = to[dest + c]!;
        const color = mask ? (mask[c]! & (covered ? old : 255)) : from[at + c]!;
        to[dest + c] = Math.round((alpha * color + behind * old) / total);
      }
      to[dest + 3] = Math.round(total);
    }
  }
  return visible > 0;
}

const EMU_PER_PIXEL = 9525;

export async function inkImage(parts: InkPlacement[], input: (index: number) => Promise<InkInput | undefined>,
  limits: Limits, signal?: AbortSignal) {
  const box = union(parts.map(p => p.box));
  if (!box || !box.every(Number.isFinite) || parts.length < 2) return;
  const [x, y, right, bottom] = box;
  const w = right - x, h = bottom - y;
  if (w <= 0 || h <= 0 || w > 16384 * EMU_PER_PIXEL || h > 16384 * EMU_PER_PIXEL) return;
  const pixels = Math.min(4_000_000, limits.maxImagePixels);
  const scale = Math.min(2 / EMU_PER_PIXEL, 3000 / Math.max(w, h), Math.sqrt(pixels / (w * h)));
  const width = Math.max(1, Math.round(w * scale)), height = Math.max(1, Math.round(h * scale));
  if (width * height > pixels || Math.max(width, height) < 16) return;
  const canvas: Surface = { width, height, data: Buffer.alloc(width * height * 4) };
  let work = 6 * pixels;
  try {
    const sharp = requireSharp({ stage: 'render' }, signal);
    for (const part of parts) {
      aborted(signal);
      const [l, t, r, b] = part.box;
      const left = Math.min(width - 1, Math.round((l - x) * width / w)), top = Math.min(height - 1, Math.round((t - y) * height / h));
      const dw = Math.max(1, Math.round((r - x) * width / w) - left), dh = Math.max(1, Math.round((b - y) * height / h) - top);
      if (l >= r || t >= b || left < 0 || top < 0 || left + dw > width || top + dh > height || dw * dh > work) return;
      const asset = await input(part.pictureIndex);
      if (!asset || !['image/png', 'image/jpeg'].includes(asset.mimeType)) return;
      if ((work -= asset.width * asset.height + dw * dh) < 0) return;
      const aspect = asset.width * (b - t) / (asset.height * (r - l));
      // A point or a hairline can have a sub-pixel centreline extent
      // while the saved bitmap includes several pixels of brush width.
      if (aspect < .25 && (asset.height > 12 || dh > 3) || aspect > 4 && (asset.width > 12 || dw > 3)) return;
      const { data, info } = await sharp(asset.bytes, { limitInputPixels: limits.maxImagePixels, failOn: 'warning' })
        .timeout({ seconds: 10 }).autoOrient().resize(dw, dh, { fit: 'fill' }).toColourspace('srgb').ensureAlpha().raw()
        .toBuffer({ resolveWithObject: true });
      if (info.channels !== 4 || info.width !== dw || info.height !== dh
        || !paint(canvas, { data, width: dw, height: dh }, left, top, part.maskPen)) return;
    }
    const surface = sharp(canvas.data, { raw: { width, height, channels: 4 } }).timeout({ seconds: 10 });
    const bytes = await encodeStaticPng(surface, width, height, limits.maxImageBytes, signal);
    return { bytes, output: { mimeType: 'image/png' as const, width, height },
      evidence: { imageKind: 'static-png', backend: 'ink-layer', box, units: 'EMU' } };
  } catch (error) {
    aborted(signal);
    const exhausted = memoryFailure(error);
    if (exhausted) throw exhausted;
    // A composite is optional. All source images have their own entries.
  }
}
