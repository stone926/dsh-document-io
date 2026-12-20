import type { Ptr } from '@embedpdf/engine-runtime';
import type { PdfiumBox, PdfiumCharacter } from './pdfium-engine.js';
import type { PdfiumRuntime } from './pdfium-engine-runtime.js';

const maxPixels = 1_500_000;

// A white glyph can be a visible label on a colored background. Only
// mark ink whose complete padded box is blank in the composited page.
// A nearby non-white pixel, a clipped box or an inconclusive render
// leaves it available to normal reading.
export function blankInk(pixels: Uint8Array, width: number, height: number, box: PdfiumBox, sx: number, sy: number) {
  const l = Math.floor(box[0] * sx) - 2, r = Math.ceil(box[2] * sx) + 2;
  const t = Math.floor(box[1] * sy) - 2, b = Math.ceil(box[3] * sy) + 2;
  if (!box.every(Number.isFinite) || l < 0 || t < 0 || r > width || b > height || r <= l + 4 || b <= t + 4
    || (r - l) * (b - t) > 20_000 || pixels.length !== width * height * 4) return false;
  for (let y = t; y < b; y++) for (let x = l; x < r; x++) {
    const i = (y * width + x) * 4;
    if (pixels[i] !== 255 || pixels[i + 1] !== 255 || pixels[i + 2] !== 255) return false;
  }
  return true;
}

export function checkWhiteText(runtime: PdfiumRuntime, page: Ptr, w: number, h: number, chars: PdfiumCharacter[]) {
  const white = chars.filter(c => c.whiteText && c.bbox && c.text.trim());
  if (!white.length || white.length > 4096 || !chars.some(c => c.bbox && c.textRenderMode === 0 && !c.whiteText && c.text.trim())) return;
  const scale = Math.min(1.5, Math.sqrt(maxPixels / (w * h)));
  if (!(scale >= .75)) return;
  const width = Math.floor(w * scale), height = Math.floor(h * scale);
  if (!width || !height || width > 4096 || height > 4096) return;
  const { api } = runtime;
  const bitmap = api.FPDFBitmap_Create(width, height, 0);
  if (!bitmap) return;
  try {
    if (!api.FPDFBitmap_FillRect(bitmap, 0, 0, width, height, 0xffffffff)) return;
    api.FPDF_RenderPageBitmap(bitmap, page, 0, 0, width, height, 0, 0);
    const buffer = api.FPDFBitmap_GetBuffer(bitmap);
    if (!buffer || api.FPDFBitmap_GetStride(bitmap) !== width * 4) return;
    const pixels = runtime.mem.readBytes(buffer, width * height * 4);
    if (!pixels.some((v, i) => i % 4 !== 3 && v < 240)) return;
    const sx = width / w, sy = height / h;
    let remaining = 4 * maxPixels;
    for (const c of white) {
      const box = c.bbox!;
      remaining -= (Math.ceil((box[2] - box[0]) * sx) + 5) * (Math.ceil((box[3] - box[1]) * sy) + 5);
      if (remaining < 0) break;
      if (blankInk(pixels, width, height, box, sx, sy)) c.blankPaint = true;
    }
  } finally { api.FPDFBitmap_Destroy(bitmap); }
}
