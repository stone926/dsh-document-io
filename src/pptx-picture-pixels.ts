import { DocumentError, MEMORY_EXHAUSTED, aborted } from './errors.js';
import { applyOfficeImageCrop, planOfficeImageCrop, type OfficeImageCrop } from './office-image-crop.js';
import { orientedStaticImageDimensions, type StaticImageLimits, type StaticImageReady } from './office-static-image.js';
import type { MetafileFontReport } from './office-gdi-fonts.js';
import type { WindowsMetafileRenderer } from './office-metafile.js';
import { encodeStaticPng, staticImageInput } from './office-static-png.js';
import { isStaticPng } from './picture-resources.js';

const MAX_SHRINK_STEPS = 12;
const MIN_SHRUNK_EDGE = 64;
export type PptxCrop = OfficeImageCrop;
interface PngLimits extends StaticImageLimits { maxImageBytes: number }

export async function pptxPicturePng(bytes: Buffer, plan: StaticImageReady, crop: PptxCrop | undefined, fillRect: PptxCrop | undefined,
  limits: PngLimits, renderer: WindowsMetafileRenderer, signal?: AbortSignal): Promise<{ png: Buffer; width: number; height: number; fontReport?: MetafileFontReport } | { reason: string }> {
  const { width, height } = orientedStaticImageDimensions(plan);
  const geometry = planOfficeImageCrop(width, height, crop, limits, fillRect);
  if (!geometry) return { reason: 'embedded-image-crop-invalid' };
  const input = await staticImageInput(bytes, plan, limits.maxImagePixels, true, signal, renderer);
  const report = input.fontReport && (input.fontReport.fonts.length > 0 || input.fontReport.warnings.length > 0) ? input.fontReport : undefined;
  if (!crop && !fillRect && input.nativePng && isStaticPng(input.nativePng, limits)) return { png: input.nativePng, width, height, ...(report && { fontReport: report }) };
  let { width: w, height: h } = geometry;
  for (let attempt = 0; attempt < MAX_SHRINK_STEPS; attempt++) {
    aborted(signal);
    const source = applyOfficeImageCrop(input.open(), geometry, w, h);
    try { return { png: await encodeStaticPng(source, w, h, limits.maxImageBytes, signal), width: w, height: h, ...(report && { fontReport: report }) }; }
    catch (error) {
      if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_TOO_LARGE' || error.reason === MEMORY_EXHAUSTED) throw error;
      if (Math.min(w, h) <= MIN_SHRUNK_EDGE) break;
      w = Math.max(1, Math.floor(w * 0.8));
      h = Math.max(1, Math.floor(h * 0.8));
    }
  }
  return { reason: 'embedded-image-byte-budget' };
}
