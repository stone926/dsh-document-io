import { DocumentError, MEMORY_EXHAUSTED, aborted } from './errors.js';
import { isStaticPng } from './picture-resources.js';
import type { StaticImageLimits, StaticImageReady } from './office-static-image.js';
import type { WindowsMetafileRenderer } from './office-metafile.js';
import { encodeStaticPng, staticImageInput } from './office-static-png.js';

const MAX_SHRINK_STEPS = 12;
const MIN_SHRUNK_EDGE = 64;
const CROP_UNITS = 100_000;
export type PptxCrop = readonly [number, number, number, number];
interface PngLimits extends StaticImageLimits { maxImageBytes: number }

function roundHalfEven(value: number) {
  const floor = Math.floor(value), fraction = value - floor;
  return fraction === 0.5 ? floor + (Math.abs(floor) % 2) : Math.round(value);
}

export async function pptxPicturePng(bytes: Buffer, plan: StaticImageReady, crop: PptxCrop | undefined, limits: PngLimits,
  renderer: WindowsMetafileRenderer, signal?: AbortSignal): Promise<{ png: Buffer; width: number; height: number } | { reason: string }> {
  const swapsAxes = plan.orientation !== undefined && plan.orientation >= 5;
  const [width, height] = swapsAxes ? [plan.height, plan.width] : [plan.width, plan.height];
  const input = await staticImageInput(bytes, plan, limits.maxImagePixels, true, signal, renderer);
  if (!crop && input.nativePng && isStaticPng(input.nativePng, limits)) return { png: input.nativePng, width, height };
  if (!crop && (!plan.orientation || plan.orientation === 1) && (plan.pages ?? 1) === 1 && isStaticPng(bytes, limits)) {
    await input.open().stats();
    return { png: bytes, width, height };
  }
  const [l, t, r, b] = crop ?? [0, 0, 0, 0];
  const left = roundHalfEven(width * l / CROP_UNITS), top = roundHalfEven(height * t / CROP_UNITS);
  const right = roundHalfEven(width * (CROP_UNITS - r) / CROP_UNITS), bottom = roundHalfEven(height * (CROP_UNITS - b) / CROP_UNITS);
  const cropWidth = right - left, cropHeight = bottom - top;
  const x1 = Math.max(0, left), y1 = Math.max(0, top), x2 = Math.min(width, right), y2 = Math.min(height, bottom);
  if (x2 <= x1 || y2 <= y1) return { reason: 'embedded-image-crop-invalid' };
  const scale = Math.min(1, limits.maxImageDimension / Math.max(cropWidth, cropHeight), Math.sqrt(limits.maxImagePixels / (cropWidth * cropHeight)));
  let w = Math.max(1, Math.floor(cropWidth * scale)), h = Math.max(1, Math.floor(cropHeight * scale));
  if (w * h > limits.maxImagePixels) {
    if (w >= h) w = Math.max(1, Math.floor(limits.maxImagePixels / h));
    else h = Math.max(1, Math.floor(limits.maxImagePixels / w));
  }
  for (let attempt = 0; attempt < MAX_SHRINK_STEPS; attempt++) {
    aborted(signal);
    const source = input.open();
    if (x1 || y1 || x2 !== width || y2 !== height) source.extract({ left: x1, top: y1, width: x2 - x1, height: y2 - y1 });
    const padLeft = Math.min(w - 1, roundHalfEven((x1 - left) * w / cropWidth));
    const padTop = Math.min(h - 1, roundHalfEven((y1 - top) * h / cropHeight));
    const padRight = Math.min(w - 1 - padLeft, roundHalfEven((right - x2) * w / cropWidth));
    const padBottom = Math.min(h - 1 - padTop, roundHalfEven((bottom - y2) * h / cropHeight));
    const innerWidth = w - padLeft - padRight, innerHeight = h - padTop - padBottom;
    if (innerWidth !== x2 - x1 || innerHeight !== y2 - y1) source.resize(innerWidth, innerHeight, { fit: 'fill' });
    if (padLeft || padTop || padRight || padBottom) source.ensureAlpha().extend({ left: padLeft, top: padTop, right: padRight,
      bottom: padBottom, background: { r: 0, g: 0, b: 0, alpha: 0 } });
    try { return { png: await encodeStaticPng(source, w, h, limits.maxImageBytes, signal), width: w, height: h }; }
    catch (error) {
      if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_TOO_LARGE' || error.reason === MEMORY_EXHAUSTED) throw error;
      if (Math.min(w, h) <= MIN_SHRUNK_EDGE) break;
      w = Math.max(1, Math.floor(w * 0.8));
      h = Math.max(1, Math.floor(h * 0.8));
    }
  }
  return { reason: 'embedded-image-byte-budget' };
}
