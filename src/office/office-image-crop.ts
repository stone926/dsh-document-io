import type { Sharp } from 'sharp';
import type { StaticImageLimits } from './office-static-image.js';
import type { XmlNode } from '../word/word-xml.js';

export function plainImageBlip(image: XmlNode | undefined) {
  return !!image && image.children.every(n => n.local === 'extLst' && n.children.every(ext => ext.local === 'ext'
    && ext.children.every(c => c.local === 'useLocalDpi' && c.ns === 'http://schemas.microsoft.com/office/drawing/2010/main')));
}

export const OFFICE_CROP_UNITS = 100_000;
export type OfficeImageCrop = readonly [number, number, number, number];

interface ImageCropGeometry {
  left: number; top: number; cropWidth: number; cropHeight: number;
  sourceWidth: number; sourceHeight: number;
  x1: number; y1: number; x2: number; y2: number;
  width: number; height: number;
}

export function officeImageCrop(sides: readonly number[]): OfficeImageCrop | undefined | null {
  if (sides.length !== 4 || sides.some(value => !Number.isFinite(value) || value < -0x80000000 || value > 0x7fffffff)) return null;
  const [l, t, r, b] = sides as OfficeImageCrop;
  if (l + r >= OFFICE_CROP_UNITS || t + b >= OFFICE_CROP_UNITS) return null;
  return sides.some(Boolean) ? [l, t, r, b] : undefined;
}

export function parseDrawingImageCrop(values: readonly (string | undefined)[], tiled: boolean): OfficeImageCrop | undefined | null {
  const sides = values.map(value => {
    const written = value?.trim() ?? '0';
    const units = /^[+-]?(?:\d*\.)?\d+%$/.test(written) ? Number(written.slice(0, -1)) * 1000
      : /^[+-]?\d+$/.test(written) ? Number(written) : NaN;
    return Math.max(tiled ? 0 : -Infinity, units);
  });
  return officeImageCrop(sides);
}

function roundHalfEven(value: number) {
  const floor = Math.floor(value), fraction = value - floor;
  return fraction === 0.5 ? floor + (Math.abs(floor) % 2) : Math.round(value);
}

function imageAxis(size: number, cropStart: number, cropEnd: number, fillStart: number, fillEnd: number) {
  const sourceStart = roundHalfEven(size * cropStart / OFFICE_CROP_UNITS);
  const sourceEnd = roundHalfEven(size * (OFFICE_CROP_UNITS - cropEnd) / OFFICE_CROP_UNITS);
  const span = sourceEnd - sourceStart, fillSpan = OFFICE_CROP_UNITS - fillStart - fillEnd;
  if (span <= 0 || fillSpan <= 0) return;
  const start = sourceStart + roundHalfEven(-span * fillStart / fillSpan);
  const end = sourceStart + roundHalfEven(span * (OFFICE_CROP_UNITS - fillStart) / fillSpan);
  const extent = end - start;
  if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || !Number.isSafeInteger(extent)) return;
  const visibleStart = Math.max(0, sourceStart, start), visibleEnd = Math.min(size, sourceEnd, end);
  if (visibleEnd > visibleStart) return { start, extent, visibleStart, visibleEnd };
}

export function planOfficeImageCrop(sourceWidth: number, sourceHeight: number, crop: OfficeImageCrop | undefined,
  limits: StaticImageLimits, fillRect?: OfficeImageCrop): ImageCropGeometry | undefined {
  const [l, t, r, b] = crop ?? [0, 0, 0, 0];
  const [fillLeft, fillTop, fillRight, fillBottom] = fillRect ?? [0, 0, 0, 0];
  const x = imageAxis(sourceWidth, l, r, fillLeft, fillRight), y = imageAxis(sourceHeight, t, b, fillTop, fillBottom);
  if (!x || !y) return undefined;
  const { start: left, extent: cropWidth, visibleStart: x1, visibleEnd: x2 } = x;
  const { start: top, extent: cropHeight, visibleStart: y1, visibleEnd: y2 } = y;
  const maxDimension = limits.maxImageDimension ?? 65535;
  const scale = Math.min(1, maxDimension / Math.max(cropWidth, cropHeight), Math.sqrt(limits.maxImagePixels / (cropWidth * cropHeight)));
  let width = Math.max(1, Math.floor(cropWidth * scale)), height = Math.max(1, Math.floor(cropHeight * scale));
  if (width * height > limits.maxImagePixels) {
    if (width >= height) width = Math.max(1, Math.floor(limits.maxImagePixels / height));
    else height = Math.max(1, Math.floor(limits.maxImagePixels / width));
  }
  return { left, top, cropWidth, cropHeight, sourceWidth, sourceHeight, x1, y1, x2, y2, width, height };
}

export function applyOfficeImageCrop(input: Sharp, geometry: ImageCropGeometry, width = geometry.width, height = geometry.height): Sharp {
  const { left, top, cropWidth, cropHeight, sourceWidth, sourceHeight, x1, y1, x2, y2 } = geometry;
  if (x1 || y1 || x2 !== sourceWidth || y2 !== sourceHeight) input.extract({ left: x1, top: y1, width: x2 - x1, height: y2 - y1 });
  const padLeft = Math.min(width - 1, roundHalfEven((x1 - left) * width / cropWidth));
  const padTop = Math.min(height - 1, roundHalfEven((y1 - top) * height / cropHeight));
  const padRight = Math.min(width - 1 - padLeft, roundHalfEven((left + cropWidth - x2) * width / cropWidth));
  const padBottom = Math.min(height - 1 - padTop, roundHalfEven((top + cropHeight - y2) * height / cropHeight));
  const innerWidth = width - padLeft - padRight, innerHeight = height - padTop - padBottom;
  if (innerWidth !== x2 - x1 || innerHeight !== y2 - y1) input.resize(innerWidth, innerHeight, { fit: 'fill' });
  if (padLeft || padTop || padRight || padBottom) input.ensureAlpha().extend({ left: padLeft, top: padTop, right: padRight,
    bottom: padBottom, background: { r: 0, g: 0, b: 0, alpha: 0 } });
  return input;
}
