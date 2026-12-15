import { DocumentError } from '../errors.js';
import type { PdfiumPageGeometry } from './pdfium-engine-document.js';
import { pdfRasterStage } from './pdfium-engine-runtime.js';
import type { Crop } from '../resource-types.js';

export type PdfRasterCrop = Omit<Crop, 'coordOrigin'> & { coordOrigin: 'BOTTOMLEFT' | 'TOPLEFT' };
export type PdfRasterActualCrop = Crop & { unit: 'pdf-point' };

interface Size { width: number; height: number }
interface RasterRegion extends Size { x: number; y: number; crop: PdfRasterActualCrop | null }
interface GeometryLimits { dpi: number; pixels: number; dimension: number }

function invalidCrop(message: string): never {
  throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', message, pdfRasterStage);
}

function rasterRegion(page: PdfiumPageGeometry, request: PdfRasterCrop | undefined): RasterRegion {
  const { width, height, rotation, box } = page;
  if (request === undefined) return { x: 0, y: 0, width, height, crop: null };
  if (!request || typeof request !== 'object' || Object.keys(request).length !== 5) {
    invalidCrop('Crop requires l, t, r, b and coordOrigin in physical PDF points.');
  }
  const { l, r, t, b, coordOrigin } = request;
  if (!['BOTTOMLEFT', 'TOPLEFT'].includes(coordOrigin) || ![l, r, t, b].every(Number.isFinite)) {
    invalidCrop('Crop coordinates must be finite numbers with a supported origin.');
  }
  const uprightBox = [0, height, width, 0];
  if (rotation !== 0 || box.some((coordinate, index) => Math.abs(coordinate - uprightBox[index]!) > 0.01)) {
    throw new DocumentError('DOCUMENT_PAGE_MAPPING_UNAVAILABLE', 'Figure cropping is unavailable for rotated or offset PDF page boxes; use the full page image.', pdfRasterStage);
  }
  const [bottom, top] = coordOrigin === 'BOTTOMLEFT' ? [b, t] : [height - b, height - t];
  if (r <= l || top <= bottom) invalidCrop('Crop must describe a positive rectangle.');
  const actual = { l: Math.max(0, l), r: Math.min(width, r), b: Math.max(0, bottom), t: Math.min(height, top) };
  if (actual.r <= actual.l || actual.t <= actual.b) invalidCrop('Crop does not intersect the physical page.');
  return { x: actual.l, y: height - actual.t, width: actual.r - actual.l, height: actual.t - actual.b,
    crop: { ...actual, coordOrigin: 'BOTTOMLEFT', unit: 'pdf-point' } };
}

function geometrySize(size: Size, scale: number): Size {
  return { width: Math.max(1, Math.ceil(size.width * scale)), height: Math.max(1, Math.ceil(size.height * scale)) };
}

export function planPdfRaster(page: PdfiumPageGeometry, request: PdfRasterCrop | undefined, limits: GeometryLimits) {
  const region = rasterRegion(page, request);
  const maxViewportEdge = 0x7fffffff;
  let scale = Math.min(limits.dpi / 72,
    limits.dimension / Math.max(region.width, region.height), Math.sqrt(limits.pixels / region.width / region.height),
    maxViewportEdge / Math.max(page.width, page.height));
  const fits = ({ width, height }: Size) => width <= limits.dimension && height <= limits.dimension && width * height <= limits.pixels;
  if (!fits(geometrySize(region, scale))) {
    let low = 0;
    let high = scale;
    for (let step = 0; step < 48; step++) {
      const middle = (low + high) / 2;
      if (fits(geometrySize(region, middle))) low = middle;
      else high = middle;
    }
    scale = low;
  }
  const { width, height } = geometrySize(region, scale);
  const full = geometrySize(page, scale);
  const fullWidth = Math.min(full.width, maxViewportEdge);
  const fullHeight = Math.min(full.height, maxViewportEdge);
  const x = Math.min(fullWidth - width, Math.round(region.x / page.width * fullWidth));
  const y = Math.min(fullHeight - height, Math.round(region.y / page.height * fullHeight));
  return { width, height, viewport: { x: -x, y: -y, width: fullWidth, height: fullHeight }, crop: region.crop };
}
