import type { Ptr } from '@embedpdf/engine-runtime';
import { isAxisAlignedRectangle, type PdfiumBox } from './pdfium-engine-document.js';
import { addPointer, type PdfiumRuntime } from './pdfium-engine-runtime.js';

export function pdfiumFilledRule(runtime: PdfiumRuntime, object: Ptr, scratch: Ptr): PdfiumBox | undefined {
  const { api } = runtime;
  const next = addPointer(scratch, 4), third = addPointer(scratch, 8), last = addPointer(scratch, 12);
  if (!api.FPDFPageObj_GetBounds(object, scratch, next, third, last)) return;
  const values = runtime.view(scratch, 16);
  const left = values.getFloat32(0, true), bottom = values.getFloat32(4, true);
  const right = values.getFloat32(8, true), top = values.getFloat32(12, true);
  const narrow = Math.min(right - left, top - bottom), long = Math.max(right - left, top - bottom);
  if (![left, bottom, right, top].every(Number.isFinite) || narrow <= 0 || narrow > 2 || long < 12) return;
  if (!api.FPDFPageObj_GetIsActive(object, scratch) || !runtime.view(scratch, 4).getInt32(0, true)) return;
  if (!api.FPDFPath_GetDrawMode(object, scratch, next)) return;
  const mode = runtime.view(scratch, 8);
  if (mode.getInt32(0, true) === 0 || mode.getInt32(4, true) !== 0) return;
  if (!api.FPDFPageObj_GetFillColor(object, scratch, next, third, last)) return;
  const rgba = runtime.view(scratch, 16);
  if (rgba.getUint32(12, true) !== 255 || [0, 4, 8].every(offset => rgba.getUint32(offset, true) === 255)) return;
  if (api.FPDFPath_CountSegments(object) !== 5 || !api.FPDFPageObj_GetMatrix(object, scratch)) return;
  const matrix = runtime.view(scratch, 24);
  const a = matrix.getFloat32(0, true), b = matrix.getFloat32(4, true), c = matrix.getFloat32(8, true), d = matrix.getFloat32(12, true);
  if (a === 0 || b !== 0 || c !== 0 || d === 0) return;
  const points: [number, number][] = [];
  for (let index = 0; index < 5; index++) {
    const segment = api.FPDFPath_GetPathSegment(object, index);
    if (!segment || api.FPDFPathSegment_GetType(segment) !== (index === 0 ? 2 : 0) ||
      api.FPDFPathSegment_GetClose(segment) !== (index === 4) || !api.FPDFPathSegment_GetPoint(segment, scratch, next)) return;
    const point = runtime.view(scratch, 8);
    points.push([point.getFloat32(0, true), point.getFloat32(4, true)]);
  }
  if (isAxisAlignedRectangle(points)) return [left, top, right, bottom];
}
