import type { Ptr } from '@embedpdf/engine-runtime';
import { isAxisAlignedRectangle, type PdfiumBox } from './pdfium-engine-document.js';
import { addPointer, type PdfiumRuntime } from './pdfium-engine-runtime.js';

export function unconditionalPath(runtime: PdfiumRuntime, object: Ptr, scratch: Ptr): boolean {
  const { api } = runtime;
  const count = api.FPDFPageObj_CountMarks(object);
  if (count < 0 || count > 128) return false;
  const name = addPointer(scratch, 8);
  for (let index = 0; index < count; index++) {
    const mark = api.FPDFPageObj_GetMark(object, index);
    if (!mark || !api.FPDFPageObjMark_GetName(mark, runtime.nullPointer, 0, scratch)
      || api.FPDFPageObjMark_GetParamValueType(mark, 'OC') !== 0) return false;
    if (runtime.view(scratch, 4).getUint32(0, true) !== 6) continue;
    if (!api.FPDFPageObjMark_GetName(mark, name, 6, scratch)) return false;
    if (Buffer.from(runtime.mem.readBytes(name, 6)).toString('utf16le') === 'OC\0') return false;
  }
  return true;
}

function rectangularPath(runtime: PdfiumRuntime, object: Ptr, scratch: Ptr, count: number, implicitClose = false): PdfiumBox | undefined {
  const { api } = runtime;
  const next = addPointer(scratch, 4);
  if (!api.FPDFPageObj_GetMatrix(object, scratch)) return;
  const matrix = runtime.view(scratch, 24);
  const a = matrix.getFloat32(0, true), b = matrix.getFloat32(4, true), c = matrix.getFloat32(8, true), d = matrix.getFloat32(12, true);
  const e = matrix.getFloat32(16, true), f = matrix.getFloat32(20, true);
  if (a === 0 || b !== 0 || c !== 0 || d === 0) return;
  const points: [number, number][] = [];
  for (let index = 0; index < count; index++) {
    const segment = api.FPDFPath_GetPathSegment(object, index);
    const last = index === count - 1;
    if (!segment || api.FPDFPathSegment_GetType(segment) !== (index === 0 ? 2 : 0)
      || (!last || !implicitClose) && api.FPDFPathSegment_GetClose(segment) !== last
      || !api.FPDFPathSegment_GetPoint(segment, scratch, next)) return;
    const point = runtime.view(scratch, 8);
    points.push([point.getFloat32(0, true), point.getFloat32(4, true)]);
  }
  if (!isAxisAlignedRectangle(points)) return;
  const [x, y] = points[0]!, [u, v] = points[2]!;
  const left = a * x + e, right = a * u + e, bottom = d * y + f, top = d * v + f;
  return [Math.min(left, right), Math.max(top, bottom), Math.max(left, right), Math.min(top, bottom)];
}

export function pdfiumFilledRule(runtime: PdfiumRuntime, object: Ptr, scratch: Ptr, scaleX: number, scaleY: number): PdfiumBox | undefined {
  const { api } = runtime;
  const next = addPointer(scratch, 4), third = addPointer(scratch, 8), last = addPointer(scratch, 12);
  if (!api.FPDFPageObj_GetBounds(object, scratch, next, third, last)) return;
  const values = runtime.view(scratch, 16);
  const left = values.getFloat32(0, true), bottom = values.getFloat32(4, true);
  const right = values.getFloat32(8, true), top = values.getFloat32(12, true);
  const width = (right - left) * scaleX, height = (top - bottom) * scaleY;
  const narrow = Math.min(width, height), long = Math.max(width, height);
  const smallBar = width >= 2.5 && width >= 5 * height;
  if (![left, bottom, right, top].every(Number.isFinite) || narrow <= 0 || narrow > 2 || long < 6 && !smallBar) return;
  if (!api.FPDFPageObj_GetIsActive(object, scratch) || !runtime.view(scratch, 4).getInt32(0, true)) return;
  if (!api.FPDFPath_GetDrawMode(object, scratch, next)) return;
  const mode = runtime.view(scratch, 8);
  if (mode.getInt32(0, true) === 0 || mode.getInt32(4, true) !== 0) return;
  if (!api.FPDFPageObj_GetFillColor(object, scratch, next, third, last)) return;
  const rgba = runtime.view(scratch, 16);
  if (rgba.getUint32(12, true) !== 255 || [0, 4, 8].every(offset => rgba.getUint32(offset, true) === 255)) return;
  const count = api.FPDFPath_CountSegments(object);
  if ((count === 4 || count === 5) && rectangularPath(runtime, object, scratch, count, true)
    && unconditionalPath(runtime, object, scratch)) return [left, top, right, bottom];
}

export function pdfiumStrokedFrame(runtime: PdfiumRuntime, object: Ptr, scratch: Ptr,
  minimumWidth: number, minimumHeight: number): PdfiumBox | undefined {
  const { api } = runtime;
  const next = addPointer(scratch, 4), third = addPointer(scratch, 8), last = addPointer(scratch, 12);
  if (!api.FPDFPageObj_GetBounds(object, scratch, next, third, last)) return;
  const bounds = runtime.view(scratch, 16);
  if (bounds.getFloat32(8, true) - bounds.getFloat32(0, true) < minimumWidth
    || bounds.getFloat32(12, true) - bounds.getFloat32(4, true) < minimumHeight) return;
  if (!api.FPDFPageObj_GetIsActive(object, scratch) || !runtime.view(scratch, 4).getInt32(0, true)) return;
  if (!api.FPDFPath_GetDrawMode(object, scratch, next) || !runtime.view(scratch, 8).getInt32(4, true)) return;
  if (!api.FPDFPageObj_GetStrokeColor(object, scratch, next, third, last)) return;
  const rgba = runtime.view(scratch, 16);
  if (rgba.getUint32(12, true) !== 255 || [0, 4, 8].every(offset => rgba.getUint32(offset, true) === 255)) return;
  const count = api.FPDFPath_CountSegments(object);
  if (count !== 4 && count !== 5) return;
  const box = rectangularPath(runtime, object, scratch, count);
  if (box && box[2] - box[0] >= minimumWidth && box[1] - box[3] >= minimumHeight && unconditionalPath(runtime, object, scratch)) return box;
}

export function pdfiumStrokedHorizontalRule(runtime: PdfiumRuntime, object: Ptr, scratch: Ptr, scaleX: number, scaleY: number): PdfiumBox | undefined {
  const { api } = runtime;
  const next = addPointer(scratch, 4), third = addPointer(scratch, 8), last = addPointer(scratch, 12);
  if (!api.FPDFPageObj_GetBounds(object, scratch, next, third, last)) return;
  const bounds = runtime.view(scratch, 16);
  const left = bounds.getFloat32(0, true), bottom = bounds.getFloat32(4, true);
  const right = bounds.getFloat32(8, true), top = bounds.getFloat32(12, true);
  if (![left, bottom, right, top].every(Number.isFinite) || (right - left) * scaleX < 2.5 || (top - bottom) * scaleY > 2.5) return;
  if (!api.FPDFPageObj_GetIsActive(object, scratch) || !runtime.view(scratch, 4).getInt32(0, true)) return;
  if (!api.FPDFPath_GetDrawMode(object, scratch, next)) return;
  const mode = runtime.view(scratch, 8);
  if (mode.getInt32(0, true) !== 0 || mode.getInt32(4, true) === 0) return;
  if (!api.FPDFPageObj_GetStrokeColor(object, scratch, next, third, last)) return;
  const rgba = runtime.view(scratch, 16);
  if (rgba.getUint32(12, true) === 0 || [0, 4, 8].every(offset => rgba.getUint32(offset, true) === 255)) return;
  if (api.FPDFPath_CountSegments(object) !== 2) return;
  if (!api.FPDFPageObj_GetMatrix(object, scratch)) return;
  const matrix = runtime.view(scratch, 24);
  const a = matrix.getFloat32(0, true), b = matrix.getFloat32(4, true);
  const c = matrix.getFloat32(8, true), d = matrix.getFloat32(12, true);
  const e = matrix.getFloat32(16, true), f = matrix.getFloat32(20, true);
  const seg0 = api.FPDFPath_GetPathSegment(object, 0);
  const seg1 = api.FPDFPath_GetPathSegment(object, 1);
  if (!seg0 || !seg1 || api.FPDFPathSegment_GetType(seg0) !== 2 || api.FPDFPathSegment_GetType(seg1) !== 0) return;
  if (!api.FPDFPathSegment_GetPoint(seg0, scratch, next)) return;
  const p0x = runtime.view(scratch, 8).getFloat32(0, true), p0y = runtime.view(scratch, 8).getFloat32(4, true);
  if (!api.FPDFPathSegment_GetPoint(seg1, scratch, next)) return;
  const p1x = runtime.view(scratch, 8).getFloat32(0, true), p1y = runtime.view(scratch, 8).getFloat32(4, true);
  const x0 = a * p0x + c * p0y + e, y0 = b * p0x + d * p0y + f;
  const x1 = a * p1x + c * p1y + e, y1 = b * p1x + d * p1y + f;
  if (Math.abs(y1 - y0) * scaleY > 1.0 || Math.abs(x1 - x0) * scaleX < 2.5) return;
  if (!unconditionalPath(runtime, object, scratch)) return;
  const yMid = (y0 + y1) / 2;
  const half = Math.max(0.25 / scaleY, (top - bottom) / 2);
  return [Math.min(x0, x1), yMid + half, Math.max(x0, x1), yMid - half];
}
