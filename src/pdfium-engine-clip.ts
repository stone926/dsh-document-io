import type { Ptr } from '@embedpdf/engine-runtime';
import { DocumentError } from './errors.js';
import type { PdfiumBox, PdfiumCharacter } from './pdfium-engine.js';
import { addPointer, pdfTextStage, type PdfiumRuntime } from './pdfium-engine-runtime.js';

type Matrix = [number, number, number, number, number, number];
const identity: Matrix = [1, 0, 0, 1, 0, 0];
const textObject = 1, pathObject = 2, formObject = 5;
const maxGeometryEntries = 1_000_000;

export function displayBox(left: number, bottom: number, right: number, top: number,
  [cropLeft, cropTop, cropRight, cropBottom]: PdfiumBox, rotation: number): PdfiumBox {
  switch (rotation) {
    case 90: return [bottom - cropBottom, left - cropLeft, top - cropBottom, right - cropLeft];
    case 180: return [cropRight - right, bottom - cropBottom, cropRight - left, top - cropBottom];
    case 270: return [cropTop - top, cropRight - right, cropTop - bottom, cropRight - left];
    default: return [left - cropLeft, cropTop - top, right - cropLeft, cropTop - bottom];
  }
}

export function intersectsBox(glyph: PdfiumBox, clip: PdfiumBox) {
  return clip[0] < clip[2] && clip[1] < clip[3] && glyph[2] > clip[0] && glyph[0] < clip[2]
    && glyph[3] > clip[1] && glyph[1] < clip[3];
}

function intersection(left: PdfiumBox, right: PdfiumBox): PdfiumBox {
  return [Math.max(left[0], right[0]), Math.max(left[1], right[1]), Math.min(left[2], right[2]), Math.min(left[3], right[3])];
}

function formTransform(runtime: PdfiumRuntime, form: Ptr, scratch: Ptr, outer: Matrix): Matrix | undefined {
  if (!runtime.api.FPDFPageObj_GetMatrix(form, scratch)) return;
  const values = runtime.view(scratch, 24);
  const a = values.getFloat32(0, true), b = values.getFloat32(4, true), c = values.getFloat32(8, true);
  const d = values.getFloat32(12, true), e = values.getFloat32(16, true), f = values.getFloat32(20, true);
  const [xx, yx, xy, yy, tx, ty] = outer;
  return [xx * a + xy * b, yx * a + yy * b, xx * c + xy * d, yx * c + yy * d,
    xx * e + xy * f + tx, yx * e + yy * f + ty];
}

export interface PdfiumPaintVisitor {
  needsBounds: boolean;
  object(holder: Ptr, index: number, handle: Ptr, type: number, fullyVisible: boolean): void;
}

export function pageClipBoxes(runtime: PdfiumRuntime, page: Ptr, scratch: Ptr, crop: PdfiumBox, rotation: number,
  visitor?: PdfiumPaintVisitor) {
  const { api } = runtime;
  const clips = new Map<Ptr, PdfiumBox>();
  let remaining = maxGeometryEntries;
  function budget(entries: number) {
    remaining -= Math.max(0, entries);
    if (remaining < 0) throw new DocumentError('DOCUMENT_TOO_LARGE', 'PDF page clipping geometry exceeds the native text budget.', pdfTextStage);
  }
  type Clip = { box?: PdfiumBox; rectangular: boolean };
  function objectClip(object: Ptr, matrix: Matrix, inherited: Clip): Clip {
    const clip = api.FPDFPageObj_GetClipPath(object);
    if (!clip) return inherited;
    const paths = api.FPDFClipPath_CountPaths(clip);
    if (paths === -1) return inherited;
    budget(paths);
    let bounds = inherited.box, rectangular = inherited.rectangular && paths > 0;
    const [a, b, c, d, e, f] = matrix;
    for (let path = 0; path < paths; path++) {
      const count = api.FPDFClipPath_CountPathSegments(clip, path);
      budget(count);
      if (count < 0) { rectangular = false; continue; }
      let left = Infinity, bottom = Infinity, right = -Infinity, top = -Infinity;
      const points: [number, number][] = [];
      const checkRectangle = visitor?.needsBounds && rectangular && (count === 4 || count === 5);
      for (let index = 0; index < count; index++) {
        const segment = api.FPDFClipPath_GetPathSegment(clip, path, index);
        if (!segment || !api.FPDFPathSegment_GetPoint(segment, scratch, addPointer(scratch, 4))) {
          left = NaN;
          break;
        }
        const point = runtime.view(scratch, 8);
        const x = point.getFloat32(0, true), y = point.getFloat32(4, true);
        const px = a * x + c * y + e, py = b * x + d * y + f;
        if (checkRectangle && api.FPDFPathSegment_GetType(segment) === (index === 0 ? 2 : 0)) points.push([px, py]);
        left = Math.min(left, px); right = Math.max(right, px);
        bottom = Math.min(bottom, py); top = Math.max(top, py);
      }
      const next: PdfiumBox = count === 0 ? [0, 0, 0, 0] : displayBox(left, bottom, right, top, crop, rotation);
      if (next.every(Number.isFinite)) bounds = bounds ? intersection(bounds, next) : next;
      if (visitor?.needsBounds) {
        rectangular &&= points.length === count && (count === 4 || count === 5) &&
          (count === 4 || points[4]![0] === points[0]![0] && points[4]![1] === points[0]![1]) &&
          points.slice(0, 4).every(([x, y], i) => {
            const next = points[(i + 1) % 4]!;
            return (x === left || x === right) && (y === bottom || y === top) && (x === next[0]) !== (y === next[1]);
          }) && new Set(points.slice(0, 4).map(point => point.join(','))).size === 4;
      }
    }
    return { box: bounds, rectangular };
  }
  function fullyVisible(object: Ptr, matrix: Matrix, clip: Clip): boolean {
    if (!clip.rectangular || !api.FPDFPageObj_GetBounds(object, scratch, addPointer(scratch, 4), addPointer(scratch, 8), addPointer(scratch, 12))) return false;
    const values = runtime.view(scratch, 16);
    const l = values.getFloat32(0, true), b = values.getFloat32(4, true), r = values.getFloat32(8, true), t = values.getFloat32(12, true);
    const [xx, yx, xy, yy, tx, ty] = matrix;
    const x = [xx * l + xy * b, xx * r + xy * b, xx * l + xy * t, xx * r + xy * t];
    const y = [yx * l + yy * b, yx * r + yy * b, yx * l + yy * t, yx * r + yy * t];
    const box = displayBox(Math.min(...x) + tx, Math.min(...y) + ty, Math.max(...x) + tx, Math.max(...y) + ty, crop, rotation);
    const page = displayBox(crop[0], crop[3], crop[2], crop[1], crop, rotation);
    const visible = clip.box ? intersection(page, clip.box) : page;
    return box[0] >= visible[0] && box[1] >= visible[1] && box[2] <= visible[2] && box[3] <= visible[3] &&
      box[0] < box[2] && box[1] < box[3];
  }
  function pathPaints(object: Ptr): boolean {
    const second = addPointer(scratch, 4), third = addPointer(scratch, 8), fourth = addPointer(scratch, 12);
    if (!api.FPDFPath_GetDrawMode(object, scratch, second)) return false;
    const mode = runtime.view(scratch, 8);
    const fill = mode.getInt32(0, true) !== 0, stroke = mode.getInt32(4, true) !== 0;
    return (fill && api.FPDFPageObj_GetFillColor(object, scratch, second, third, fourth) && runtime.view(fourth, 4).getUint32(0, true) > 0) ||
      (stroke && api.FPDFPageObj_GetStrokeColor(object, scratch, second, third, fourth) && runtime.view(fourth, 4).getUint32(0, true) > 0);
  }
  const stack: { holder: Ptr; isPage: boolean; matrix: Matrix; clip: Clip }[] =
    [{ holder: page, isPage: true, matrix: identity, clip: { rectangular: true } }];
  while (stack.length) {
    const { holder, isPage, matrix, clip } = stack.pop()!;
    const count = isPage ? api.FPDFPage_CountObjects(holder) : api.FPDFFormObj_CountObjects(holder);
    budget(count);
    for (let index = 0; index < count; index++) {
      const object = isPage ? api.FPDFPage_GetObject(holder, index) : api.FPDFFormObj_GetObject(holder, index);
      const type = api.FPDFPageObj_GetType(object);
      const relevant = type === textObject || type === formObject;
      const bounds = relevant || visitor?.needsBounds ? objectClip(object, matrix, clip) : clip;
      visitor?.object(holder, index, object, type, visitor.needsBounds && fullyVisible(object, matrix, bounds) &&
        (type !== pathObject || pathPaints(object)));
      if (type === textObject) {
        if (bounds.box) clips.set(object, bounds.box);
      } else if (type === formObject) {
        const next = formTransform(runtime, object, scratch, matrix);
        if (next) stack.push({ holder: object, isPage: false, matrix: next, clip: bounds });
      }
    }
  }
  return clips;
}

export function retainPageCharacters(characters: PdfiumCharacter[], clipped: Set<PdfiumCharacter>): PdfiumCharacter[] {
  if (!clipped.size) return characters;
  const output: PdfiumCharacter[] = [], separators: PdfiumCharacter[] = [];
  let removed = false;
  for (const character of characters) {
    if (character.generated) {
      separators.push(character);
    } else if (clipped.has(character)) {
      removed = true;
    } else {
      if (!removed) {
        for (const separator of separators) output.push(separator);
      } else if (output.length && separators.length) {
        const boundary = separators.findIndex(separator => separator.text === '\r' || separator.text === '\n');
        const first = separators[Math.max(boundary, 0)]!;
        output.push(first);
        if (first.text === '\r' && separators[boundary + 1]?.text === '\n') output.push(separators[boundary + 1]!);
      }
      separators.length = 0;
      removed = false;
      output.push(character);
    }
  }
  if (!removed) for (const separator of separators) output.push(separator);
  return output;
}
