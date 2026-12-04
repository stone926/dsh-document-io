import type { Ptr } from '@embedpdf/engine-runtime';
import { DocumentError } from './errors.js';
import type { PdfiumBox, PdfiumCharacter } from './pdfium-engine.js';
import { isAxisAlignedRectangle } from './pdfium-engine-document.js';
import { addPointer, pdfTextStage, type PdfiumRuntime } from './pdfium-engine-runtime.js';
import { pdfiumFilledRule, pdfiumStrokedFrame, pdfiumStrokedHorizontalRule } from './pdfium-engine-rule.js';

export interface PdfiumImageObject {
  bbox: PdfiumBox;
  pixelWidth: number;
  pixelHeight: number;
}

type Matrix = [number, number, number, number, number, number];
const identity: Matrix = [1, 0, 0, 1, 0, 0];
const textObject = 1, pathObject = 2, imageObject = 3, formObject = 5;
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

function objectTransform(runtime: PdfiumRuntime, object: Ptr, scratch: Ptr, outer: Matrix): Matrix | undefined {
  if (!runtime.api.FPDFPageObj_GetMatrix(object, scratch)) return;
  const values = runtime.view(scratch, 24);
  const a = values.getFloat32(0, true), b = values.getFloat32(4, true), c = values.getFloat32(8, true);
  const d = values.getFloat32(12, true), e = values.getFloat32(16, true), f = values.getFloat32(20, true);
  const [xx, yx, xy, yy, tx, ty] = outer;
  return [xx * a + xy * b, yx * a + yy * b, xx * c + xy * d, yx * c + yy * d,
    xx * e + xy * f + tx, yx * e + yy * f + ty];
}

export interface PdfiumPaintVisitor {
  needsBounds: boolean;
  needsRasterBounds?: boolean;
  object(holder: Ptr, index: number, handle: Ptr, type: number, fullyVisible: boolean, raster?: PdfiumRasterPlacement): void;
}

type Point = [number, number];
export interface PdfiumClip { box?: PdfiumBox; rectangular: boolean; rasterPaths?: Point[][] | null }
export interface PdfiumRasterPlacement { matrix: Matrix; clip: PdfiumBox; paths: Point[][]; crop: PdfiumBox; rotation: number }

function cross([x, y]: Point, [u, v]: Point, [a, b]: Point) {
  return (u - x) * (b - y) - (v - y) * (a - x);
}

function convexQuad(points: Point[], count: number): Point[] | undefined {
  if (points.length !== count || (count !== 4 && count !== 5) || points.some(point => !point.every(Number.isFinite))) return;
  const [a, b, c, d, close] = points as [Point, Point, Point, Point, Point?];
  if (close && (close[0] !== a[0] || close[1] !== a[1])) return;
  const quad = [a, b, c, d];
  const signs = quad.map((point, index) => cross(point, quad[(index + 1) % 4]!, quad[(index + 2) % 4]!));
  if (signs.every(sign => sign > 0)) return quad;
  if (signs.every(sign => sign < 0)) return quad.reverse();
}

export function rasterAlphaBounds([left, top, right, bottom]: PdfiumBox, placement: PdfiumRasterPlacement): PdfiumBox | undefined {
  const { matrix: [a, b, c, d, e, f], clip, paths, crop, rotation } = placement;
  const corners: Point[] = [[left, 1 - top], [right, 1 - top], [left, 1 - bottom], [right, 1 - bottom]];
  const points = corners.map(([x, y]): Point => [a * x + c * y + e, b * x + d * y + f]);
  if (!paths.every(path => points.every(point => path.every((from, index) => cross(from, path[(index + 1) % 4]!, point) >= 0)))) return;
  const x = points.map(point => point[0]), y = points.map(point => point[1]);
  const box = intersection(displayBox(Math.min(...x), Math.min(...y), Math.max(...x), Math.max(...y), crop, rotation), clip);
  if (box.every(Number.isFinite) && box[0] < box[2] && box[1] < box[3]) return box;
}

export function pageTextGeometry(runtime: PdfiumRuntime, page: Ptr, scratch: Ptr, crop: PdfiumBox, rotation: number,
  collectRules: boolean, visitor?: PdfiumPaintVisitor) {
  const { api } = runtime;
  const pageBox = displayBox(crop[0], crop[3], crop[2], crop[1], crop, rotation);
  const clips = new Map<Ptr, PdfiumClip>();
  const rules: PdfiumBox[] = [];
  const strokedHorizontalRules: PdfiumBox[] = [];
  const frames: PdfiumBox[] = [];
  const imageObjects: PdfiumImageObject[] = [];
  let remaining = maxGeometryEntries;
  function budget(entries: number) {
    remaining -= Math.max(0, entries);
    if (remaining < 0) throw new DocumentError('DOCUMENT_TOO_LARGE', 'PDF page clipping geometry exceeds the native text budget.', pdfTextStage);
  }
  function objectClip(object: Ptr, matrix: Matrix, inherited: PdfiumClip, ruleOnly = false, trackRaster = false): PdfiumClip {
    const clip = api.FPDFPageObj_GetClipPath(object);
    if (!clip) return inherited;
    const paths = api.FPDFClipPath_CountPaths(clip);
    if (paths === -1) return inherited;
    if (ruleOnly) {
      if (paths > 8 || !inherited.rectangular && !trackRaster) return { rectangular: false, rasterPaths: null };
    } else budget(paths);
    let bounds = inherited.box, rectangular = inherited.rectangular && paths > 0;
    let rasterPaths = trackRaster && inherited.rasterPaths !== null && (inherited.rasterPaths?.length ?? 0) + paths <= 16
      ? [...(inherited.rasterPaths ?? [])] : null;
    const [a, b, c, d, e, f] = matrix;
    for (let path = 0; path < paths; path++) {
      const count = api.FPDFClipPath_CountPathSegments(clip, path);
      if (ruleOnly) {
        if (count !== 4 && count !== 5) return { rectangular: false, rasterPaths: null };
      } else budget(count);
      if (count < 0) { rectangular = false; rasterPaths = null; continue; }
      let left = Infinity, bottom = Infinity, right = -Infinity, top = -Infinity;
      const points: [number, number][] = [];
      const checkQuad = (rectangular || rasterPaths !== null) && (count === 4 || count === 5);
      for (let index = 0; index < count; index++) {
        const segment = api.FPDFClipPath_GetPathSegment(clip, path, index);
        if (!segment || !api.FPDFPathSegment_GetPoint(segment, scratch, addPointer(scratch, 4))) {
          left = NaN;
          break;
        }
        const point = runtime.view(scratch, 8);
        const x = point.getFloat32(0, true), y = point.getFloat32(4, true);
        const px = a * x + c * y + e, py = b * x + d * y + f;
        if (checkQuad && api.FPDFPathSegment_GetType(segment) === (index === 0 ? 2 : 0)) points.push([px, py]);
        left = Math.min(left, px); right = Math.max(right, px);
        bottom = Math.min(bottom, py); top = Math.max(top, py);
      }
      const next: PdfiumBox = count === 0 ? [0, 0, 0, 0] : displayBox(left, bottom, right, top, crop, rotation);
      if (next.every(Number.isFinite)) bounds = bounds ? intersection(bounds, next) : next;
      if (rectangular) rectangular = points.length === count && isAxisAlignedRectangle(points);
      if (rasterPaths) {
        const quad = convexQuad(points, count);
        if (quad) rasterPaths.push(quad);
        else rasterPaths = null;
      }
    }
    return { box: bounds, rectangular, ...(trackRaster && { rasterPaths }) };
  }
  function fullyVisible(object: Ptr, matrix: Matrix, clip: PdfiumClip): boolean {
    if (!clip.rectangular || !api.FPDFPageObj_GetBounds(object, scratch, addPointer(scratch, 4), addPointer(scratch, 8), addPointer(scratch, 12))) return false;
    const values = runtime.view(scratch, 16);
    const l = values.getFloat32(0, true), b = values.getFloat32(4, true), r = values.getFloat32(8, true), t = values.getFloat32(12, true);
    const [xx, yx, xy, yy, tx, ty] = matrix;
    const x = [xx * l + xy * b, xx * r + xy * b, xx * l + xy * t, xx * r + xy * t];
    const y = [yx * l + yy * b, yx * r + yy * b, yx * l + yy * t, yx * r + yy * t];
    const box = displayBox(Math.min(...x) + tx, Math.min(...y) + ty, Math.max(...x) + tx, Math.max(...y) + ty, crop, rotation);
    const visible = clip.box ? intersection(pageBox, clip.box) : pageBox;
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
  function displayAxisAlignedBox(box: PdfiumBox, [scaleX, , , scaleY, offsetX, offsetY]: Matrix) {
    const x = [scaleX * box[0] + offsetX, scaleX * box[2] + offsetX];
    const y = [scaleY * box[3] + offsetY, scaleY * box[1] + offsetY];
    return displayBox(Math.min(...x), Math.min(...y), Math.max(...x), Math.max(...y), crop, rotation);
  }
  const stack: { holder: Ptr; isPage: boolean; matrix: Matrix; clip: PdfiumClip }[] =
    [{ holder: page, isPage: true, matrix: identity, clip: { rectangular: true } }];
  while (stack.length) {
    const { holder, isPage, matrix, clip } = stack.pop()!;
    const count = isPage ? api.FPDFPage_CountObjects(holder) : api.FPDFFormObj_CountObjects(holder);
    budget(count);
    for (let index = 0; index < count; index++) {
      const object = isPage ? api.FPDFPage_GetObject(holder, index) : api.FPDFFormObj_GetObject(holder, index);
      const type = api.FPDFPageObj_GetType(object);
      const relevant = type === textObject || type === formObject;
      const raster = type === imageObject && visitor?.needsRasterBounds;
      const rule = collectRules && isPage && type === pathObject && rules.length <= 4096
        ? pdfiumFilledRule(runtime, object, scratch) : undefined;
      const axisAligned = matrix[1] === 0 && matrix[2] === 0 && matrix[0] !== 0 && matrix[3] !== 0;
      const strokedRule = collectRules && axisAligned && type === pathObject && !rule && strokedHorizontalRules.length <= 2048
        ? pdfiumStrokedHorizontalRule(runtime, object, scratch) : undefined;
      const frame = collectRules && axisAligned && type === pathObject && frames.length <= 128
        ? pdfiumStrokedFrame(runtime, object, scratch, pageBox[2] * 0.12 / Math.abs(matrix[0]), pageBox[3] * 0.12 / Math.abs(matrix[3])) : undefined;
      const needsClip = relevant || visitor?.needsBounds || raster || type === imageObject;
      const trackRaster = raster || type === formObject && visitor?.needsRasterBounds;
      const bounds = needsClip || rule || strokedRule || frame ? objectClip(object, matrix, clip, !relevant && !visitor?.needsBounds, trackRaster) : clip;
      if (type === imageObject && imageObjects.length < 256) {
        if (api.FPDFPageObj_GetIsActive(object, scratch) && runtime.view(scratch, 4).getInt32(0, true)
          && api.FPDFPageObj_GetBounds(object, scratch, addPointer(scratch, 4), addPointer(scratch, 8), addPointer(scratch, 12))) {
          const values = runtime.view(scratch, 16);
          const l = values.getFloat32(0, true), b = values.getFloat32(4, true), r = values.getFloat32(8, true), t = values.getFloat32(12, true);
          const [xx, yx, xy, yy, tx, ty] = matrix;
          const xs = [xx * l + xy * b, xx * r + xy * b, xx * l + xy * t, xx * r + xy * t];
          const ys = [yx * l + yy * b, yx * r + yy * b, yx * l + yy * t, yx * r + yy * t];
          const rawBox = displayBox(Math.min(...xs) + tx, Math.min(...ys) + ty, Math.max(...xs) + tx, Math.max(...ys) + ty, crop, rotation);
          const visibleLimit = bounds.box ? intersection(pageBox, bounds.box) : pageBox;
          const clipped = intersection(rawBox, visibleLimit);
          if (clipped.every(Number.isFinite) && clipped[0] < clipped[2] && clipped[1] < clipped[3]) {
            let pixelWidth = 0, pixelHeight = 0;
            if (api.FPDFImageObj_GetImagePixelSize(object, scratch, addPointer(scratch, 4))) {
              pixelWidth = runtime.view(scratch, 8).getUint32(0, true);
              pixelHeight = runtime.view(scratch, 8).getUint32(4, true);
            }
            imageObjects.push({ bbox: clipped, pixelWidth, pixelHeight });
          }
        }
      }
      if (frame && bounds.rectangular) {
        const visible = displayAxisAlignedBox(frame, matrix);
        const limit = bounds.box ? intersection(pageBox, bounds.box) : pageBox;
        if (visible[0] >= limit[0] && visible[1] >= limit[1] && visible[2] <= limit[2] && visible[3] <= limit[3]) frames.push(visible);
      }
      const imageMatrix = raster && bounds.rasterPaths !== null && api.FPDFPageObj_GetIsActive(object, scratch)
        && runtime.view(scratch, 4).getInt32(0, true) && objectTransform(runtime, object, scratch, matrix);
      visitor?.object(holder, index, object, type, visitor.needsBounds && fullyVisible(object, matrix, bounds) &&
        (type !== pathObject || pathPaints(object)), imageMatrix
        ? { matrix: imageMatrix, clip: bounds.box ? intersection(pageBox, bounds.box) : pageBox, paths: bounds.rasterPaths ?? [], crop, rotation } : undefined);
      if (type === textObject) {
        if (bounds.box) clips.set(object, bounds);
      } else if (type === formObject) {
        const next = objectTransform(runtime, object, scratch, matrix);
        if (next) stack.push({ holder: object, isPage: false, matrix: next, clip: bounds });
      } else if (rule && bounds.rectangular) {
        const visible = displayBox(rule[0], rule[3], rule[2], rule[1], crop, rotation);
        const pageBox: PdfiumBox = [0, 0, crop[2] - crop[0], crop[1] - crop[3]];
        const clipped = intersection(visible, bounds.box ? intersection(pageBox, bounds.box) : pageBox);
        if (clipped[0] < clipped[2] && clipped[1] < clipped[3]) rules.push(clipped);
      } else if (strokedRule && bounds.rectangular) {
        const visible = displayAxisAlignedBox(strokedRule, matrix);
        const clipped = intersection(visible, bounds.box ? intersection(pageBox, bounds.box) : pageBox);
        if (clipped[0] < clipped[2] && clipped[1] < clipped[3]) strokedHorizontalRules.push(clipped);
      }
    }
  }
  return {
    clips,
    rules: rules.length <= 4096 ? rules : [],
    strokedHorizontalRules: strokedHorizontalRules.length <= 2048 ? strokedHorizontalRules : [],
    frames: frames.length <= 128 ? frames : [],
    imageObjects,
  };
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
