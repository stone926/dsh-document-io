import type { PdfPageShapes } from './pdfium-engine-shapes.js';
import type { Ptr } from '@embedpdf/engine-runtime';
import { DEFAULT_CONFIG } from '../config.js';
import { DocumentError } from '../errors.js';
import type { PdfiumBox, PdfiumCharacter } from './pdfium-engine.js';
import { isAxisAlignedRectangle } from './pdfium-engine-document.js';
import { addPointer, pdfTextStage, type PdfiumRuntime } from './pdfium-engine-runtime.js';
import { pdfiumFilledRule, pdfiumStrokedFrame, pdfiumStrokedHorizontalRule, unconditionalPath } from './pdfium-engine-rule.js';
import { paintsVectorPath, readPdfiumVectorPath, unionVectorBoxes, type PdfiumArrowhead, type PdfiumVectorPrimitive } from './pdfium-engine-vector.js';

export interface PdfiumImageObject {
  beside?: string;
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
  collectRules: boolean, visitor?: PdfiumPaintVisitor, maxImages = Number.MAX_SAFE_INTEGER,
  onImage?: (object: Ptr, ordinal: number) => void) {
  const { api } = runtime;
  const pageBox = displayBox(crop[0], crop[3], crop[2], crop[1], crop, rotation);
  const clips = new Map<Ptr, PdfiumClip>();
  const rules: PdfiumBox[] = [];
  const strokedHorizontalRules: PdfiumBox[] = [];
  const frames: PdfiumBox[] = [];
  const shortBars: PdfiumBox[] = [];
  const figureObjects = new Map<Ptr, PdfiumBox>();
  const imageObjects: PdfiumImageObject[] = [];
  const vectorPrimitives: PdfiumVectorPrimitive[] = [];
  const shapes: PdfPageShapes = { frames: [], lines: [] };
  const smallContours: PdfiumBox[] = [];
  const arrowheads: PdfiumArrowhead[] = [];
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
  function displayObjectBounds(object: Ptr, matrix: Matrix): PdfiumBox | undefined {
    if (!api.FPDFPageObj_GetBounds(object, scratch, addPointer(scratch, 4), addPointer(scratch, 8), addPointer(scratch, 12))) return;
    const values = runtime.view(scratch, 16);
    const l = values.getFloat32(0, true), b = values.getFloat32(4, true), r = values.getFloat32(8, true), t = values.getFloat32(12, true);
    const [xx, yx, xy, yy, tx, ty] = matrix;
    const x = [xx * l + xy * b, xx * r + xy * b, xx * l + xy * t, xx * r + xy * t];
    const y = [yx * l + yy * b, yx * r + yy * b, yx * l + yy * t, yx * r + yy * t];
    const box = displayBox(Math.min(...x) + tx, Math.min(...y) + ty, Math.max(...x) + tx, Math.max(...y) + ty, crop, rotation);
    if (box.every(Number.isFinite)) return box;
  }
  function fullyVisible(object: Ptr, matrix: Matrix, clip: PdfiumClip): boolean {
    const box = clip.rectangular && displayObjectBounds(object, matrix);
    if (!box) return false;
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
  function collectVectorPath(object: Ptr, matrix: Matrix, limit: PdfiumBox) {
    const count = api.FPDFPath_CountSegments(object);
    if (count < 2) return;
    const bbox = displayObjectBounds(object, matrix);
    if (!bbox || !intersectsBox(bbox, limit)) return;
    const width = bbox[2] - bbox[0], height = bbox[3] - bbox[1];
    if ((width < 0.7 || height < 0.7) && (count !== 2 || !collectRules)) return;
    if (count >= 32 && width <= 15 && height <= 15) {
      if (collectRules && smallContours.length < 4096 && bbox[0] >= limit[0] && bbox[1] >= limit[1]
        && bbox[2] <= limit[2] && bbox[3] <= limit[3] && paintsVectorPath(runtime, object, scratch)?.fill) {
        smallContours.push(bbox);
      }
      return;
    }
    const paint = paintsVectorPath(runtime, object, scratch);
    const transform = paint && objectTransform(runtime, object, scratch, matrix);
    if (!paint || !transform) return;
    budget(count);
    const [a, b, c, d, e, f] = transform;
    const strokeWidth = count === 2 && paint.stroke && api.FPDFPageObj_GetStrokeWidth(object, scratch)
      ? Math.sqrt(Math.abs(a * d - b * c)) * runtime.view(scratch, 4).getFloat32(0, true) : undefined;
    readPdfiumVectorPath(runtime, object, scratch, count, (x, y) => {
      const px = a * x + c * y + e, py = b * x + d * y + f;
      const box = displayBox(px, py, px, py, crop, rotation);
      return [box[0], box[1]];
    }, limit, { ...paint, width: strokeWidth }, vectorPrimitives, arrowheads, collectRules ? shapes : undefined);
  }
  const stack: { holder: Ptr; isPage: boolean; matrix: Matrix; clip: PdfiumClip; unconditional: boolean }[] =
    [{ holder: page, isPage: true, matrix: identity, clip: { rectangular: true }, unconditional: true }];
  while (stack.length) {
    const { holder, isPage, matrix, clip, unconditional } = stack.pop()!;
    const formText = !isPage && collectRules && unconditional && clip.rectangular ? [] as Ptr[] : undefined;
    const firstImage = imageObjects.length;
    const count = isPage ? api.FPDFPage_CountObjects(holder) : api.FPDFFormObj_CountObjects(holder);
    budget(count);
    for (let index = 0; index < count; index++) {
      const object = isPage ? api.FPDFPage_GetObject(holder, index) : api.FPDFFormObj_GetObject(holder, index);
      const type = api.FPDFPageObj_GetType(object);
      const relevant = type === textObject || type === formObject;
      const raster = type === imageObject && visitor?.needsRasterBounds;
      const axisAligned = matrix[1] === 0 && matrix[2] === 0 && matrix[0] !== 0 && matrix[3] !== 0;
      const vectorPath = unconditional && type === pathObject && clip.rectangular;
      const rulesPath = vectorPath && collectRules && axisAligned;
      const scaleX = Math.abs(matrix[0]), scaleY = Math.abs(matrix[3]);
      const rule = rulesPath && rules.length <= 4096 ? pdfiumFilledRule(runtime, object, scratch, scaleX, scaleY) : undefined;
      const strokedRule = rulesPath && !rule && strokedHorizontalRules.length <= 2048
        ? pdfiumStrokedHorizontalRule(runtime, object, scratch, scaleX, scaleY) : undefined;
      const frame = rulesPath && frames.length <= 128
        ? pdfiumStrokedFrame(runtime, object, scratch, pageBox[2] * 0.12 / Math.abs(matrix[0]), pageBox[3] * 0.12 / Math.abs(matrix[3])) : undefined;
      const needsClip = relevant || visitor?.needsBounds || raster || type === imageObject || vectorPath;
      const trackRaster = raster || type === formObject && visitor?.needsRasterBounds;
      const bounds = needsClip || rule || strokedRule || frame ? objectClip(object, matrix, clip, !relevant && !visitor?.needsBounds, trackRaster) : clip;
      const limit = bounds.box ? intersection(pageBox, bounds.box) : pageBox;
      if (vectorPath && !rule && bounds.rectangular) collectVectorPath(object, matrix, limit);
      if (type === imageObject && imageObjects.length < maxImages) {
        const rawBox = api.FPDFPageObj_GetIsActive(object, scratch) && runtime.view(scratch, 4).getInt32(0, true)
          && displayObjectBounds(object, matrix);
        if (rawBox) {
          const clipped = intersection(rawBox, limit);
          if (clipped.every(Number.isFinite) && clipped[0] < clipped[2] && clipped[1] < clipped[3]) {
            let pixelWidth = 0, pixelHeight = 0;
            if (api.FPDFImageObj_GetImagePixelSize(object, scratch, addPointer(scratch, 4))) {
              pixelWidth = runtime.view(scratch, 8).getUint32(0, true);
              pixelHeight = runtime.view(scratch, 8).getUint32(4, true);
            }
            imageObjects.push({ bbox: clipped, pixelWidth, pixelHeight });
            onImage?.(object, imageObjects.length);
          }
        }
      }
      if (frame && bounds.rectangular) {
        const visible = displayAxisAlignedBox(frame, matrix);
        if (visible[0] >= limit[0] && visible[1] >= limit[1] && visible[2] <= limit[2] && visible[3] <= limit[3]) frames.push(visible);
      }
      const imageMatrix = raster && bounds.rasterPaths !== null && api.FPDFPageObj_GetIsActive(object, scratch)
        && runtime.view(scratch, 4).getInt32(0, true) && objectTransform(runtime, object, scratch, matrix);
      visitor?.object(holder, index, object, type, visitor.needsBounds && fullyVisible(object, matrix, bounds) &&
        (type !== pathObject || pathPaints(object)), imageMatrix
        ? { matrix: imageMatrix, clip: limit, paths: bounds.rasterPaths ?? [], crop, rotation } : undefined);
      if (type === textObject) {
        if (bounds.box) clips.set(object, bounds);
        if (bounds.rectangular) formText?.push(object);
      } else if (type === formObject) {
        const next = objectTransform(runtime, object, scratch, matrix);
        if (next) stack.push({ holder: object, isPage: false, matrix: next, clip: bounds,
          unconditional: unconditional && !!api.FPDFPageObj_GetIsActive(object, scratch) && !!runtime.view(scratch, 4).getInt32(0, true)
            && unconditionalPath(runtime, object, scratch) });
      } else if (bounds.rectangular && (rule || strokedRule)) {
        const visible = displayAxisAlignedBox((rule || strokedRule)!, matrix);
        const clipped = intersection(visible, limit);
        if (clipped[0] < clipped[2] && clipped[1] < clipped[3]) {
          const width = clipped[2] - clipped[0], height = clipped[3] - clipped[1];
          if (visible[2] - visible[0] < 6 && visible[3] - visible[1] < 6) {
            if (width >= 5 * height && shortBars.length <= 2048) shortBars.push(clipped);
          } else (rule ? rules : strokedHorizontalRules).push(clipped);
        }
      }
    }
    // A composite illustration can be a single Form XObject. Keep its own
    // text objects separate from surrounding prose, captions and page headers.
    if (formText && formText.length >= 2 && imageObjects.length >= firstImage + 2) {
      const images = imageObjects.slice(firstImage).filter(image => image.pixelWidth >= 120 && image.pixelHeight >= 80);
      if (images.length < 2) continue;
      const frame = images.map(image => image.bbox).reduce(unionVectorBoxes);
      for (const object of formText) figureObjects.set(object, frame);
    }
  }
  return {
    clips, figureObjects, shortBars: shortBars.length <= 2048 ? shortBars : [],
    rules: rules.length <= 4096 ? rules : [],
    strokedHorizontalRules: strokedHorizontalRules.length <= 2048 ? strokedHorizontalRules : [],
    frames: frames.length <= 128 ? frames : [],
    imageObjects, shapes,
    vectorPrimitives,
    smallContours,
    arrowheads,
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
