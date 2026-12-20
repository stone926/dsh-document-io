import type { Ptr } from '@embedpdf/engine-runtime';
import type { PdfiumBox } from './pdfium-engine-document.js';
import { compoundShape, type Contour } from './pdfium-engine-compound.js';
import { collectShape, type PdfPageShapes } from './pdfium-engine-shapes.js';
import { unconditionalPath } from './pdfium-engine-rule.js';
import { addPointer, type PdfiumRuntime } from './pdfium-engine-runtime.js';

export type PdfiumPoint = [number, number];
export interface PdfiumVectorPrimitive {
  bbox: PdfiumBox;
  segments: number;
  obliqueSegments: number;
  detailedContour?: true;
}
export interface PdfiumArrowhead {
  tip: PdfiumPoint;
  direction: -1 | 1;
  bbox: PdfiumBox;
  joinX: number;
}

export function unionVectorBoxes(a: PdfiumBox, b: PdfiumBox): PdfiumBox {
  return [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[2], b[2]), Math.max(a[3], b[3])];
}

function pointBox([x, y]: PdfiumPoint): PdfiumBox {
  return [x, y, x, y];
}

function pointsBox(points: readonly PdfiumPoint[]): PdfiumBox {
  let box = pointBox(points[0]!);
  for (let i = 1; i < points.length; i++) box = unionVectorBoxes(box, pointBox(points[i]!));
  return box;
}

function closedArea(points: readonly PdfiumPoint[]): number {
  let area = 0;
  const [x, y] = points[0]!;
  for (let i = 1; i + 1 < points.length; i++) {
    const a = points[i]!, b = points[i + 1]!;
    area += (a[0] - x) * (b[1] - y) - (a[1] - y) * (b[0] - x);
  }
  return Math.abs(area) / 2;
}

export function paintsVectorPath(runtime: PdfiumRuntime, object: Ptr, scratch: Ptr) {
  const { api } = runtime;
  const next = addPointer(scratch, 4), blue = addPointer(scratch, 8), alpha = addPointer(scratch, 12);
  if (!api.FPDFPageObj_GetIsActive(object, scratch) || !runtime.view(scratch, 4).getInt32(0, true)
    || !api.FPDFPath_GetDrawMode(object, scratch, next)) return;
  const mode = runtime.view(scratch, 8);
  const fillMode = mode.getInt32(0, true) !== 0, strokeMode = mode.getInt32(4, true) !== 0;
  const fill = !!(fillMode && api.FPDFPageObj_GetFillColor(object, scratch, next, blue, alpha)
    && runtime.view(alpha, 4).getUint32(0, true) > 0);
  const stroke = !!(strokeMode && api.FPDFPageObj_GetStrokeColor(object, scratch, next, blue, alpha)
    && runtime.view(alpha, 4).getUint32(0, true) > 0);
  const white = !!stroke && [0, 4, 8].every(at => runtime.view(scratch, 16).getUint32(at, true) === 255);
  if ((!fill && !stroke) || !unconditionalPath(runtime, object, scratch)) return;
  const dashed = !!stroke && api.FPDFPageObj_GetDashCount(object) > 0;
  return { fill, stroke, white, dashed };
}

export function readPdfiumVectorPath(runtime: PdfiumRuntime, object: Ptr, scratch: Ptr, count: number,
  display: (x: number, y: number) => PdfiumPoint, limit: PdfiumBox, paint: { fill: boolean; stroke: boolean; dashed?: boolean; white?: boolean; width?: number },
  primitives: PdfiumVectorPrimitive[], heads: PdfiumArrowhead[], shapes?: PdfPageShapes) {
  const { api } = runtime;
  let points: PdfiumPoint[] = [], curve: PdfiumPoint[] = [];
  let subpaths = 0;
  const compound: Contour[] | undefined = shapes && paint.fill && !paint.stroke && count >= 7 && count <= 64 ? [] : undefined;
  let curveEndpoints = new Set<PdfiumPoint>();
  let oblique = 0, legs = 0, longStraightLegs = 0;
  let obliqueBox: PdfiumBox | undefined;
  const next = addPointer(scratch, 4);

  function leg(from: PdfiumPoint, to: PdfiumPoint, controls: PdfiumPoint[] = []) {
    const box = pointsBox([from, ...controls, to]);
    const width = box[2] - box[0], height = box[3] - box[1];
    if (width || height) legs++;
    const substantial = Math.hypot(width, height) >= 4;
    if (substantial && controls.length === 0) longStraightLegs++;
    if (substantial && Math.min(width, height) >= 0.7) {
      oblique++;
      obliqueBox = obliqueBox ? unionVectorBoxes(obliqueBox, box) : box;
    }
  }

  function finish(closed: boolean) {
    if (points.length < 2) return;
    const start = points[0]!, end = points.at(-1)!;
    const ring = closed || paint.fill || start[0] === end[0] && start[1] === end[1];
    if (ring) leg(end, start);
    if (start[0] === end[0] && start[1] === end[1]) {
      if (curveEndpoints.delete(end)) curveEndpoints.add(start);
      points.pop();
    }
    const bbox = pointsBox(points);
    const width = bbox[2] - bbox[0], height = bbox[3] - bbox[1];
    if (bbox[0] < limit[0] || bbox[1] < limit[1] || bbox[2] > limit[2] || bbox[3] > limit[3]
      || obliqueBox && (obliqueBox[0] < limit[0] || obliqueBox[1] < limit[1]
        || obliqueBox[2] > limit[2] || obliqueBox[3] > limit[3])) return;
    if (compound && subpaths <= 2 && ring) compound.push({ points, curves: curveEndpoints, box: bbox });
    if (shapes) collectShape(shapes, points, curveEndpoints, bbox, ring, paint);
    const hasArea = ring && oblique > 0 && width * height >= 36 && (curveEndpoints.size || closedArea(points) >= 36);
    if (hasArea) primitives.push({
      bbox: obliqueBox ? unionVectorBoxes(bbox, obliqueBox) : bbox, segments: legs, obliqueSegments: oblique,
      ...(width >= 20 && height >= 20 && legs >= 16 && longStraightLegs >= 6 && oblique >= 2 && { detailedContour: true }),
    });
    else if (obliqueBox) primitives.push({ bbox: obliqueBox, segments: oblique, obliqueSegments: oblique });

    if (width < 1.5 || width > 16 || height < 1.2 || height > 14) return;
    if (paint.fill && points.length >= 3 && points.length <= 8 && closedArea(points) >= 1) {
      for (const direction of [-1, 1] as const) {
        const extreme = points.filter(point => point[0] === bbox[direction === -1 ? 0 : 2]);
        if (extreme.length !== 1) continue;
        const tip = extreme[0]!, index = points.indexOf(tip);
        const previous = points[(index + points.length - 1) % points.length]!, next = points[(index + 1) % points.length]!;
        if (curveEndpoints.has(tip) || curveEndpoints.has(next)) continue;
        const arms = [previous, next];
        if (arms.every(([x]) => direction * (tip[0] - x) >= 1)
          && arms.some(([x, y]) => Math.abs(tip[1] - y) >= 0.1 * Math.abs(tip[0] - x))) {
          heads.push({ tip, direction, bbox, joinX: bbox[direction === -1 ? 2 : 0] });
        }
      }
    } else if (paint.stroke && !ring && curveEndpoints.size === 0 && (points.length === 2 || points.length === 3)) {
      for (const direction of [-1, 1] as const) {
        const tip = points.length === 3 ? points[1]! : points.find(([x]) => x === bbox[direction === -1 ? 0 : 2])!;
        const arms = points.filter(point => point !== tip);
        if (arms.every(([x, y]) => {
          const dx = direction * (tip[0] - x), dy = Math.abs(tip[1] - y);
          const length = Math.hypot(dx, dy);
          return dx > 0 && dy >= 0.21 * dx && dx >= 0.21 * dy && length >= 1.8 && length <= 14;
        }) && (arms.length === 1 || (arms[0]![1] - tip[1]) * (arms[1]![1] - tip[1]) < 0)) {
          heads.push({ tip, direction, bbox, joinX: tip[0] });
        }
      }
    }
  }

  for (let i = 0; i < count; i++) {
    const segment = api.FPDFPath_GetPathSegment(object, i);
    if (!segment || !api.FPDFPathSegment_GetPoint(segment, scratch, next)) return;
    const view = runtime.view(scratch, 8);
    const point = display(view.getFloat32(0, true), view.getFloat32(4, true));
    if (!point.every(Number.isFinite)) return;
    const type = api.FPDFPathSegment_GetType(segment);
    if (type === 2 && curve.length === 0) {
      finish(false);
      subpaths++;
      points = [point];
      oblique = legs = longStraightLegs = 0;
      curveEndpoints = new Set();
      obliqueBox = undefined;
    } else if (type === 1 && points.length) {
      curve.push(point);
      if (curve.length < 3) continue;
      leg(points.at(-1)!, point, curve.slice(0, 2));
      points.push(point);
      curveEndpoints.add(point);
      curve = [];
    } else if (type === 0 && points.length && curve.length === 0) {
      leg(points.at(-1)!, point);
      points.push(point);
    } else return;
    if (api.FPDFPathSegment_GetClose(segment)) {
      finish(true);
      points = [];
    }
  }
  finish(false);
  if (shapes && compound?.length === 2 && subpaths === 2 && !curve.length) compoundShape(shapes, compound);
}
