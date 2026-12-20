import type { FencePair } from './pdfium-engine-compound.js';
import type { PdfiumBox } from './pdfium-engine-document.js';
import { isAxisAlignedRectangle } from './pdfium-engine-document.js';
import type { PdfiumPoint } from './pdfium-engine-vector.js';

export interface DiagramFrame {
  box: PdfiumBox;
  kind: 'rectangle' | 'rounded' | 'oval' | 'barrel';
  fill: boolean;
  stroke: boolean;
}
export interface DiagramLine { from: PdfiumPoint; to: PdfiumPoint; width?: number; blockArrow?: true; dashed?: true; white?: true }
export interface PdfPageShapes {
  frames: DiagramFrame[];
  lines: DiagramLine[];
  parentheses?: FencePair[];
  bars?: PdfiumBox[];
  overflow?: true;
}

const same = (a: number, b: number) => Math.abs(a - b) < .05;

// Read a filled, straight, seven-corner block arrow in any axial direction.
// The two shoulders and both sides of the shaft must be symmetric.
export function blockArrow(points: PdfiumPoint[], box: PdfiumBox): DiagramLine | undefined {
  if (points.length !== 7) return;
  for (const axis of [0, 1] as const) {
    const cross = axis === 0 ? 1 : 0;
    const mid = (box[cross] + box[cross + 2]!) / 2;
    for (let i = 0; i < 7; i++) {
      const tip = points[i]!;
      if (!same(tip[cross], mid) || !same(tip[axis], box[axis]) && !same(tip[axis], box[axis + 2]!)) continue;
      const at = (j: number) => points[(i + j + 7) % 7]!;
      const back = same(tip[axis], box[axis]) ? box[axis + 2]! : box[axis];
      const distance = (p: PdfiumPoint) => Math.abs(p[cross] - mid);
      if (Math.abs(back - tip[axis]) < 5 || distance(at(1)) < 2 || distance(at(2)) < .5
        || distance(at(1)) - distance(at(2)) < .5 || Math.abs(back - at(1)[axis]) < 1
        || Math.abs(tip[axis] - at(1)[axis]) < 1) continue;
      if (![1, 2, 3].every(k => same(at(k)[axis], at(-k)[axis]) && same(at(k)[cross] + at(-k)[cross], 2 * mid))
        || !same(at(3)[axis], back) || !same(at(2)[axis], at(1)[axis])
        || !same(at(2)[cross], at(3)[cross]) || (at(1)[cross] - mid) * (at(2)[cross] - mid) <= 0) continue;
      return { from: axis ? [mid, back] : [back, mid], to: tip, blockArrow: true };
    }
  }
}

function frameKind(points: PdfiumPoint[], curves: Set<PdfiumPoint>, box: PdfiumBox) {
  if (!curves.size && points.length === 4 && isAxisAlignedRectangle(points)) return 'rectangle';
  if (points.length === 6 && curves.size === 4) {
    const sides = points.filter(p => !curves.has(p)).map(p => {
      const i = points.indexOf(p), prev = points[(i + 5) % 6]!;
      if (!same(prev[0], p[0]) || Math.abs(prev[1] - p[1]) < (box[3] - box[1]) * .5) return;
      return p[0];
    });
    if (sides.some(x => x !== undefined && same(x, box[0])) && sides.some(x => x !== undefined && same(x, box[2]))) return 'barrel';
  }
  if (curves.size !== 4 || points.length !== 8 && points.length !== 4) return;
  const [l, t, r, b] = box;
  const sides = [0, 0, 0, 0];
  for (const [i, p] of points.entries()) {
    const side = [same(p[0], l), same(p[1], t), same(p[0], r), same(p[1], b)].indexOf(true);
    if (side < 0) return;
    sides[side] = sides[side]! + 1;
    if (!curves.has(p)) {
      const prior = points[(i + points.length - 1) % points.length]!;
      if (!curves.has(prior) || !same(prior[side % 2]!, p[side % 2]!)) return;
    }
  }
  if (sides.every(n => n === points.length / 4)) return points.length === 4 ? 'oval' : 'rounded';
}

export function collectShape(shapes: PdfPageShapes, points: PdfiumPoint[], curves: Set<PdfiumPoint>,
  box: PdfiumBox, ring: boolean, paint: { fill: boolean; stroke: boolean; dashed?: boolean; white?: boolean; width?: number }) {
  if (shapes.overflow) return;
  if (shapes.lines.length + shapes.frames.length >= 4096) { shapes.overflow = true; return; }
  const w = box[2] - box[0], h = box[3] - box[1];
  if (points.length === 2 && !curves.size && paint.stroke && (Math.hypot(w, h) >= 4 || w < .5 && h > 1)) {
    shapes.lines.push({ from: points[0]!, to: points[1]!, width: paint.width, ...(paint.dashed && { dashed: true }), ...(paint.white && { white: true }) });
  } else if (ring && paint.fill && !paint.stroke && !curves.size && h > 0 && h < 2.5 && w >= 5 * h
    && points.length <= 8 && (shapes.bars?.length ?? 0) < 256) {
    // A light-on-dark math rule may consist of several collinear legs.
    const corners = points.filter(([x, y], i) => {
      const a = points[(i + points.length - 1) % points.length]!, b = points[(i + 1) % points.length]!;
      return !(x === a[0] && x === b[0] && (y - a[1]) * (y - b[1]) < 0
        || y === a[1] && y === b[1] && (x - a[0]) * (x - b[0]) < 0);
    });
    if (isAxisAlignedRectangle(corners)) (shapes.bars ??= []).push(box);
  } else if (ring && w >= 4 && h >= 4) {
    const kind = frameKind(points, curves, box);
    if (kind) shapes.frames.push({ box, kind, fill: paint.fill, stroke: paint.stroke });
    else if (!curves.size && paint.fill) {
      const arrow = blockArrow(points, box);
      if (arrow) shapes.lines.push(arrow);
    }
  }
}
