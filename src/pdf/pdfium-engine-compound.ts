import type { PdfiumBox } from './pdfium-engine-document.js';
import type { PdfiumPoint } from './pdfium-engine-vector.js';
import type { DiagramLine, PdfPageShapes } from './pdfium-engine-shapes.js';

export interface Contour {
  points: PdfiumPoint[];
  curves: Set<PdfiumPoint>;
  box: PdfiumBox;
}

export type FencePair = [PdfiumBox, PdfiumBox];

// Two cubic arcs per quadrant form an outer and an inner bow. The
// straight caps are at the tips, well away from the middle of the arc.
function bow({ points, curves, box: [l, t, r, b] }: Contour, left: boolean) {
  const w = r - l, h = b - t;
  if (points.length !== 10 || curves.size !== 8 || h < 4 || h > 90 || w < .13 * h || w > .47 * h) return;
  const start = points.findIndex(p => p[1] === t);
  const at = (i: number) => points[(start + i + 10) % 10]!;
  const d = curves.has(at(1)) ? 1 : -1;
  const x = (i: number) => (left ? r - at(i * d)[0] : at(i * d)[0] - l) / w;
  const y = (i: number) => (at(i * d)[1] - t) / h;
  if (start < 0 || x(0) > .15 || x(4) > .15 || y(4) !== 1 || x(2) !== 1
    || x(7) < .48 || x(7) > .94 || Math.abs(y(2) - .5) > .04 || Math.abs(y(7) - .5) > .04
    || x(5) > .16 || x(9) > .16 || y(5) < .9 || y(9) > .1) return;
  for (let i = 0; i < 10; i++) {
    if (curves.has(at((d === 1 ? i : i - 1) * d)) !== (i !== 0 && i !== 5)) return;
    if (i > 0 && i < 5 && y(i) <= y(i - 1) || i >= 5 && y(i) >= y(i - 1)) return;
    if (Math.abs(x(i) - x((14 - i) % 10)) > .075 || Math.abs(y(i) + y((14 - i) % 10) - 1) > .05) return;
  }
  if (x(1) < .45 || x(1) > .96 || x(8) >= x(1) || x(8) <= .1 || x(8) >= x(7)
    || y(1) < .06 || y(1) > .42 || y(8) < y(1) - .05) return;
  return Array.from({ length: 10 }, (_, i) => [x(i), y(i)] as const);
}

export function parenthesisPair(a: Contour, b: Contour): FencePair | undefined {
  const [left, right] = a.box[0] < b.box[0] ? [a, b] : [b, a];
  const l = left.box, r = right.box, height = l[3] - l[1];
  const gap = r[0] - l[2];
  if (gap < .15 * height || gap > 18 * height || Math.abs(l[1] - r[1]) > .03 * height
    || Math.abs(l[3] - r[3]) > .03 * height || Math.abs(l[2] - l[0] - r[2] + r[0]) > .03 * height) return;
  const one = bow(left, true), two = bow(right, false);
  if (one && two && one.every(([x, y], i) => Math.abs(two[i]![0] - x) <= .07 && Math.abs(two[i]![1] - y) <= .05)) return [l, r];
}

// Resolve a triangle and a thin rectangular shaft in the same painted
// object. Test each candidate along its own axis, including diagonals.
export function compoundArrow(shaft: PdfiumPoint[], head: PdfiumPoint[]): DiagramLine | undefined {
  if (shaft.length !== 4 || head.length !== 3) return;
  for (const [i, tip] of head.entries()) {
    const a = head[(i + 1) % 3]!, b = head[(i + 2) % 3]!;
    const mid = [(a[0] + b[0]) / 2, (a[1] + b[1]) / 2] as const;
    const dx = tip[0] - mid[0], dy = tip[1] - mid[1];
    const len = Math.hypot(dx, dy), width = Math.hypot(a[0] - b[0], a[1] - b[1]);
    if (len < 2 || len > 32 || width < .35 * len || width > 2.2 * len) continue;
    const project = ([x, y]: PdfiumPoint) => [
      ((x - mid[0]) * dx + (y - mid[1]) * dy) / len, ((x - mid[0]) * dy - (y - mid[1]) * dx) / len,
    ] as const;
    if (Math.abs(project(a)[0]) > .05 * width) continue;
    const coordinates = shaft.map(project);
    const length = -Math.min(...coordinates.map(c => c[0]));
    const half = Math.max(...coordinates.map(c => Math.abs(c[1])));
    if (length < len || half < .15 || half > width * .35) continue;
    const tolerance = Math.min(.18, half * .24);
    const corners = coordinates.map(([along, across]) => {
      if (Math.abs(Math.abs(across) - half) > tolerance) return;
      if (Math.abs(along + length) <= tolerance) return across < 0 ? 0 : 1;
      if (along >= -tolerance && along <= len * .35) return across < 0 ? 3 : 2;
    });
    if (corners.some(c => c === undefined) || new Set(corners).size !== 4 ||
      corners.some((c, j) => Math.abs(c! - corners[(j + 1) % 4]!) === 2)) continue;
    return { from: [mid[0] - dx * length / len, mid[1] - dy * length / len], to: tip, blockArrow: true };
  }
}

export function compoundShape(shapes: PdfPageShapes, [a, b]: Contour[]) {
  if (!a || !b || shapes.overflow) return;
  if (a.curves.size && b.curves.size) {
    const pair = parenthesisPair(a, b);
    if (pair && (shapes.parentheses?.length ?? 0) < 128) (shapes.parentheses ??= []).push(pair);
  } else if (!a.curves.size && !b.curves.size) {
    const arrow = compoundArrow(a.points, b.points) ?? compoundArrow(b.points, a.points);
    if (arrow && shapes.lines.length < 4096) shapes.lines.push(arrow);
  }
}
