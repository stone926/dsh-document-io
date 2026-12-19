import type { PptxBox, PptxOverlayShape, PptxShapeTransform } from './pptx-types.js';

type Point = readonly [number, number];
interface Target { shapeId: number; text: string; box: PptxBox }
const MAX_BLOCK_ARROW_RAY_EMU = 540_000;

export const BLOCK_ARROW_SPEC: Readonly<Record<string, {
  axis: 'horizontal' | 'vertical';
  reversed?: boolean;
  relation: '->' | '<->';
}>> = {
  rightArrow: { axis: 'horizontal', relation: '->' },
  leftArrow: { axis: 'horizontal', reversed: true, relation: '->' },
  downArrow: { axis: 'vertical', relation: '->' },
  upArrow: { axis: 'vertical', reversed: true, relation: '->' },
  leftRightArrow: { axis: 'horizontal', relation: '<->' },
  upDownArrow: { axis: 'vertical', relation: '<->' },
};

export function pointToBoxDistance(x: number, y: number, box: PptxBox): number {
  const dx = x < box[0] ? box[0] - x : x > box[2] ? x - box[2] : 0;
  const dy = y < box[1] ? box[1] - y : y > box[3] ? y - box[3] : 0;
  return Math.hypot(dx, dy);
}

// The slide transform already includes the group's scales, flips and rotations.
export function connectorEndpoints(shape: PptxOverlayShape, { matrix, width, height }: PptxShapeTransform) {
  const [a, b, c, d, e, f] = matrix;
  const at = (x: number, y: number): Point => [a * x + c * y + e, b * x + d * y + f];
  const spec = BLOCK_ARROW_SPEC[shape.geometry];
  const vertical = spec?.axis === 'vertical', horizontal = spec?.axis === 'horizontal';
  const x = vertical ? width / 2 : 0, y = horizontal ? height / 2 : 0;
  const first = at(x, y), last = at(width - x, height - y);
  return {
    start: spec?.reversed ? last : first, end: spec?.reversed ? first : last,
    mid: at(width / 2, height / 2),
    crossWidth: vertical ? width * Math.hypot(a, b) : height * Math.hypot(c, d),
  };
}

function rayHitsExpandedBox(
  origin: readonly [number, number],
  dir: readonly [number, number],
  box: PptxBox,
  pad: number,
  maxDist: number,
): number | undefined {
  const minX = box[0] - pad, maxX = box[2] + pad;
  const minY = box[1] - pad, maxY = box[3] + pad;
  let tMin = -pad * 0.25;
  let tMax = maxDist;
  for (const [o, d, lo, hi] of [
    [origin[0], dir[0], minX, maxX],
    [origin[1], dir[1], minY, maxY],
  ] as const) {
    if (Math.abs(d) < 1e-9) {
      if (o < lo || o > hi) return undefined;
    } else {
      let t1 = (lo - o) / d;
      let t2 = (hi - o) / d;
      if (t1 > t2) [t1, t2] = [t2, t1];
      tMin = Math.max(tMin, t1);
      tMax = Math.min(tMax, t2);
      if (tMin > tMax) return undefined;
    }
  }
  return tMin >= -pad * 0.25 && tMin <= maxDist ? Math.max(0, tMin) : undefined;
}

export function nearest<T extends Target>(targets: readonly T[], tolerance: number, distance: (target: T) => number | undefined) {
  let best: T | undefined, first = Infinity, second = Infinity;
  for (const target of targets) {
    const value = distance(target);
    if (value === undefined || !Number.isFinite(value) || value > tolerance) continue;
    if (value < first) {
      second = first;
      first = value;
      best = target;
    } else if (value < second) second = value;
  }
  // A tie is different from no nearby box. Do not use a ray to break it.
  return best && second - first < tolerance * .25 ? null : best;
}

export function snapArrow(shape: PptxOverlayShape, transform: PptxShapeTransform, targets: readonly Target[], tolerance: number) {
  const { start, end, crossWidth } = connectorEndpoints(shape, transform);
  const block = BLOCK_ARROW_SPEC[shape.geometry];
  const dx = end[0] - start[0], dy = end[1] - start[1], length = Math.hypot(dx, dy);
  if (!length) return;
  function target(point: Point, sign: number) {
    const direct = nearest(targets, tolerance, ({ box }) => pointToBoxDistance(point[0], point[1], box));
    if (direct !== undefined || !block) return direct;
    const distance = Math.max(tolerance, Math.min(MAX_BLOCK_ARROW_RAY_EMU, length * .6));
    const pad = Math.max(Math.min(crossWidth * .5, 250_000), 120_000);
    const direction: Point = [sign * dx / length, sign * dy / length];
    return nearest(targets, distance, ({ box }) => rayHitsExpandedBox(point, direction, box, pad, distance));
  }
  const from = target(start, -1), to = target(end, 1);
  if (!from || !to || from.shapeId === to.shapeId) return;
  if (block?.relation === '->') {
    const x = to.box[0] + to.box[2] - from.box[0] - from.box[2];
    const y = to.box[1] + to.box[3] - from.box[1] - from.box[3];
    if (!(Math.hypot(x, y) > 0) || dx * x + dy * y < .7 * length * Math.hypot(x, y)) return;
  }
  return { from, to };
}
