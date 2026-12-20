import type { DocPrimitive } from './doc-drawing-geometry.js';
import type { OfficeBox } from '../office/office-reading-order.js';

type Point = [number, number];
type Segment = [Point, Point];

interface Comb {
  horizontal: boolean;
  count: number;
  bounds: OfficeBox;
}

const close = (x: number, y: number) => Math.abs(x - y) < 1e-4;

// Some grids consist of separate strokes. Others are two paths, each
// folding back on itself at alternating ends of the grid.
function comb(strokes: Segment[], horizontal: boolean): Comb | undefined {
  if (strokes.length < 3) return;
  const along = horizontal ? 0 : 1, cross = 1 - along;
  const first = strokes[0]!;
  const start = Math.min(first[0][along], first[1][along]), end = Math.max(first[0][along], first[1][along]);
  const ticks: number[] = [];
  for (const [a, b] of strokes) {
    if (!close(a[cross]!, b[cross]!) || !close(Math.min(a[along], b[along]), start)
        || !close(Math.max(a[along], b[along]), end)) return;
    ticks.push(a[cross]!);
  }
  ticks.sort((a, b) => a - b);
  const low = ticks[0]!, high = ticks.at(-1)!, step = (high - low) / (ticks.length - 1);
  if (step <= 0 || start >= end || ticks.some((x, i) => Math.abs(low + i * step - x) > step * 0.03)) return;
  return { horizontal, count: ticks.length, bounds: horizontal ? [start, low, end, high] : [low, start, high, end] };
}

function folded(stroke: DocPrimitive): Comb | undefined {
  const path = stroke.path;
  if (!path || !stroke.line || stroke.line.dash || path.length < 6 || path.length % 2) return;
  const pairs: Segment[] = [];
  for (let i = 0; i < path.length; i += 2) {
    const a = path[i]!, b = path[i + 1]!;
    if (a[0] !== (i ? 'L' : 'M') || b[0] !== 'L') return;
    pairs.push([[a[1]!, a[2]!], [b[1], b[2]]]);
  }
  const horizontal = close(pairs[0]![0][1], pairs[0]![1][1]);
  const axis = horizontal ? 0 : 1;
  // The return segment must hug the outer edge.
  if (pairs.some(([a], i) => i > 0 && !close(a[axis], pairs[i - 1]![1][axis]))) return;
  return comb(pairs, horizontal);
}

export function gridStrokes(shapes: DocPrimitive[]) {
  const paths: DocPrimitive[] = [], horizontal: DocPrimitive[] = [], vertical: DocPrimitive[] = [];
  for (const item of shapes) {
    if (!item.line || item.line.dash || item.line.start || item.line.end) continue;
    const [x, y, x1, y1] = item.bounds;
    if (item.kind === 'path') paths.push(item);
    if (item.kind === 'line' && close(x, x1)) vertical.push(item);
    else if (item.kind === 'line' && close(y, y1)) horizontal.push(item);
  }
  const groups: { strokes: DocPrimitive[]; comb: Comb }[] = [];
  for (const item of paths) {
    const result = folded(item);
    if (result) groups.push({ strokes: [item], comb: result });
  }
  for (const strokes of [horizontal, vertical]) {
    const result = comb(strokes.map(({ bounds: [x, y, x1, y1] }) => [[x, y], [x1, y1]]), strokes === horizontal);
    if (result) groups.push({ strokes, comb: result });
  }
  if (groups.length !== 2 || groups[0]!.comb.horizontal === groups[1]!.comb.horizontal) return;
  const [h, v] = groups[0]!.comb.horizontal ? [groups[0]!, groups[1]!] : [groups[1]!, groups[0]!];
  const [l, t, r, b] = h.comb.bounds, [x, y, x1, y1] = v.comb.bounds;
  if (x < l - 1 || x1 > r + 1 || y > t + 1 || y1 < b - 1) return;
  return {
    strokes: new Set([...h.strokes, ...v.strokes]),
    text: `grid · ${h.comb.count} horizontal and ${v.comb.count} vertical strokes`,
  };
}

function ordinate(y0: number, a: number, b: number, y1: number, t: number) {
  const s = 1 - t;
  return s ** 3 * y0 + 3 * s ** 2 * t * a + 3 * s * t ** 2 * b + t ** 3 * y1;
}

// Turning points of a cubic Bézier, using roots of its y derivative.
// Endpoints alone miss peaks that fall inside a curve segment.
function turns(y: number, a: number, b: number, end: number) {
  const p = end - 3 * b + 3 * a - y, q = 2 * (b - 2 * a + y), r = a - y;
  const delta = q * q - 4 * p * r;
  if (delta <= 0) return [];
  const roots = Math.abs(p) < 1e-9 ? [-r / q] : [(-q - Math.sqrt(delta)) / (2 * p), (-q + Math.sqrt(delta)) / (2 * p)];
  return roots.filter(t => t > 0 && t < 1).sort((x, z) => x - z).map(t => ordinate(y, a, b, end, t));
}

function trace(item: DocPrimitive) {
  const path = item.path!, first = path[0];
  if (!first || first[0] !== 'M') return;
  const xs = [first[1]], ys = [first[2]];
  for (const cmd of path.slice(1)) {
    if (cmd[0] === 'C') {
      xs.push(cmd[1], cmd[3], cmd[5]);
      ys.push(...turns(ys.at(-1)!, cmd[2], cmd[4], cmd[6]), cmd[6]);
    } else if (cmd[0] === 'L') {
      xs.push(cmd[1]);
      ys.push(cmd[2]);
    } else return;
  }
  // An open path can be read left to right only when x is monotone.
  if (xs[0] === xs.at(-1)) return;
  if (xs[0]! > xs.at(-1)!) { xs.reverse(); ys.reverse(); }
  if (xs.some((x, i) => i > 0 && xs[i - 1]! > x)) return;
  return { xs, ys };
}

export function pathShape(item: DocPrimitive, horizontal?: OfficeBox) {
  const path = item.path!;
  const curve = path.some(command => command[0] === 'C');
  const kind = curve ? 'curve' : 'polyline';
  if (path.at(-1)?.[0] === 'Z') return curve ? 'closed curve' : 'polygon';
  const span = trace(item);
  if (!span) return curve ? kind : kind + ' (' + (path.length - 1) + ' segments)';
  const { xs, ys } = span;
  const motion = [ys[0]!];
  const threshold = Math.abs(item.bounds[3] - item.bounds[1]) / 100;
  for (const y of ys.slice(1)) {
    const last = motion.at(-1)!;
    if (Math.abs(y - last) <= threshold) continue;
    if (motion.length >= 2 && (last - motion.at(-2)!) * (y - last) > 0) motion.pop();
    motion.push(y);
  }
  if (motion.length < 2 || motion.length > 7) return kind;
  const directions = motion.slice(1).map((y, i) => y < motion[i]! ? 'rises' : 'falls');
  let crossings = '';
  if (horizontal && Math.min(horizontal[0], horizontal[2]) <= xs[0]! && Math.max(horizontal[0], horizontal[2]) >= xs.at(-1)!) {
    const base = horizontal[1];
    const signs = ys.map(y => Math.sign(y - base));
    if (signs.every(Boolean)) {
      const n = signs.filter((s, i) => i && signs[i - 1] !== s).length;
      if (n) crossings = `, crosses horizontal arrow ${n === 1 ? 'once' : n + ' times'}`;
    }
  }
  return kind + ' (left to right, overall ' + directions.join(', ') + crossings + ')';
}
