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

// A run of equally spaced oblique strokes beside a long straight line.
// Describe the pattern only, without interpreting it as a wall or floor.
export function hatching(items: DocPrimitive[], used: Set<DocPrimitive>) {
  const plain = items.filter(i => i.kind === 'line' && i.line && !i.line.dash && !i.line.start && !i.line.end && !used.has(i));
  const candidates = [];
  for (const vertical of [false, true]) {
    const base = plain.filter(({ bounds: [x, y, r, b] }) => vertical ? x === r && y !== b : y === b && x !== r);
    if (base.length !== 1) continue;
    const line = base[0]!, [x, y, r, b] = line.bounds;
    const from = vertical ? Math.min(y, b) : Math.min(x, r), length = vertical ? Math.abs(b - y) : Math.abs(r - x);
    const at = vertical ? x : y;
    const ticks: { item: DocPrimitive; a: number; dx: number; dy: number }[] = [];
    for (const item of plain) {
      if (item.line!.color !== line.line!.color || item.line!.width !== line.line!.width) continue;
      const [l, t, u, v] = item.bounds;
      let [a, c, d, e] = vertical ? [t, l, v, u] : [l, t, u, v];
      if (Math.abs(e - at) < Math.abs(c - at)) [a, c, d, e] = [d, e, a, c];
      const dx = d - a, dy = e - c;
      if (a >= from && a <= from + length && Math.abs(c - at) <= Math.abs(dy) * .12
        && Math.abs(dx) >= .25 * Math.abs(dy) && Math.abs(dy) >= .25 * Math.abs(dx)
        && Math.abs(dy) > item.line!.width && Math.hypot(dx, dy) < length / 4) ticks.push({ item, a, dx, dy });
    }
    if (ticks.length < 5) continue;
    ticks.sort((a, b) => a.a - b.a);
    const first = ticks[0]!, span = ticks.at(-1)!.a - first.a, step = span / (ticks.length - 1);
    if (span < length / 2 || ticks.some((tick, i) => Math.abs(tick.dx / first.dx - 1) > .08
      || Math.abs(tick.dy / first.dy - 1) > .08 || i && Math.abs((tick.a - ticks[i - 1]!.a) / step - 1) > .18)) continue;
    const side = vertical ? first.dy < 0 ? 'left of' : 'right of' : first.dy < 0 ? 'above' : 'below';
    const text = ticks.length + ' hatch marks ' + side + (vertical ? ' vertical line' : ' horizontal line');
    candidates.push({ text, line, ticks });
  }
  if (candidates.length !== 1) return;
  const { line, ticks, text } = candidates[0]!;
  used.add(line);
  for (const tick of ticks) used.add(tick.item);
  return text;
}

// A ruled plot may use its two arrows as the left and bottom borders.
// Require full spans, uniform spacing and the same major line interval
// on both axes. Short ticks and a separate trace stay outside the grid.
export function axisGrid(shapes: DocPrimitive[], axes: { horizontal: DocPrimitive; vertical: DocPrimitive }) {
  const [x] = axes.vertical.bounds, y = axes.horizontal.bounds[1];
  const tolerance = Math.max(axes.horizontal.line!.width, axes.vertical.line!.width) / 2;
  const candidates = shapes.filter(s => s.kind === 'line' && s.line && !s.line.start && !s.line.end);
  function comb(vertical: boolean) {
    const strokes = [];
    for (const item of candidates) {
      const [l, t, r, b] = item.bounds;
      if (vertical ? l !== r || l <= x : t !== b || t >= y) continue;
      const from = vertical ? y - Math.max(t, b) : Math.min(l, r) - x;
      const to = vertical ? y - Math.min(t, b) : Math.max(l, r) - x;
      if (Math.abs(from) > tolerance || to <= tolerance) continue;
      strokes.push({ item, at: vertical ? l - x : y - t, to });
    }
    if (strokes.length < 5) return;
    strokes.sort((a, b) => a.at - b.at);
    const span = strokes.at(-1)!.at, step = span / strokes.length;
    const major = 1 + strokes.findIndex(s => !s.item.line?.dash);
    if (!major || major > 10 || strokes.length % major
      || strokes.some((s, i) => Math.abs(s.at - (i + 1) * step) > step * .09 || !!s.item.line?.dash !== !!((i + 1) % major))) return;
    return { strokes, span, major };
  }
  const rows = comb(false), cols = comb(true);
  if (!rows || !cols || rows.major !== cols.major
    || rows.strokes.some(s => Math.abs(s.to - cols.span) > tolerance)
    || cols.strokes.some(s => Math.abs(s.to - rows.span) > tolerance)) return;
  const strokes = new Set(rows.strokes.concat(cols.strokes).map(s => s.item));
  const layout = rows.major > 1 ? ' · solid every ' + rows.major + ' divisions, dashed between' : '';
  return { strokes, text: `grid · ${rows.strokes.length} rows × ${cols.strokes.length} columns${layout}` };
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
  const end = path.at(-1)!;
  if (end[0] === 'Z') return;
  const direction = Math.sign((end[0] === 'C' ? end[5] : end[1]) - first[1]);
  if (!direction) return;
  const xs = [first[1]], ys = [first[2]];
  for (const cmd of path.slice(1)) {
    if (cmd[0] === 'C') {
      // Some paths end with a small round-off loop. Its controls stay
      // inside one stroke width and it ends at exactly its starting point.
      if (cmd === path.at(-1) && xs.length > 1 && cmd[5] === xs.at(-1) && cmd[6] === ys.at(-1)) {
        const size = Math.min(item.line?.width ?? 0, Math.abs(item.bounds[2] - item.bounds[0]) / 64);
        if (Math.hypot(cmd[1] - cmd[5], cmd[2] - cmd[6]) <= size
          && Math.hypot(cmd[3] - cmd[5], cmd[4] - cmd[6]) <= size) continue;
      }
      // In Bernstein form dx/dt is proportional to a(1−t)² + 2b(1−t)t
      // + ct². The inner controls may cross while the curve stays monotone.
      const a = direction * (cmd[1] - xs.at(-1)!), b = direction * (cmd[3] - cmd[1]), c = direction * (cmd[5] - cmd[3]);
      if (a < 0 || c < 0 || b < 0 && b * b > a * c) return;
      xs.push(cmd[5]);
      ys.push(...turns(ys.at(-1)!, cmd[2], cmd[4], cmd[6]), cmd[6]);
    } else if (cmd[0] === 'L') {
      xs.push(cmd[1]);
      ys.push(cmd[2]);
    } else return;
  }
  // An open path can be read left to right only when x is monotone.
  if (direction < 0) { xs.reverse(); ys.reverse(); }
  if (xs.some((x, i) => i > 0 && xs[i - 1]! > x)) return;
  return { xs, ys };
}

export function pathShape(item: DocPrimitive, horizontal?: OfficeBox) {
  const path = item.path!;
  const curve = path.some(command => command[0] === 'C');
  const kind = curve ? 'curve' : 'polyline';
  if (path.at(-1)?.[0] === 'Z') return { text: curve ? 'closed curve' : 'polygon' };
  const span = trace(item);
  if (!span) return { text: curve ? kind : kind + ' (' + (path.length - 1) + ' segments)' };
  const { xs, ys } = span;
  const motion = [ys[0]!];
  const threshold = Math.abs(item.bounds[3] - item.bounds[1]) / 100;
  for (const y of ys.slice(1)) {
    const last = motion.at(-1)!;
    if (Math.abs(y - last) <= threshold) continue;
    if (motion.length >= 2 && (last - motion.at(-2)!) * (y - last) > 0) motion.pop();
    motion.push(y);
  }
  if (motion.length < 2 || motion.length > 7) return { text: kind };
  const directions = motion.slice(1).map((y, i) => y < motion[i]! ? 'rises' : 'falls');
  let count = 0;
  const margin = item.line?.width ?? 0;
  if (horizontal && Math.min(horizontal[0], horizontal[2]) <= xs[0]! + margin / 2
    && Math.max(horizontal[0], horizontal[2]) >= xs.at(-1)! - margin / 2) {
    const base = horizontal[1];
    const signs = ys.map(y => Math.sign(y - base));
    // A terminal stroke touching the axis has no definite side.
    if (Math.abs(ys.at(-1)! - base) <= margin) signs.pop();
    if (Math.abs(ys[0]! - base) <= margin) signs.shift();
    if (signs.every(Boolean)) {
      count = signs.filter((s, i) => i && signs[i - 1] !== s).length;
    }
  }
  const crossings = count ? `, crosses horizontal arrow ${count === 1 ? 'once' : count + ' times'}` : '';
  const trend = directions.map(direction => direction === 'rises' ? '↗' : '↘').join('');
  const short = kind + ' ' + trend + (count ? ' · ' + count + (count === 1 ? ' crossing' : ' crossings') : '');
  return { text: kind + ' (left to right, overall ' + directions.join(', ') + crossings + ')', short };
}
