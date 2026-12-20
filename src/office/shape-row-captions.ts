import type { ShapeGraph, ShapeNode } from './shape-graph.js';
import { quoted } from './shape-labels.js';
import { keyRanges } from './shape-legend.js';

type Placed = ShapeNode & { box: NonNullable<ShapeNode['box']> };
const placed = (n: ShapeNode): n is Placed => !!n.box && n.box[2] > n.box[0] && n.box[3] > n.box[1] && !n.hidden;
const midX = (n: Placed) => (n.box[0] + n.box[2]) / 2;
const midY = (n: Placed) => (n.box[1] + n.box[3]) / 2;
const ellipsis = (n: ShapeNode) => /^(?:…+|\.{3,}|⋯+)$/u.test(n.text?.trim() ?? '');

interface RowIndex {
  nodes: ShapeNode[];
  rows: number[][];
  keys: Map<number, string>;
  bound: (node: ShapeNode) => boolean;
}

// Describe captions above actual contiguous shape groups, in the same
// coordinate space as the adjacency list. A gap label has no endpoint.
export function captionedRows(graph: ShapeGraph, board: RowIndex, nearby: ShapeNode[], width: number) {
  const { nodes, rows, keys, bound } = board;
  if (rows.length !== 2 || keys.size !== nodes.length || graph.unresolved.length
    || new Set(graph.nodes.map(n => n.id)).size !== graph.nodes.length
    || graph.edges.some(e => e.inferred || e.hidden || e.labelShape !== undefined
      || !keys.has(e.fromShape) || !keys.has(e.toShape)) || !nodes.every(placed)) return;
  const top = rows[0]!.map(i => nodes[i]!), bottom = rows[1]!.map(i => nodes[i]!);
  if (top.length < 4 || bottom.length < 2 || top.some(n => n.text || !n.group)) return;
  const first = top[0]!, geometry = first.geometry;
  const name = geometry === 'ellipse' ? 'ellipses' : geometry === 'rect' ? 'rectangles' : undefined;
  const w = first.box[2] - first.box[0], h = first.box[3] - first.box[1];
  if (!name || nodes.some(n => n.overlay || n.figure || n.range || n.title || n.text && !ellipsis(n)
    || !n.text && (n.geometry !== geometry || Math.abs(n.box[2] - n.box[0] - w) > w * .15
      || Math.abs(n.box[3] - n.box[1] - h) > h * .15))) return;
  for (const row of [top, bottom]) {
    if (row.some((n, i) => Math.abs(midY(n) - midY(row[0]!)) > h * .25 || i && row[i - 1]!.box[2] > n.box[0])) return;
  }
  const upper = new Set(top.map(n => n.id));
  if (graph.edges.some(e => upper.has(e.fromShape) === upper.has(e.toShape))) return;
  const groups = new Map<number, Placed[]>();
  for (const [i, n] of top.entries()) {
    const list = groups.get(n.group!) ?? [];
    if (list.length && list.at(-1) !== top[i - 1]) return;
    list.push(n);
    groups.set(n.group!, list);
  }
  if (groups.size < 2 || groups.size > 12 || bottom.some(n => n.group && groups.has(n.group))) return;
  const free = nearby.filter(placed).filter(n => n.text && !n.title && !n.range && !n.figure && !n.overlay && !n.text.includes('`'));
  const captions = free.filter(n => !ellipsis(n) && n.box[3] <= first.box[1] + .15 * h && n.box[3] >= first.box[1] - h);
  if (captions.length !== groups.size || !captions[0]?.group || captions.some(n => n.group !== captions[0]!.group)) return;
  if (nodes.some(n => n.group === captions[0]!.group)) return;
  const ordered = captions.slice().sort((a, b) => midX(a) - midX(b));
  if (ordered.some((n, i) => i && n.box[0] < ordered[i - 1]!.box[2])) return;
  const loose: ShapeNode[] = [], lines = ['[Top row · ' + name + ' · labels above]'];
  const key = (n: ShapeNode) => keys.get(n.id)!;
  const ranges = (list: ShapeNode[]) => keyRanges(list.map(key)).join(', ');
  let prev: Placed | undefined;
  for (const members of groups.values()) {
    const a = members[0]!, z = members.at(-1)!;
    const above = captions.filter(label => midX(label) >= a.box[0] && midX(label) <= z.box[2]);
    if (above.length !== 1) return;
    if (prev) {
      const sep = free.filter(n => ellipsis(n) && Math.abs(midY(n) - midY(first)) < h * .3
        && n.box[0] >= prev!.box[2] && n.box[2] <= a.box[0]);
      if (sep.length > 1) return;
      if (sep.length) { lines.push(sep[0]!.text!); loose.push(sep[0]!); }
    }
    const omitted = members.filter(n => !bound(n));
    lines.push(ranges(members) + ' · ' + above[0]!.text! + (omitted.length ? ' · unconnected ' + ranges(omitted) : ''));
    loose.push(above[0]!);
    prev = z;
  }
  const last = bottom.at(-1)!;
  const description = ['[Bottom row]'];
  const anonymous = bottom.filter(n => !n.text);
  if (anonymous.length) description.push(ranges(anonymous) + ' ' + name);
  for (const item of bottom) if (item.text) description.push(key(item) + ' ' + quoted(item.text));
  const detached = bottom.filter(n => !bound(n));
  if (detached.length) description.push('unconnected ' + ranges(detached));
  const side = free.filter(n => n.box[0] >= last.box[2] && n.box[0] - last.box[2] <= w * 1.5
    && Math.abs(midY(n) - midY(last)) < .35 * h && n.group === captions[0]!.group);
  if (side.length === 1) { loose.push(side[0]!); description.push('right ' + quoted(side[0]!.text!)); }
  lines.push(description.join(' · '));
  if (lines.some(line => line.length > width)) return;
  return { keys, lines, loose };
}
