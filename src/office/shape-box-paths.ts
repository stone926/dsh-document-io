import { arrowRelation, type ShapeGraph, type ShapeNode, type ShapeConnector, type ShapeEdge } from './shape-graph.js';
import { dashed, unboundLines } from './shape-connections.js';
import { bands, labelRows, midX, midY, placed, type Placed } from './shape-layout.js';

const rect = (n: ShapeNode) => n.geometry === 'rect' && !n.text && !n.figure && !n.range && !n.overlay && !n.title && !n.hidden;
const w = (n: Placed) => n.box[2] - n.box[0];
const h = (n: Placed) => n.box[3] - n.box[1];
const same = (a: Placed, b: Placed) => a.fill === b.fill && a.border === b.border
  && Math.abs(w(a) - w(b)) < .1 * w(a) && Math.abs(h(a) - h(b)) < .1 * h(a);

// Read only non-branching paths of explicit arrows. A missing end can be
// printed but cannot be used to join paths, even if their tips coincide.
function arrows(graph: ShapeGraph, keys: Map<number, string>, width: number, colors: boolean) {
  const { edges, unresolved } = graph;
  const partial = unresolved.filter(e => e.start || e.end);
  const stroke = edges[0]?.stroke;
  if (edges.length < 3 || edges.some(e => e.inferred || e.inferredLabel || e.labelShape !== undefined)) return;
  const next = new Map<number, number | undefined>(), incoming = new Map<number, number | undefined>();
  const links: (ShapeConnector | ShapeEdge)[] = [...edges, ...partial];
  for (const edge of links) {
    if (edge.hidden || edge.label || dashed(edge) || edge.stroke !== stroke
      || [edge.head, edge.tail].some(end => end === 'diamond' || end === 'oval')) return;
    const full = 'fromShape' in edge;
    const relation = full ? edge.relation : arrowRelation(edge.head, edge.tail);
    if (relation !== '->' && relation !== '<-' || !full && edge.start && edge.end) return;
    const a = full ? edge.fromShape : edge.start?.id, b = full ? edge.toShape : edge.end?.id;
    const [from, to] = relation === '->' ? [a, b] : [b, a];
    if (from !== undefined) {
      if (next.has(from) || !keys.has(from)) return;
      next.set(from, to);
    }
    if (to !== undefined) {
      if (incoming.has(to) || !keys.has(to)) return;
      incoming.set(to, from);
    }
  }
  const lines = ['[' + ['Arrows', stroke, partial.length && '? = unknown endpoint'].filter(Boolean).join(' · ') + ']'];
  const visited = new Set<number>();
  for (const [id, key] of keys) {
    if (incoming.get(id) !== undefined) continue;
    const path = incoming.has(id) ? ['?', key] : [key];
    visited.add(id);
    let cursor = id;
    while (next.has(cursor)) {
      const end = next.get(cursor);
      if (end === undefined) { path.push('?'); break; }
      if (visited.has(end)) return;
      visited.add(end);
      path.push(keys.get(end)!);
      cursor = end;
    }
    if (path.length < 2) return;
    lines.push(path.join(' → '));
  }
  if (visited.size !== keys.size) return;
  return lines.concat(unboundLines(unresolved.filter(e => !e.start && !e.end), width, colors));
}

// A second row of touching blocks can be part of the same illustration.
// Include it only with two aligned headings immediately above the two areas.
function comparison(members: Placed[], other: Placed[]) {
  const first = members[0]!, height = h(first), width = w(first);
  if (!first.fill && !first.border) return;
  const row = other.filter(n => rect(n) && same(first, n)).sort((a, b) => midX(a) - midX(b));
  if (row.length < 3 || row.length > 64 || row.some((n, i) => Math.abs(midY(n) - midY(row[0]!)) > height * .08
    || i && Math.abs(n.box[0] - row[i - 1]!.box[2]) > width * .05)) return;
  const top = Math.min(...members.map(n => n.box[1]));
  if (top - row[0]!.box[3] < height || top - row[0]!.box[3] > height * 4) return;
  const headings: Placed[] = [];
  for (const area of [row, members]) {
    const left = Math.min(...area.map(n => n.box[0])), y = Math.min(...area.map(n => n.box[1]));
    const hits = other.filter(n => !n.title && !n.hidden && !n.overlay && !n.range && !n.figure
      && n.text && /^[\p{L}\d][\p{L}\d ()（）-]{0,45}[:：]$/u.test(n.text)
      && n.box[3] <= y && y - n.box[3] <= height
      && left - n.box[0] <= width * 3 && n.box[0] <= left + width * .3);
    if (hits.length !== 1) return;
    headings.push(hits[0]!);
  }
  if (Math.abs(headings[0]!.box[0] - headings[1]!.box[0]) > width * .25) return;
  if (other.some(n => (n.text || n.figure) && !n.hidden && midY(n) >= row[0]!.box[1] && midY(n) <= row[0]!.box[3]
    && midX(n) >= row[0]!.box[0] && midX(n) <= row.at(-1)!.box[2])) return;
  return { headings, count: row.length };
}

export function boxPaths(graph: ShapeGraph, members: ShapeNode[], other: ShapeNode[], width: number, colors: boolean) {
  if (members.length < 6 || members.length > 32 || graph.nodes.length > 256 || graph.unresolved.length > 64
    || new Set(graph.nodes.map(n => n.id)).size !== graph.nodes.length
    || !members.every(placed) || !members.every(rect)) return;
  const first = members[0]!;
  if (members.some((n, i) => !same(first, n) || members.slice(0, i).some(m =>
    Math.abs(midX(n) - midX(m)) < (w(n) + w(m)) * .48 && Math.abs(midY(n) - midY(m)) < (h(n) + h(m)) * .48))) return;
  const keys = new Map<number, string>();
  const rows = bands(members.map(n => ({ x: midX(n), y: midY(n), id: n.id })), h(first) / 3);
  const body = labelRows(rows.map(row => row.map(({ x, y, id }) => {
    const key = 'n' + (keys.size + 1);
    keys.set(id, key);
    return { x, y, text: '[' + key + ']' };
  })), width);
  if (!body) return;
  const paths = arrows(graph, keys, width, colors);
  if (!paths) return;
  const pair = comparison(members, other.filter(placed));
  const blocks = (first.fill ? first.fill + ' ' : '') + 'rectangles';
  const headers = pair
    ? [pair.headings[0]!.text + ' [' + pair.count + ' adjacent ' + blocks + ']',
      pair.headings[1]!.text + ' [' + members.length + ' ' + blocks + ']']
    : ['[Node layout · ' + members.length + ' ' + blocks + ']'];
  const lines = [...headers, '```text', ...body, '```', ...paths];
  if (lines.some(line => line.length > width)) return;
  return { keys, lines, loose: pair?.headings ?? [], paths: true };
}
