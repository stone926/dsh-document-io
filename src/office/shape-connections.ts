import { counted, packed, quoted } from './shape-labels.js';
import { keyRanges } from './shape-legend.js';
import { arrowRelation, type ShapeConnector, type ShapeEdge } from './shape-graph.js';
import type { OfficeBox } from './office-reading-order.js';

export function lineDescription(bounds: OfficeBox, head?: string, tail?: string) {
  const relation = arrowRelation(head, tail);
  const ends = [head, tail].filter(t => t === 'oval' || t === 'diamond');
  const markers = ends.length ? ' (' + ends.join(' and ') + (ends.length === 1 ? ' end)' : ' ends)') : '';
  const [x, y, x1, y1] = bounds;
  const direction = relation === '<-' ? -1 : 1;
  const dx = (x1 - x) * direction, dy = (y1 - y) * direction;
  const sector = Math.round(Math.atan2(dy, dx) * 4 / Math.PI + 8) % 8;
  if (relation === '--' || dx === 0 && dy === 0) {
    return { text: (!dx && !dy ? 'point' : !dx ? 'vertical line' : !dy ? 'horizontal line' : 'slanted line') + markers };
  }
  const arrow = (relation === '<->' ? '↔⤡↕⤢' : '→↘↓↙←↖↑↗')[sector % (relation === '<->' ? 4 : 8)];
  return { text: 'arrow ' + arrow + markers, arrow, horizontal: !dy };
}

export function dashed(edge: ShapeConnector) { return !!edge.dash && edge.dash !== 'solid'; }
export function edgeLabel(edge: ShapeConnector & { inferredLabel?: true }) {
  return edge.label && (edge.inferredLabel ? 'inferred label: ' : '') + edge.label;
}
function attributes(edge: ShapeConnector, stroke?: string) {
  const label = edgeLabel(edge);
  return [edge.hidden && 'hidden', stroke, dashed(edge) && 'dashed', label && quoted(label)].filter(Boolean);
}

type Reference = (id?: number) => string;
const rowKey = (key: string) => /^r\d+c\d+$/u.test(key);
function targetNames(targets: string[]) {
  const compact = targets.length >= 4 && targets.length <= 256 && new Set(targets).size === targets.length
    && targets.every(rowKey);
  return compact ? keyRanges(targets) : counted(targets);
}

function appendLinks(lines: string[], edges: (ShapeConnector | ShapeEdge)[], ref: Reference, width: number, colors = false) {
  const groups = new Map<string, string[]>(), uncertain: string[] = [];
  for (const edge of edges) {
    const a = ref('fromShape' in edge ? edge.fromShape : edge.start?.id);
    const b = ref('toShape' in edge ? edge.toShape : edge.end?.id);
    const relation = 'relation' in edge ? edge.relation : arrowRelation(edge.head, edge.tail);
    const attrs = attributes(edge, colors ? edge.stroke : undefined);
    const prefix = (relation === '<-' ? b : a) + ' ' + (relation === '<-' ? '->' : relation)
      + (attrs.length ? ' [' + attrs.join(' · ') + ']' : '') + ' ';
    if (prefix.startsWith('?')) {
      uncertain.push(prefix + (relation === '<-' ? a : b));
      continue;
    }
    const list = groups.get(prefix) ?? [];
    list.push(relation === '<-' ? a : b);
    groups.set(prefix, list);
  }
  for (const [prefix, targets] of groups) packed(lines, prefix, targetNames(targets), width, ', ');
  for (const target of counted(uncertain)) lines.push(target);
}

// A set of parallel dashed spokes can be read from the common end.
// Only undirected lines can be reversed, and each target keeps its count.
function dashedSpokes(edges: ShapeEdge[], ref: Reference, width: number, colors: boolean) {
  if (edges.length < 4 || edges.some(e => e.relation !== '--' || e.label || e.hidden || e.inferred
    || e.head && e.head !== 'none' || e.tail && e.tail !== 'none' || e.fromShape === e.toShape)) return;
  const first = edges[0]!;
  const center = [first.fromShape, first.toShape].find(id => edges.every(e => e.fromShape === id || e.toShape === id));
  if (center === undefined || !rowKey(ref(center))) return;
  const batches = new Map<string, string[]>(), distinct = new Set<string>();
  for (const e of edges) {
    const peer = ref(e.fromShape === center ? e.toShape : e.fromShape);
    if (!rowKey(peer)) return;
    const style = colors && e.stroke || '';
    const list = batches.get(style) ?? [];
    list.push(peer);
    batches.set(style, list);
    distinct.add(peer);
  }
  if (distinct.size < 3 || colors && batches.has('')) return;
  const lines = ['[Dashed lines at ' + ref(center) + ']'];
  for (const [style, targets] of batches) packed(lines, style ? style + ' · ' : '', targetNames(targets), width, ', ');
  if (lines.every(line => line.length <= width)) return lines;
}

export const inferredHeading = 'inferred connections · verify visually';

export function connectedLines(lines: string[], edges: ShapeEdge[], ref: Reference, width: number, colors: boolean, heading = 'Connections') {
  const spokes = heading === 'Connections' && edges.length >= 4 ? dashedSpokes(edges.filter(dashed), ref, width, colors) : undefined;
  for (const inferred of [false, true]) {
    const byStyle = new Map<string, ShapeEdge[]>();
    for (const edge of edges) {
      if (!!edge.inferred !== inferred || spokes && dashed(edge)) continue;
      const style = colors && edge.stroke || '';
      const batch = byStyle.get(style) ?? [];
      batch.push(edge);
      byStyle.set(style, batch);
    }
    for (const [style, batch] of byStyle) {
      const title = inferred ? inferredHeading : heading;
      lines.push('[' + title + (style ? ' · ' + style : '') + ']');
      appendLinks(lines, batch, ref, width);
    }
    if (!inferred && spokes) lines.push(...spokes);
  }
}

export function strokeDescription(edge: ShapeConnector) {
  if (edge.segment) return lineDescription(edge.segment, edge.head, edge.tail).text;
  const relation = arrowRelation(edge.head, edge.tail);
  return relation === '--' ? 'line' : relation === '<->' ? 'two-way arrow' : 'arrow';
}

export function unboundLines(edges: ShapeConnector[], width: number, colors: boolean) {
  const parts = edges.map(edge => [...attributes(edge, colors ? edge.stroke : undefined), strokeDescription(edge)].join(' '));
  const lines: string[] = [];
  packed(lines, 'Unbound · ', counted(parts), width);
  return lines;
}

function singleEnded(lines: string[], edges: ShapeConnector[], ref: Reference, width: number, colors: boolean) {
  const groups = new Map<string, Map<string, { ids: Set<number>; count: number }>>();
  for (const edge of edges) {
    const id = edge.start?.id ?? edge.end?.id;
    if (!id || edge.start && edge.end) return false;
    const name = ref(id);
    if (name.startsWith('?')) return false;
    const arrow = arrowRelation(edge.head, edge.tail);
    const kind = arrow === '--' ? 'At' : arrow === '<->' ? 'Two-way at' : (arrow === '->') === !!edge.start ? 'From' : 'To';
    const key = [kind, ...attributes(edge, colors ? edge.stroke : undefined)].join(' · ');
    const group = groups.get(key) ?? new Map();
    const target = group.get(name) ?? { ids: new Set<number>(), count: 0 };
    target.ids.add(id);
    target.count++;
    group.set(name, target);
    groups.set(key, group);
  }
  lines.push('[unresolved connectors · one end known]');
  for (const [label, group] of groups) {
    const counts = Array.from(group, ([name, { ids, count }]) => name + (count > 1 ? ' ×' + count : '')
      + (ids.size > 1 ? ' (' + ids.size + ' nodes)' : ''));
    packed(lines, label + ' · ', counts, width, ', ');
  }
  return true;
}

export function partialLines(lines: string[], edges: ShapeConnector[], ref: Reference, width: number, colors: boolean) {
  const unbound: ShapeConnector[] = [], partial: ShapeConnector[] = [];
  for (const edge of edges) (edge.start || edge.end ? partial : unbound).push(edge);
  if (partial.length && (partial.length < 4 || !singleEnded(lines, partial, ref, width, colors))) {
    lines.push('[unresolved connectors · ? = unknown endpoint]');
    appendLinks(lines, partial, ref, width, colors);
  }
  lines.push(...unboundLines(unbound, width, colors));
}
