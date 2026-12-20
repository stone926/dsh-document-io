import { counted, packed, quoted } from './shape-labels.js';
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

function appendLinks(lines: string[], edges: (ShapeConnector | ShapeEdge)[], ref: (id?: number) => string, width: number, colors = false) {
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
  for (const [prefix, targets] of groups) packed(lines, prefix, counted(targets), width, ', ');
  for (const target of counted(uncertain)) lines.push(target);
}

export const inferredHeading = 'inferred connections · verify visually';

export function connectedLines(lines: string[], edges: ShapeEdge[], ref: (id?: number) => string, width: number, colors: boolean, heading = 'Connections') {
  for (const inferred of [false, true]) {
    const byStyle = new Map<string, ShapeEdge[]>();
    for (const edge of edges) {
      if (!!edge.inferred !== inferred) continue;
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

function singleEnded(lines: string[], edges: ShapeConnector[], ref: (id?: number) => string, width: number, colors: boolean) {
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

export function partialLines(lines: string[], edges: ShapeConnector[], ref: (id?: number) => string, width: number, colors: boolean) {
  const unbound: ShapeConnector[] = [], partial: ShapeConnector[] = [];
  for (const edge of edges) (edge.start || edge.end ? partial : unbound).push(edge);
  if (partial.length && (partial.length < 4 || !singleEnded(lines, partial, ref, width, colors))) {
    lines.push('[unresolved connectors · ? = unknown endpoint]');
    appendLinks(lines, partial, ref, width, colors);
  }
  lines.push(...unboundLines(unbound, width, colors));
}
