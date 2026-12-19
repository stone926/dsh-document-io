import { A, child, get, xmlInteger } from '../pptx/pptx-xml.js';
import type { XmlNode } from '../word/word-xml.js';

export interface ShapeEndpoint {
  id: number;
  site?: number;
}

export interface ShapeNode {
  id: number;
  sourceObject: string;
  geometry?: string;
  group?: number;
  text?: string;
  range?: string;
}

export interface ShapeConnector {
  sourceObject: string;
  start?: ShapeEndpoint;
  end?: ShapeEndpoint;
  head?: string;
  tail?: string;
  dash?: string;
  label?: string;
  group?: number;
}

export interface ShapeEdge extends ShapeConnector {
  fromShape: number;
  toShape: number;
  from: string;
  to: string;
  relation: '->' | '<-' | '<->' | '--';
  inferred?: true;
  inferredLabel?: true;
  labelShape?: number;
}

export interface ShapeGraph {
  nodes: ShapeNode[];
  edges: ShapeEdge[];
  unresolved: ShapeConnector[];
}

export function endpoint(id: string | undefined, index: string | undefined): ShapeEndpoint | undefined {
  const value = xmlInteger(id), site = xmlInteger(index);
  if (value === undefined || value <= 0 || value > 0xffffffff) return;
  return { id: value, ...(site !== undefined && site >= 0 && { site }) };
}

export function readConnector(sourceObject: string, binding: XmlNode | undefined, properties: XmlNode | undefined): ShapeConnector {
  const start = child(binding, A, 'stCxn'), end = child(binding, A, 'endCxn');
  const stroke = child(properties, A, 'ln');
  return {
    sourceObject,
    start: endpoint(get(start, 'id'), get(start, 'idx')),
    end: endpoint(get(end, 'id'), get(end, 'idx')),
    head: get(child(stroke, A, 'headEnd'), 'type'),
    tail: get(child(stroke, A, 'tailEnd'), 'type'),
    dash: get(child(stroke, A, 'prstDash'), 'val'),
  };
}

export function arrowRelation(head?: string, tail?: string): ShapeEdge['relation'] {
  const arrow = (type?: string) => type === 'triangle' || type === 'stealth' || type === 'arrow';
  return arrow(head) ? arrow(tail) ? '<->' : '<-' : arrow(tail) ? '->' : '--';
}

export function shapeReference(node: Pick<ShapeNode, 'text' | 'id'>) {
  // An edge can occur many times. Retain long text once in the node table.
  return node.text && node.text.length <= 60 ? node.text : '#' + node.id;
}

export function shapeGraph(nodes: ShapeNode[], connectors: ShapeConnector[]): ShapeGraph {
  const unique = new Map<number, ShapeNode | null>();
  for (const node of nodes) unique.set(node.id, unique.has(node.id) ? null : node);
  const edges: ShapeEdge[] = [], unresolved: ShapeConnector[] = [];
  for (const connector of connectors) {
    const from = connector.start && unique.get(connector.start.id);
    const to = connector.end && unique.get(connector.end.id);
    if (!from || !to) { unresolved.push(connector); continue; }
    edges.push({ ...connector, fromShape: from.id, toShape: to.id, from: shapeReference(from),
      to: shapeReference(to), relation: arrowRelation(connector.head, connector.tail) });
  }
  return { nodes, edges, unresolved };
}

function boundShapes(graph: ShapeGraph) {
  const endpoints = new Set<number>(), labels = new Set<number>();
  for (const edge of graph.edges) {
    endpoints.add(edge.fromShape);
    endpoints.add(edge.toShape);
    if (edge.labelShape) labels.add(edge.labelShape);
  }
  return { endpoints, labels };
}

export function relationLines(graph: ShapeGraph): string[] {
  const { endpoints, labels } = boundShapes(graph);
  const counts = new Map<number, number>(), keys = new Map<number, string>();
  for (const { id } of graph.nodes) counts.set(id, (counts.get(id) ?? 0) + 1);
  const lines = ['[nodes]'];
  for (const [n, node] of graph.nodes.entries()) {
    const duplicate = counts.get(node.id)! > 1;
    const local = duplicate || node.id > 99999 || node.id <= 0;
    const key = local ? 'N' + (n + 1) : '#' + node.id;
    if (!duplicate) keys.set(node.id, key);
    lines.push([key, local && node.id > 0 && '#' + node.id, duplicate && '(duplicate)',
      node.geometry, node.group && 'group #' + node.group, node.range,
      node.text && !endpoints.has(node.id) && !labels.has(node.id) && 'unbound',
      node.text && JSON.stringify(node.text)].filter(Boolean).join(' '));
  }
  const ref = (id?: number) => id === undefined ? '?' : keys.get(id)
    ?? ('#' + id + (counts.has(id) ? ' (ambiguous)' : ' (missing)'));
  const detail = (edge: ShapeConnector & { inferredLabel?: true; labelShape?: number }) => {
    const attrs = [edge.dash && edge.dash !== 'solid' && edge.dash,
      edge.label && (edge.inferredLabel ? 'inferred label ' : '')
        + (edge.labelShape ? ref(edge.labelShape) : JSON.stringify(edge.label))].filter(Boolean);
    return attrs.length ? ' · ' + attrs.join(' · ') : '';
  };
  for (const inferred of [false, true]) {
    const edges = graph.edges.filter(edge => !!edge.inferred === inferred);
    if (!edges.length) continue;
    lines.push(inferred ? '[inferred connections · verify visually]' : '[explicit connections]');
    for (const edge of edges) lines.push(`${ref(edge.fromShape)} ${edge.relation} ${ref(edge.toShape)}` + detail(edge));
  }
  if (graph.unresolved.length) {
    lines.push('[unresolved connectors]');
    for (const edge of graph.unresolved) {
      lines.push(`${ref(edge.start?.id)} ${arrowRelation(edge.head, edge.tail)} ${ref(edge.end?.id)}` + detail(edge));
    }
  }
  return lines;
}

export function graphSummary(graph: ShapeGraph): string {
  const { endpoints, labels } = boundShapes(graph);
  const other = graph.nodes.filter(node => !endpoints.has(node.id) && !labels.has(node.id) && node.text).length;
  const explicit = graph.edges.filter(edge => !edge.inferred).length;
  return [endpoints.size + ' connected nodes', explicit + ' explicit edges',
    graph.edges.length > explicit && (graph.edges.length - explicit) + ' inferred',
    labels.size && labels.size + ' inferred labels', other && other + ' unbound texts',
    graph.unresolved.length && graph.unresolved.length + ' unresolved'].filter(Boolean).join(' · ');
}
