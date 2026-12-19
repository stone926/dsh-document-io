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

// Identity belongs to a drawing scope. Never resolve repeated IDs by last writer.
export function shapeGraph(nodes: ShapeNode[], connectors: ShapeConnector[]): ShapeGraph {
  const unique = new Map<number, ShapeNode | null>();
  for (const node of nodes) unique.set(node.id, unique.has(node.id) ? null : node);
  const edges: ShapeEdge[] = [], unresolved: ShapeConnector[] = [];
  for (const connector of connectors) {
    const from = connector.start && unique.get(connector.start.id);
    const to = connector.end && unique.get(connector.end.id);
    if (!from || !to) { unresolved.push(connector); continue; }
    edges.push({ ...connector, fromShape: from.id, toShape: to.id, from: from.text || '#' + from.id,
      to: to.text || '#' + to.id, relation: arrowRelation(connector.head, connector.tail) });
  }
  return { nodes, edges, unresolved };
}

export function relationLines(graph: ShapeGraph): string[] {
  const lines = ['[nodes]'];
  for (const node of graph.nodes) {
    const info = [node.geometry, node.group && 'group #' + node.group, node.range, node.text && JSON.stringify(node.text)];
    lines.push('#' + node.id + ' ' + info.filter(Boolean).join(' '));
  }
  for (const inferred of [false, true]) {
    const edges = graph.edges.filter(edge => !!edge.inferred === inferred);
    if (!edges.length) continue;
    lines.push(inferred ? '[inferred connections · verify visually]' : '[explicit connections]');
    for (const edge of edges) {
      const attrs = [edge.dash && edge.dash !== 'solid' && edge.dash,
        edge.label && (edge.inferredLabel ? 'inferred label ' : '') + JSON.stringify(edge.label)].filter(Boolean);
      lines.push(`#${edge.fromShape} ${edge.relation} #${edge.toShape}` + (attrs.length ? ' · ' + attrs.join(' · ') : ''));
    }
  }
  if (graph.unresolved.length) {
    lines.push('[unresolved connectors]');
    for (const { start, end, head, tail } of graph.unresolved) {
      lines.push(`#${start?.id ?? '?'} ${arrowRelation(head, tail)} #${end?.id ?? '?'}`);
    }
  }
  return lines;
}

export function graphSummary(graph: ShapeGraph): string {
  const endpoints = new Set(graph.edges.flatMap(edge => [edge.fromShape, edge.toShape]));
  const other = graph.nodes.filter(node => !endpoints.has(node.id) && node.text).length;
  const explicit = graph.edges.filter(edge => !edge.inferred).length;
  return [endpoints.size + ' connected nodes', explicit + ' explicit edges',
    graph.edges.length > explicit && (graph.edges.length - explicit) + ' inferred',
    other && other + ' unbound texts', graph.unresolved.length && graph.unresolved.length + ' unresolved'].filter(Boolean).join(' · ');
}
