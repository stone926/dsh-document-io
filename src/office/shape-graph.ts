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
  box?: import('./office-reading-order.js').OfficeBox;
  hidden?: true;
  group?: number;
  text?: string;
  range?: string;
  title?: true;
  figure?: number;
  overlay?: string;
  fill?: string;
  border?: string;
}

export interface ShapeConnector {
  sourceObject: string;
  start?: ShapeEndpoint;
  end?: ShapeEndpoint;
  head?: string;
  tail?: string;
  dash?: string;
  stroke?: string;
  segment?: readonly [x1: number, y1: number, x2: number, y2: number];
  hidden?: true;
  label?: string;
  group?: number;
}

export interface ShapeEdge extends ShapeConnector {
  fromShape: number;
  toShape: number;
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

export function lineAttributes(line?: XmlNode, inherited?: XmlNode) {
  const value = (name: string, attr: string) => get(child(line, A, name) ?? child(inherited, A, name), attr);
  const dash = child(line, A, 'custDash') ? 'custom' : value('prstDash', 'val') ?? (child(inherited, A, 'custDash') && 'custom');
  return { head: value('headEnd', 'type'), tail: value('tailEnd', 'type'), dash };
}

export function readConnector(sourceObject: string, binding: XmlNode | undefined, properties: XmlNode | undefined,
  traits = lineAttributes(child(properties, A, 'ln'))): ShapeConnector {
  const start = child(binding, A, 'stCxn'), end = child(binding, A, 'endCxn');
  return {
    sourceObject,
    start: endpoint(get(start, 'id'), get(start, 'idx')),
    end: endpoint(get(end, 'id'), get(end, 'idx')),
    ...traits,
  };
}

export function arrowRelation(head?: string, tail?: string): ShapeEdge['relation'] {
  const arrow = (type?: string) => type === 'triangle' || type === 'stealth' || type === 'arrow';
  return arrow(head) ? arrow(tail) ? '<->' : '<-' : arrow(tail) ? '->' : '--';
}

export function shapeGraph(nodes: ShapeNode[], connectors: ShapeConnector[]): ShapeGraph {
  const unique = new Map<number, ShapeNode | null>();
  for (const node of nodes) unique.set(node.id, unique.has(node.id) ? null : node);
  const edges: ShapeEdge[] = [], unresolved: ShapeConnector[] = [];
  for (const connector of connectors) {
    const from = connector.start && unique.get(connector.start.id);
    const to = connector.end && unique.get(connector.end.id);
    if (!from || !to) { unresolved.push(connector); continue; }
    edges.push({ ...connector, fromShape: from.id, toShape: to.id, relation: arrowRelation(connector.head, connector.tail) });
  }
  return { nodes, edges, unresolved };
}
