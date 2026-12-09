import { A, DGM, R, descendants, get, qattr, xmlInteger } from './pptx-xml.js';
import type { XmlNode } from './word-xml.js';

const MAX_DIAGRAM_POINTS = 50_000;
const MAX_DIAGRAM_CONNECTIONS = 200_000;
const MAX_DIAGRAM_DEPTH = 64;

export interface OoxmlDiagramPoint {
  depth: number;
  text: string;
  ordinal: number;
}

interface PointSource {
  node: XmlNode;
  ordinal: number;
}

interface Connection {
  target: string;
  order: number;
}

function plainParagraphText(paragraph: XmlNode): string {
  const parts: string[] = [];
  for (const node of descendants(paragraph, A, 't')) {
    if (node.text) parts.push(node.text);
  }
  return parts.join('');
}

export function ooxmlDiagramRelationship(frame: XmlNode): string | undefined {
  const reference = descendants(frame, DGM, 'relIds').next().value;
  return qattr(reference, R, 'dm');
}

export function ooxmlDiagramOutline(
  root: XmlNode,
  formatParagraph: (paragraph: XmlNode) => string = plainParagraphText,
): { points: OoxmlDiagramPoint[]; truncated: boolean } {
  const points = new Map<string, PointSource>();
  let ordinal = 0, truncated = false;
  for (const point of descendants(root, DGM, 'pt')) {
    if (++ordinal > MAX_DIAGRAM_POINTS) { truncated = true; break; }
    const id = get(point, 'modelId');
    if (id && !points.has(id)) points.set(id, { node: point, ordinal });
  }
  const children = new Map<string, Connection[]>(), hasParent = new Set<string>();
  let connectionCount = 0;
  for (const connection of descendants(root, DGM, 'cxn')) {
    if ((get(connection, 'type') ?? 'parOf') !== 'parOf') continue;
    const source = get(connection, 'srcId'), target = get(connection, 'destId');
    if (!source || !target || !points.has(source) || !points.has(target)) continue;
    let links = children.get(source);
    if (!links) children.set(source, links = []);
    if (++connectionCount > MAX_DIAGRAM_CONNECTIONS) { truncated = true; break; }
    links.push({ order: xmlInteger(get(connection, 'srcOrd')) ?? 0, target });
    hasParent.add(target);
  }
  for (const links of children.values()) links.sort((a, b) => a.order - b.order);
  const outline: OoxmlDiagramPoint[] = [], visited = new Set<string>();
  const pointText = (point: XmlNode) =>
    Array.from(descendants(point, A, 'p'), paragraph => formatParagraph(paragraph).trim()).filter(Boolean).join(' ');
  const visit = (id: string, depth: number): void => {
    const pending = [{ id, depth }];
    while (pending.length) {
      const next = pending.pop()!;
      if (visited.has(next.id)) continue;
      visited.add(next.id);
      const point = points.get(next.id)!;
      const type = get(point.node, 'type') ?? 'node';
      const text = type === 'node' || type === 'asst' ? pointText(point.node) : '';
      if (text) outline.push({ depth: next.depth, text, ordinal: point.ordinal });
      const childDepth = text ? Math.min(next.depth + 1, MAX_DIAGRAM_DEPTH) : next.depth;
      const links = children.get(next.id) ?? [];
      for (let index = links.length - 1; index >= 0; index--) pending.push({ id: links[index]!.target, depth: childDepth });
    }
  };
  for (const id of points.keys()) if (!hasParent.has(id)) visit(id, 1);
  for (const id of points.keys()) visit(id, 1);
  return { points: outline, truncated };
}
