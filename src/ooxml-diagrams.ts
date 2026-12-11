import { DEFAULT_CONFIG, positiveConfigValue } from './config.js';
import { A, DGM, R, child, descendants, get, qattr, xmlInteger } from './pptx-xml.js';
import type { XmlNode } from './word-xml.js';

export type OoxmlDiagramLayoutKind = 'process' | 'cycle' | 'hierarchy' | 'matrix' | 'relationship' | 'pyramid' | 'list';

export interface OoxmlDiagramOptions {
  maxNodes?: number;
  maxConnections?: number;
  maxDepth?: number;
}

export interface OoxmlDiagramPoint {
  depth: number;
  text: string;
  ordinal: number;
  id?: string;
  parentId?: string;
  sibTransition?: string;
}

export interface OoxmlDiagramOutline {
  points: OoxmlDiagramPoint[];
  truncated: boolean;
  layoutKind?: OoxmlDiagramLayoutKind;
}

interface PointSource {
  node: XmlNode;
  ordinal: number;
}

interface Connection {
  target: string;
  order: number;
  sibTransId?: string;
  parTransId?: string;
}

function plainParagraphText(paragraph: XmlNode): string {
  const parts: string[] = [];
  for (const node of descendants(paragraph, A, 't')) {
    if (node.text) parts.push(node.text);
  }
  return parts.join('');
}

export function classifyDiagramLayout(layoutId: string | undefined): OoxmlDiagramLayoutKind | undefined {
  if (!layoutId) return undefined;
  const tail = layoutId.split('/').at(-1)?.toLowerCase() ?? layoutId.toLowerCase();
  if (/cycle|radial|gear/u.test(tail)) return 'cycle';
  if (/hierarchy|orgchart|tree|org/u.test(tail)) return 'hierarchy';
  if (/process|arrow|chevron|timeline|flow|equation|bending|step/u.test(tail)) return 'process';
  if (/matrix|grid/u.test(tail)) return 'matrix';
  if (/pyramid|funnel/u.test(tail)) return 'pyramid';
  if (/venn|balance|target|relationship|converging|diverging|counterbalance/u.test(tail)) return 'relationship';
  if (/list|block|bullet|picture/u.test(tail)) return 'list';
  return undefined;
}

function detectDiagramLayoutKind(root: XmlNode): OoxmlDiagramLayoutKind | undefined {
  for (const point of descendants(root, DGM, 'pt')) {
    if (get(point, 'type') !== 'doc') continue;
    const prSet = child(point, DGM, 'prSet');
    const kind = classifyDiagramLayout(get(prSet, 'loTypeId') ?? get(prSet, 'qsTypeId'));
    if (kind) return kind;
  }
  return undefined;
}

export function ooxmlDiagramRelationship(frame: XmlNode): string | undefined {
  const reference = descendants(frame, DGM, 'relIds').next().value;
  return qattr(reference, R, 'dm');
}

export function ooxmlDiagramOutline(
  root: XmlNode,
  formatParagraph: (paragraph: XmlNode) => string = plainParagraphText,
  options: OoxmlDiagramOptions = {},
): OoxmlDiagramOutline {
  const maxPoints = positiveConfigValue(options.maxNodes, DEFAULT_CONFIG.maxDiagramNodes);
  const maxConnections = positiveConfigValue(options.maxConnections, DEFAULT_CONFIG.maxDiagramConnections);
  const maxDepth = positiveConfigValue(options.maxDepth, DEFAULT_CONFIG.maxDiagramDepth);

  const layoutKind = detectDiagramLayoutKind(root);
  const points = new Map<string, PointSource>();
  let ordinal = 0, truncated = false;
  for (const point of descendants(root, DGM, 'pt')) {
    if (++ordinal > maxPoints) { truncated = true; break; }
    const id = get(point, 'modelId');
    if (id && !points.has(id)) points.set(id, { node: point, ordinal });
  }
  const childrenMap = new Map<string, Connection[]>(), hasParent = new Set<string>();
  let connectionCount = 0;
  for (const connection of descendants(root, DGM, 'cxn')) {
    if ((get(connection, 'type') ?? 'parOf') !== 'parOf') continue;
    const source = get(connection, 'srcId'), target = get(connection, 'destId');
    if (!source || !target || !points.has(source) || !points.has(target)) continue;
    let links = childrenMap.get(source);
    if (!links) childrenMap.set(source, links = []);
    if (++connectionCount > maxConnections) { truncated = true; break; }
    const sibTransId = get(connection, 'sibTransId');
    const parTransId = get(connection, 'parTransId');
    links.push({
      order: xmlInteger(get(connection, 'srcOrd')) ?? 0,
      target,
      ...(sibTransId ? { sibTransId } : {}),
      ...(parTransId ? { parTransId } : {}),
    });
    hasParent.add(target);
  }
  for (const links of childrenMap.values()) links.sort((a, b) => a.order - b.order);

  const pointText = (point: XmlNode) =>
    Array.from(descendants(point, A, 'p'), paragraph => formatParagraph(paragraph).trim()).filter(Boolean).join(' ');

  const textOfId = (id: string | undefined): string => {
    if (!id) return '';
    const src = points.get(id);
    return src ? pointText(src.node) : '';
  };

  const outline: OoxmlDiagramPoint[] = [], visited = new Set<string>();
  const visit = (rootId: string): void => {
    const pending: { id: string; depth: number; parentVisibleId?: string; sibTransition?: string }[] = [
      { id: rootId, depth: 1 },
    ];
    while (pending.length) {
      const next = pending.pop()!;
      if (visited.has(next.id)) continue;
      visited.add(next.id);
      const point = points.get(next.id)!;
      const type = get(point.node, 'type') ?? 'node';
      const text = type === 'node' || type === 'asst' ? pointText(point.node) : '';
      let currentParentId = next.parentVisibleId;
      if (text) {
        outline.push({
          depth: next.depth,
          text,
          ordinal: point.ordinal,
          id: next.id,
          ...(next.parentVisibleId ? { parentId: next.parentVisibleId } : {}),
          ...(next.sibTransition ? { sibTransition: next.sibTransition } : {}),
        });
        currentParentId = next.id;
      }
      const childDepth = text ? Math.min(next.depth + 1, maxDepth) : next.depth;
      const links = childrenMap.get(next.id) ?? [];
      for (let index = links.length - 1; index >= 0; index--) {
        const link = links[index]!;
        const transText = textOfId(link.sibTransId) || textOfId(link.parTransId) || undefined;
        pending.push({
          id: link.target,
          depth: childDepth,
          parentVisibleId: currentParentId,
          ...(transText ? { sibTransition: transText } : {}),
        });
      }
    }
  };
  for (const id of points.keys()) if (!hasParent.has(id)) visit(id);
  for (const id of points.keys()) visit(id);
  return { points: outline, truncated, ...(layoutKind ? { layoutKind } : {}) };
}
