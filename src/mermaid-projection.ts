import type { OoxmlDiagramOutline } from './office/ooxml-diagrams.js';

export interface MermaidProjectionLimits {
  mermaidMaxNodes?: number;
  mermaidMaxEdges?: number;
  mermaidMaxNodeChars?: number;
}

export interface ExplicitGraphEdge {
  fromId: string;
  toId: string;
  fromText: string;
  toText: string;
  relation: '->' | '<-' | '<->' | '--';
  label?: string;
}

function resolveMermaidLimits(limits: MermaidProjectionLimits = {}) {
  return {
    maxNodes: limits.mermaidMaxNodes ?? Number.MAX_SAFE_INTEGER,
    maxEdges: limits.mermaidMaxEdges ?? Number.MAX_SAFE_INTEGER,
    maxNodeChars: limits.mermaidMaxNodeChars ?? Number.MAX_SAFE_INTEGER,
  };
}

function cleanMermaidLabel(text: string): string {
  return text
    .replace(/[\r\n\t]+/gu, ' ')
    .replace(/\s+/gu, ' ')
    .replaceAll('"', "'")
    .trim();
}

function quoteMermaid(text: string): string {
  return `"${cleanMermaidLabel(text)}"`;
}

function mermaidFence(bodyLines: readonly string[]): string {
  let maxRun = 0;
  for (const line of bodyLines) {
    for (const match of line.matchAll(/`+/gu)) {
      if (match[0].length > maxRun) maxRun = match[0].length;
    }
  }
  return '`'.repeat(Math.max(3, maxRun + 1));
}

function mermaidArrow(relation: '->' | '<->' | '--', label?: string): string {
  const clean = label ? cleanMermaidLabel(label) : '';
  if (relation === '<->') return clean ? `<-->|${quoteMermaid(clean)}|` : '<-->';
  if (relation === '--') return clean ? `---|${quoteMermaid(clean)}|` : '---';
  return clean ? `-->|${quoteMermaid(clean)}|` : '-->';
}

export function renderDiagramMermaid(
  diagram: OoxmlDiagramOutline,
  limits?: MermaidProjectionLimits,
): string[] | undefined {
  const { maxNodes, maxEdges, maxNodeChars } = resolveMermaidLimits(limits);
  if (maxNodes <= 0 || maxEdges <= 0 || diagram.truncated) return undefined;
  const kind = diagram.layoutKind;
  if (kind !== 'process' && kind !== 'cycle') return undefined;
  // A Mermaid edge here conveys layout sequence, never a business dependency.
  if (diagram.points.some(point => point.assistant || point.parentTransition || point.parentId || point.hasImage)) return undefined;
  const points = diagram.points;
  if (points.length < 2 || points.length > maxNodes) return undefined;
  for (const point of points) {
    if (Array.from(cleanMermaidLabel(point.text)).length > maxNodeChars) return undefined;
  }

  const count = kind === 'cycle' ? points.length : points.length - 1;
  if (count > maxEdges || points.some(point => point.depth !== 1)) return;
  return renderConnectionsMermaid(points.slice(0, count).map((point, i) => {
    const j = (i + 1) % points.length, next = points[j]!;
    return { fromId: String(i), toId: String(j), fromText: point.text, toText: next.text,
      relation: '->', label: next.sibTransition };
  }), limits);
}

export function renderConnectionsMermaid(
  edges: readonly ExplicitGraphEdge[],
  limits?: MermaidProjectionLimits,
): string[] | undefined {
  const { maxNodes, maxEdges, maxNodeChars } = resolveMermaidLimits(limits);
  if (maxNodes <= 0 || maxEdges <= 0 || edges.length === 0 || edges.length > maxEdges) return undefined;

  const idMap = new Map<string, string>();
  const labels = new Map<string, string>();
  const register = (rawId: string, text: string): string | undefined => {
    const clean = cleanMermaidLabel(text);
    if (!clean || Array.from(clean).length > maxNodeChars) return undefined;
    let mapped = idMap.get(rawId);
    if (!mapped) {
      mapped = `n${idMap.size + 1}`;
      if (idMap.size + 1 > maxNodes) return undefined;
      idMap.set(rawId, mapped);
      labels.set(mapped, clean);
    }
    return mapped;
  };

  const resolved: { from: string; to: string; relation: '->' | '<->' | '--'; label?: string }[] = [];
  for (const edge of edges) {
    if (edge.label && Array.from(edge.label).length > maxNodeChars) return;
    const from = register(edge.fromId, edge.fromText);
    const to = register(edge.toId, edge.toText);
    if (!from || !to) return undefined;
    if (edge.relation === '<-') {
      resolved.push({ from: to, to: from, relation: '->', ...(edge.label ? { label: edge.label } : {}) });
    } else {
      resolved.push({ from, to, relation: edge.relation, ...(edge.label ? { label: edge.label } : {}) });
    }
  }

  const emitted = new Set<string>();
  const nodeRef = (id: string) => {
    if (emitted.has(id)) return id;
    emitted.add(id);
    return `${id}[${quoteMermaid(labels.get(id)!)}]`;
  };
  const bodyLines = ['flowchart LR'];
  for (const edge of resolved) {
    bodyLines.push(`  ${nodeRef(edge.from)} ${mermaidArrow(edge.relation, edge.label)} ${nodeRef(edge.to)}`);
  }
  const fence = mermaidFence(bodyLines);
  return [`${fence}mermaid`, ...bodyLines, fence];
}
