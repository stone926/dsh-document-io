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
  if (kind !== 'process' && kind !== 'cycle' && kind !== 'hierarchy') return undefined;
  const points = diagram.points;
  if (points.length < 2 || points.length > maxNodes) return undefined;
  for (const point of points) {
    if (Array.from(cleanMermaidLabel(point.text)).length > maxNodeChars) return undefined;
  }

  const idOf = new Map<string, string>();
  const labels = new Map<string, string>();
  for (let i = 0; i < points.length; i++) {
    const point = points[i]!;
    const rawKey = point.id ?? `ord-${point.ordinal}-${i}`;
    const mermaidId = `n${i + 1}`;
    idOf.set(rawKey, mermaidId);
    labels.set(mermaidId, point.text);
  }

  const edges: { from: string; to: string; label?: string }[] = [];
  const emittedNodes = new Set<string>();
  const topLevelIndices: number[] = [];

  for (let i = 0; i < points.length; i++) {
    const point = points[i]!;
    const key = point.id ?? `ord-${point.ordinal}-${i}`;
    const targetId = idOf.get(key)!;
    if (point.parentId && idOf.has(point.parentId)) {
      edges.push({ from: idOf.get(point.parentId)!, to: targetId, ...(point.sibTransition ? { label: point.sibTransition } : {}) });
    } else if (point.depth === 1) {
      topLevelIndices.push(i);
    }
  }

  if ((kind === 'process' || kind === 'cycle') && topLevelIndices.length >= 2) {
    for (let i = 0; i < topLevelIndices.length - 1; i++) {
      const curr = points[topLevelIndices[i]!]!;
      const next = points[topLevelIndices[i + 1]!]!;
      const from = idOf.get(curr.id ?? `ord-${curr.ordinal}-${topLevelIndices[i]!}`)!;
      const to = idOf.get(next.id ?? `ord-${next.ordinal}-${topLevelIndices[i + 1]!}`)!;
      edges.push({ from, to, ...(next.sibTransition ? { label: next.sibTransition } : {}) });
    }
    if (kind === 'cycle') {
      const last = points[topLevelIndices.at(-1)!]!;
      const first = points[topLevelIndices[0]!]!;
      const from = idOf.get(last.id ?? `ord-${last.ordinal}-${topLevelIndices.at(-1)!}`)!;
      const to = idOf.get(first.id ?? `ord-${first.ordinal}-${topLevelIndices[0]!}`)!;
      edges.push({ from, to, ...(first.sibTransition ? { label: first.sibTransition } : {}) });
    }
  }

  if (edges.length === 0 || edges.length > maxEdges) return undefined;

  const direction = kind === 'hierarchy' ? 'TD' : 'LR';
  const bodyLines = [`flowchart ${direction}`];
  const nodeRef = (id: string) => {
    if (emittedNodes.has(id)) return id;
    emittedNodes.add(id);
    return `${id}[${quoteMermaid(labels.get(id)!)}]`;
  };
  for (const edge of edges) {
    bodyLines.push(`  ${nodeRef(edge.from)} ${mermaidArrow('->', edge.label)} ${nodeRef(edge.to)}`);
  }
  const fence = mermaidFence(bodyLines);
  return [`${fence}mermaid`, ...bodyLines, fence];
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
