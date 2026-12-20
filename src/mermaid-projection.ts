import type { OoxmlDiagramOutline } from './office/ooxml-diagrams.js';

export interface MermaidProjectionLimits {
  mermaidMaxNodes?: number;
  mermaidMaxEdges?: number;
  mermaidMaxNodeChars?: number;
  mermaidMaxLineChars?: number;
}

export const DEFAULT_MERMAID_NODES = 32;

export interface MermaidPanel {
  title: string;
  members: string[];
  isolated?: { id: string; text: string; geometry?: string }[];
}

export interface ExplicitGraphEdge {
  fromId: string;
  toId: string;
  fromText: string;
  toText: string;
  relation: '->' | '<-' | '<->' | '--';
  label?: string;
  fromGeometry?: string;
  toGeometry?: string;
  dashed?: boolean;
}

function resolveMermaidLimits(limits: MermaidProjectionLimits = {}) {
  return {
    maxNodes: limits.mermaidMaxNodes ?? DEFAULT_MERMAID_NODES,
    maxEdges: limits.mermaidMaxEdges ?? 48,
    maxNodeChars: limits.mermaidMaxNodeChars ?? 160,
  };
}

function cleanMermaidLabel(text: string): string {
  return text.replace(/[\s\u0000-\u001f\u007f-\u009f\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069]+/gu, ' ').trim();
}

// Only the projection writes syntax. Mermaid's character references preserve
// quotation marks, literal entity strings and labels that look like HTML.
function quoteMermaid(text: string): string {
  const escaped = text.replace(/"|#(?=(?:[a-zA-Z]+|\d+);)|&(?=#|\w+;)|<(?=[!/?a-zA-Z])|%(?=%)|^`|`$/gu,
    ch => ch === '"' ? '#quot;' : ch === '<' ? '#lt;' : '#' + ch.charCodeAt(0) + ';');
  return `"${escaped}"`;
}

function nodeLabel(text: string, geometry?: string): string {
  const label = quoteMermaid(text);
  switch (geometry) {
    case 'flowChartTerminator': return `([${label}])`;
    case 'flowChartDecision': case 'diamond': return `{${label}}`;
    case 'flowChartPredefinedProcess': return `[[${label}]]`;
    case 'flowChartInputOutput': case 'parallelogram': return `[/${label}/]`;
    case 'flowChartMagneticDisk': case 'can': return `[(${label})]`;
    case 'flowChartPreparation': case 'hexagon': return `{{${label}}}`;
    case 'roundRect': return `(${label})`;
    case 'flowChartConnector': case 'ellipse': return `((${label}))`;
    default: return `[${label}]`;
  }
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

function mermaidArrow(relation: '->' | '<->' | '--', dashed?: boolean, label?: string): string {
  const clean = label && cleanMermaidLabel(label);
  const arrow = relation === '<->' ? dashed ? '<-.->' : '<-->'
    : relation === '--' ? dashed ? '-.-' : '---' : dashed ? '-.->' : '-->';
  return clean ? `${arrow}|${quoteMermaid(clean)}|` : arrow;
}

export function renderDiagramMermaid(
  diagram: OoxmlDiagramOutline,
  limits?: MermaidProjectionLimits,
): string[] | undefined {
  const { maxNodes, maxEdges, maxNodeChars } = resolveMermaidLimits(limits);
  if (maxNodes <= 0 || maxEdges <= 0 || diagram.truncated || diagram.uncertainOrder || diagram.source === 'drawing-fallback') return undefined;
  const kind = diagram.layoutKind;
  if (kind !== 'process' && kind !== 'cycle') return undefined;
  // A Mermaid edge here conveys layout sequence, never a business dependency.
  if (diagram.points.some(point => point.assistant || point.parentTransition || point.parentId || point.hasImage)) return undefined;
  const points = diagram.points;
  if (kind === 'process' && points[0]?.sibTransition) return;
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
  direction: 'LR' | 'TD' = 'LR',
  aliases?: Map<string, string>,
  panels?: readonly MermaidPanel[],
): string[] | undefined {
  const { maxNodes, maxEdges, maxNodeChars } = resolveMermaidLimits(limits);
  if (maxNodes <= 0 || maxEdges <= 0 || edges.length === 0 || edges.length > maxEdges) return undefined;

  const idMap = new Map<string, string>();
  const labels = new Map<string, string>();
  const register = (rawId: string, text: string, geometry?: string): string | undefined => {
    const clean = cleanMermaidLabel(text);
    if (!clean || Array.from(clean).length > maxNodeChars) return undefined;
    let mapped = idMap.get(rawId);
    if (!mapped) {
      mapped = `n${idMap.size + 1}`;
      if (idMap.size + 1 > maxNodes) return undefined;
      idMap.set(rawId, mapped);
      labels.set(mapped, nodeLabel(clean, geometry));
    } else if (labels.get(mapped) !== nodeLabel(clean, geometry)) return;
    return mapped;
  };

  const resolved: { from: string; to: string; arrow: string }[] = [];
  for (const edge of edges) {
    if (edge.label && Array.from(edge.label).length > maxNodeChars) return;
    const from = register(edge.fromId, edge.fromText, edge.fromGeometry);
    const to = register(edge.toId, edge.toText, edge.toGeometry);
    if (!from || !to) return;
    const reversed = edge.relation === '<-';
    resolved.push({ from: reversed ? to : from, to: reversed ? from : to,
      arrow: mermaidArrow(edge.relation === '<-' ? '->' : edge.relation, edge.dashed, edge.label) });
  }

  const emitted = new Map<string, string>();
  const nodeRef = (id: string) => {
    const alias = emitted.get(id);
    if (alias) return alias;
    const name = 'n' + (emitted.size + 1);
    emitted.set(id, name);
    return name + labels.get(id)!;
  };
  const bodyLines = ['flowchart ' + direction];
  const emitEdge = (edge: typeof resolved[number], indent: string) => {
    const first = nodeRef(edge.from), last = nodeRef(edge.to);
    const entry = `${indent}${first} ${edge.arrow} ${last}`;
    if (entry.length <= (limits?.mermaidMaxLineChars ?? Infinity)) {
      bodyLines.push(entry);
      return;
    }
    const a = emitted.get(edge.from)!, b = emitted.get(edge.to)!;
    if (first !== a) bodyLines.push(indent + first);
    if (last !== b) bodyLines.push(indent + last);
    bodyLines.push(`${indent}${a} ${edge.arrow} ${b}`);
  };
  if (!panels?.length) {
    for (const edge of resolved) emitEdge(edge, '  ');
  } else {
    const assigned = new Set<string>();
    for (const [i, panel] of panels.entries()) {
      const title = cleanMermaidLabel(panel.title);
      if (!title || Array.from(title).length > maxNodeChars || !panel.members.length) return;
      const group = new Set<string>();
      for (const id of panel.members) {
        const name = idMap.get(id);
        if (!name || assigned.has(name)) return;
        group.add(name);
        assigned.add(name);
      }
      bodyLines.push(`  subgraph p${i + 1}[${quoteMermaid(title)}]`);
      for (const edge of resolved) {
        if (group.has(edge.from) !== group.has(edge.to)) return;
        if (group.has(edge.from)) emitEdge(edge, '    ');
      }
      for (const node of panel.isolated ?? []) {
        if (idMap.has(node.id)) return;
        const name = register(node.id, node.text, node.geometry);
        if (!name) return;
        assigned.add(name);
        bodyLines.push('    ' + nodeRef(name));
      }
      bodyLines.push('  end');
    }
    if (assigned.size !== idMap.size) return;
  }
  const fence = mermaidFence(bodyLines);
  const lines = [`${fence}mermaid`, ...bodyLines, fence];
  if (limits?.mermaidMaxLineChars !== undefined && lines.some(line => line.length > limits.mermaidMaxLineChars!)) return;
  if (aliases) for (const [id, key] of idMap) aliases.set(id, emitted.get(key)!);
  return lines;
}
