import type { MermaidPanel } from '../mermaid-projection.js';
import { packed } from './shape-labels.js';
import type { ShapeGraph, ShapeNode } from './shape-graph.js';

function labelsByStyle<T>(items: T[], styleOf: (item: T) => string | undefined, ref: (item: T) => string) {
  const entries = new Map<string, string[]>();
  for (const item of items) {
    const style = styleOf(item);
    if (!style) continue;
    const list = entries.get(style) ?? [];
    list.push(ref(item));
    entries.set(style, list);
  }
  return entries.size >= 2 && entries.size <= 10 ? [...entries] : [];
}

export function keyRanges(labels: string[]) {
  // Both the row key and a Mermaid alias have a numeric suffix.
  const parts = labels.map(key => /^(r\d+c|n)(\d+)$/u.exec(key));
  if (parts.some(m => !m)) return labels;
  parts.sort((a, b) => a![1]! === b![1]! ? +a![2]! - +b![2]! : a![1]!.localeCompare(b![1]!, 'en', { numeric: true }));
  const groups: string[] = [];
  for (let i = 0; i < parts.length;) {
    const first = parts[i]!;
    let end = i;
    while (end + 1 < parts.length && parts[end + 1]![1] === first[1] && +parts[end + 1]![2]! === +parts[end]![2]! + 1) end++;
    groups.push(first[0] + (end > i ? '–' + parts[end]![0] : ''));
    i = end + 1;
  }
  return groups;
}

// Describe differences between objects without injecting CSS, source
// style IDs or decorative attributes into the text of a node.
export function shapeLegend(lines: string[], graph: ShapeGraph, nodes: Map<number, ShapeNode | null>,
  keys: Map<number, string>, width: number, mermaid: boolean, panels?: MermaidPanel[]) {
  if (keys.size > 80) return;
  const members = Array.from(keys.keys(), id => nodes.get(id)).filter((n): n is ShapeNode => !!n);
  if (mermaid) members.sort((a, b) => Number(keys.get(a.id)!.slice(1)) - Number(keys.get(b.id)!.slice(1)));
  const panelId = new Map<number, string>();
  for (const [i, panel] of panels?.entries() ?? []) for (const key of panel.members) panelId.set(Number(key), 'p' + (i + 1));
  for (const kind of ['fill', 'border'] as const) {
    if (kind === 'border' && members.every(n => n.fill === n.border)) continue;
    const groups = labelsByStyle(members, n => n[kind], n => keys.get(n.id)!);
    const names = groups.map(([style, refs]) => refs.length > 8 && refs.length > members.length / 2 && members.every(n => n[kind])
      ? 'all others ' + style : style + ' ' + keyRanges(refs).join(', '));
    names.sort((a, b) => Number(a.startsWith('all others ')) - Number(b.startsWith('all others ')));
    packed(lines, (kind === 'fill' ? 'Fills' : 'Borders') + ' · ', names, width);
  }
  if (!mermaid) return;
  const groups = labelsByStyle(graph.edges, e => e.stroke, e => {
    const a = keys.get(e.fromShape)!, b = keys.get(e.toShape)!;
    return e.relation === '<-' ? b + '→' + a : a + ({ '->': '→', '--': '–', '<->': '↔' })[e.relation] + b;
  });
  if (!groups.length) return;
  groups.sort((a, b) => a[1].length - b[1].length);
  const common = groups.at(-1);
  for (const entry of groups) {
    if (entry === common && common[1].length > graph.edges.length / 2 && graph.edges.every(e => !!e.stroke)) {
      lines.push('Other lines · ' + common[0]);
    } else {
      const matches = graph.edges.filter(e => e.stroke === entry[0]);
      const ids = new Set(matches.map(e => panelId.get(e.fromShape)));
      const whole = !ids.has(undefined) && graph.edges.every(e => !ids.has(panelId.get(e.fromShape)) || e.stroke === entry[0]);
      packed(lines, entry[0] + ' lines · ', whole ? Array.from(ids, id => id!) : entry[1], width, ', ');
    }
  }
}
