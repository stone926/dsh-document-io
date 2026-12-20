import displayWidth from 'string-width';
import { bands, labelRows, type PositionedLabel } from '../office/shape-layout.js';
import { arrowRelation, type ShapeConnector, type ShapeGraph, type ShapeNode } from '../office/shape-graph.js';
import type { PptxItem, PptxText } from './pptx-types.js';

const pt = 12700;
interface Output { text: string; items: PptxText[] }

// These short line segments have coordinates but no endpoint references.
// Project their actual slope and midpoint between text rows. No vertex is
// selected as their source, target, parent or child.
function diagram(lines: ShapeConnector[], shapes: ShapeNode[], text: Map<string, PptxText | null>, width: number) {
  if (lines.length < 3 || lines.length > 30 || shapes.length < 4 || shapes.length > 36) return;
  const strokes: PositionedLabel[] = [];
  for (const edge of lines) {
    if (!edge.segment || edge.start || edge.end || edge.hidden || edge.label || edge.dash && edge.dash !== 'solid'
        || arrowRelation(edge.head, edge.tail) !== '--') return;
    const [x1, y1, x2, y2] = edge.segment, dx = x2 - x1, dy = y2 - y1;
    const slope = Math.abs(dy / dx);
    if (!(slope >= .45 && slope <= 2.2 && Math.abs(dy) >= 5 * pt && Math.abs(dy) <= 52 * pt)) return;
    strokes.push({ x: (x1 + x2) / 2, y: (y1 + y2) / 2, text: dx * dy > 0 ? '╲' : '╱' });
  }
  const top = Math.min(...strokes.map(s => s.y));
  const labels: PositionedLabel[] = [], items: PptxText[] = [];
  for (const { box, sourceObject, text: name, hidden } of shapes) {
    if (!box || !name || hidden) return;
    if (box[3] < top && name.length > 12) continue;
    const item = text.get(sourceObject);
    if (!item || item.text.trim() !== name || !/^[\p{L}\p{N}_+−*/≈=\-]{1,12}$/u.test(name)) return;
    labels.push({ x: (box[0] + box[2]) / 2, y: (box[1] + box[3]) / 2, text: name });
    items.push(item);
  }
  if (labels.length !== strokes.length + 1) return;
  const levels = bands(labels, 5 * pt);
  const rows: PositionedLabel[][] = [];
  let plotted = 0;
  for (const [i, level] of levels.entries()) {
    rows.push(level);
    const next = levels[i + 1];
    if (!next) continue;
    const from = Math.max(...level.map(item => item.y)), to = Math.min(...next.map(item => item.y));
    const gap = strokes.filter(s => s.y > from && s.y < to).sort((a, b) => a.x - b.x);
    if (!gap.length) return;
    rows.push(gap);
    plotted += gap.length;
  }
  if (plotted !== strokes.length) return;
  // A single diagonal with alternating labels and strokes can be read
  // left-to-right in descending page order without the empty columns.
  const direction = strokes[0]!.text === '╲' ? 1 : -1;
  if (strokes.every(s => s.text === strokes[0]!.text) && rows.every((row, i) => row.length === 1
      && (!i || (row[0]!.x - rows[i - 1]![0]!.x) * direction > 0))) {
    const run = rows.map(row => row[0]!.text).join(' ');
    if (displayWidth(run) <= Math.min(120, width)) {
      const side = direction > 0 ? 'right' : 'left';
      return { items, text: `[Layout · down ${side} · unbound lines]\n${run}` };
    }
  }
  const result = labelRows(rows, Math.min(52, width));
  if (!result) return;
  return { items, text: ['[Layout · unbound lines]', '```text', ...result, '```'].join('\n') };
}

export function lineLayouts(graph: ShapeGraph, items: readonly PptxItem[], width: number, isLabel: (item: PptxItem) => item is PptxText) {
  const output = new Map<PptxItem, Output>();
  if (graph.nodes.length > 256 || graph.unresolved.length > 256 || graph.edges.length) return output;
  const text = new Map<string, PptxText | null>();
  for (const item of items) {
    if (item.content_layer !== 'body' || !item.sourceObject || !isLabel(item)) continue;
    const key = item.sourceObject.replace(/\/paragraph-\d+$/u, '');
    text.set(key, text.has(key) ? null : item);
  }
  const groups = new Map<number, ShapeConnector[]>();
  for (const edge of graph.unresolved) {
    if (!edge.group) continue;
    const list = groups.get(edge.group) ?? [];
    list.push(edge);
    groups.set(edge.group, list);
  }
  for (const [group, edges] of groups) {
    const found = diagram(edges, graph.nodes.filter(n => n.group === group), text, width);
    if (found && new Set(found.items).size === found.items.length) {
      for (const item of found.items) output.set(item, found);
    }
  }
  return output;
}
