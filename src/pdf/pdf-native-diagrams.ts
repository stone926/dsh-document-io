import { columnDiagrams, type DiagramOrder } from './pdf-native-column-diagrams.js';
import type { PdfLayout } from './pdf-native-layout.js';
import type { PdfScriptLine } from './pdf-native-split-script.js';
import { figureRuns, type FigureRun } from './pdf-native-figure-labels.js';
import { arrayLines } from './pdf-native-array-lines.js';
import { textTrees } from './pdf-native-text-tree.js';
import { connectedRows } from './pdf-native-shape-graph.js';
import { collectRows, type PositionedRow } from './pdf-native-shape-rows.js';

export function diagramReading(layout: PdfLayout, read: (n: number) => PdfScriptLine | undefined, width: number,
  tableRange?: [number, number], repeatedPageLine?: number): DiagramOrder | undefined {
  const { shapes, pageSize, order } = layout;
  if (!shapes || !pageSize || layout.panels || layout.printedRows || shapes.overflow
    || !shapes.lines.length || order.length > 512) return;
  const runs: FigureRun[] = [];
  const sources = new Map<number, FigureRun[]>();
  for (const line of order) {
    const source = read(line);
    if (!source || source.text.length > 256) continue;
    const parts = figureRuns(line, source, 128);
    if (!parts) continue;
    if (runs.length + parts.length > 512) return;
    runs.push(...parts);
    sources.set(line, parts);
  }
  const plan = new Map<number, PositionedRow[]>();
  const candidates = connectedRows(shapes, runs, pageSize);
  const tiles = arrayLines(shapes, runs);
  if (tiles) candidates.push(tiles);
  candidates.push(...textTrees(shapes, runs));
  for (const rows of candidates) {
    const owned = collectRows(rows, sources, width);
    if (!owned || owned.some(n => plan.has(n))) continue;
    const anchor = order.find(n => owned.includes(n))!;
    for (const line of owned) plan.set(line, line === anchor ? rows : []);
  }
  if (!plan.size) return !repeatedPageLine && !tableRange ? columnDiagrams(layout, sources, width) : undefined;
  const projected: (number | PositionedRow[])[] = [];
  for (const id of order) {
    const grouped = plan.get(id);
    if (!grouped) projected.push(id);
    else if (grouped.length) projected.push(grouped);
  }
  return projected;
}
