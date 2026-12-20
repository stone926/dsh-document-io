import type { PdfLayout } from './pdf-native-layout.js';
import type { FigureRun } from './pdf-native-figure-labels.js';
import { labelBands, type PositionedUnit } from './pdf-native-label-bands.js';
import { collectRows, type PositionedRow } from './pdf-native-shape-rows.js';
import { unionPdfLineBounds } from './pdf-native-split-script.js';
import type { PdfiumBox } from './pdfium-engine.js';

export type ColumnMarker = { column: 'left' | 'right'; divider: PdfiumBox };
export type DiagramOrder = (number | ColumnMarker | PositionedRow[])[];

function divider(layout: PdfLayout): PdfiumBox | undefined {
  const { width, height } = layout.pageSize!;
  const strokes = layout.shapes!.lines
    .filter(({ from, to, white, blockArrow }) => !white && !blockArrow && Math.abs(from[0] - to[0]) < .25
      && Math.abs(from[0] - width / 2) < .16 * width)
    .map(({ from, to }) => ({ x: from[0], top: Math.min(from[1], to[1]), bottom: Math.max(from[1], to[1]) }))
    .sort((a, b) => a.x - b.x);
  const tolerance = Math.max(2, width * .004);
  const axes: (typeof strokes)[] = [];
  for (const item of strokes) {
    const axis = axes.at(-1);
    if (axis && item.x - axis[0]!.x <= tolerance) axis.push(item);
    else axes.push([item]);
  }
  const candidates = axes.filter(axis => {
    axis.sort((a, b) => a.top - b.top);
    if (axis.at(-1)!.bottom - axis[0]!.top < .62 * height) return false;
    if (axis.length === 1) return true;
    const size = axis[0]!.bottom - axis[0]!.top;
    return axis.length >= 18 && axis.every((s, i) => Math.abs(s.bottom - s.top - size) <= size * .35
      && (!i || s.top >= axis[i - 1]!.bottom && s.top - axis[i - 1]!.bottom <= 4 * size));
  });
  if (candidates.length !== 1) return;
  const column = candidates[0]!, first = column[0]!, last = column.at(-1)!;
  const xs = column.map(s => s.x);
  const left = Math.min(...xs), right = Math.max(...xs);
  return [left, first.top, right, last.bottom];
}

// A drawn divider establishes column ownership independently of the order
// of the Form XObjects. A line crossing it must split at an actual gap.
export function columnDiagrams(layout: PdfLayout, sources: Map<number, FigureRun[]>, width: number): DiagramOrder | undefined {
  const regions = layout.vectorRegions;
  if (!regions || regions.length < 2 || layout.order.length < 12) return;
  const split = divider(layout);
  if (!split) return;
  const top: PositionedUnit[] = [], bottom: PositionedUnit[] = [], left: PositionedUnit[] = [], right: PositionedUnit[] = [];
  for (const line of layout.order) {
    const source = layout.lines.get(line);
    if (!source?.bbox || source.contentLayer !== 'body') return;
    const box = source.bbox, runs = sources.get(line);
    const item = { box, line, runs };
    if (box[3] < split[1]) top.push(item);
    else if (box[1] > split[3]) bottom.push(item);
    else if (box[2] < split[0]) left.push(item);
    else if (box[0] > split[2]) right.push(item);
    else {
      if (!runs || runs.some(r => r.bbox[0] <= split[2] && r.bbox[2] >= split[0])) return;
      for (const side of [left, right]) {
        const parts = runs.filter(r => (r.bbox[2] < split[0]) === (side === left));
        if (!parts.length) return;
        side.push({ line, split: true, runs: parts, box: parts.map(r => r.bbox).reduce(unionPdfLineBounds) });
      }
    }
  }
  if (left.length < 4 || right.length < 4 || top.length > 4 || bottom.length > 4) return;
  const output: DiagramOrder = [
    ...top.map(t => t.line),
    { column: 'left', divider: split }, ...labelBands(left, regions, width, layout.pageSize!.height),
    { column: 'right', divider: split }, ...labelBands(right, regions, width, layout.pageSize!.height),
    ...bottom.map(t => t.line),
  ];
  const rows = output.flatMap(item => Array.isArray(item) ? item : []);
  const folded = rows.length ? collectRows(rows, sources, width) : [];
  if (!folded) return;
  const lines = [...folded, ...output.filter(item => typeof item === 'number')];
  if (lines.length === layout.order.length && new Set(lines).size === lines.length) return output;
}
