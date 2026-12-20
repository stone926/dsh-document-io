import type { PdfPageShapes } from './pdfium-engine-shapes.js';
import type { FigureRun } from './pdf-native-figure-labels.js';
import { shapeRow } from './pdf-native-shape-rows.js';

type Tile = { left: number; right: number; top: number; bottom: number; run: FigureRun };

// Repeated rows of individual tiles are common in illustrated algorithms.
// Report the physical rows and gaps, without inferring an algorithm or step.
export function arrayLines(shapes: PdfPageShapes, runs: FigureRun[]) {
  const byRow: Tile[][] = [];
  const cells = shapes.frames.filter(({ kind, fill }) => kind === 'rectangle' && fill);
  if (cells.length < 12 || cells.length > 512) return;
  for (const { box: [left, top, right, bottom] } of cells) {
    if (Math.abs(right - left - (bottom - top)) > (bottom - top) * .12) continue;
    const matches = runs.filter(r => r.bbox[0] >= left && r.bbox[1] >= top && r.bbox[2] <= right && r.bbox[3] <= bottom);
    const run = matches[0];
    if (matches.length !== 1 || !run || !/^[\p{L}\p{N}+-]{1,4}$/u.test(run.text)) continue;
    const tile = { left, right, top, bottom, run };
    const row = byRow.find(([t]) => {
      const tolerance = t!.run.span[0] === run.span[0] ? (bottom - top) * .2 : .5;
      return Math.abs(t!.top - top) <= tolerance && Math.abs(t!.bottom - bottom) <= tolerance;
    });
    if (row) row.push(tile);
    else byRow.push([tile]);
  }
  const rows = byRow.filter(row => row.length >= 4).sort(([a], [b]) => a!.top - b!.top);
  if (rows.length < 3 || rows.length > 20) return;
  const starter = rows[0]!, size = starter[0]!.right - starter[0]!.left;
  const result = [];
  let previous = -Infinity;
  for (const row of rows) {
    if (row.length !== starter.length || row[0]!.top <= previous) return;
    previous = row[0]!.bottom;
    const groups: FigureRun[][] = [[]];
    for (const [i, cell] of row.sort((a, b) => a.left - b.left).entries()) {
      if (Math.abs(cell.right - cell.left - size) > .5) return;
      if (i) {
        const end = row[i - 1]!.right;
        const gap = cell.left - end;
        if (Math.abs(gap) <= .5 && Math.abs(cell.top - row[i - 1]!.top) > .5) return;
        if (Math.abs(gap) > .5) {
          if (gap < size || groups.at(-1)!.length < 2) return;
          const middle = runs.filter(r => r.bbox[0] >= end && r.bbox[2] <= cell.left
            && r.bbox[1] > cell.top - .2 * size && r.bbox[3] < cell.bottom + .2 * size);
          if (middle.length === 1 && middle[0]!.text.length < 24) groups.push(middle);
          groups.push([]);
        }
      }
      groups.at(-1)!.push(cell.run);
    }
    if (groups.at(-1)!.length < 2) return;
    result.push(shapeRow(result.length ? 'row' : 'array', groups, 'column', 'space'));
  }
  return result;
}
