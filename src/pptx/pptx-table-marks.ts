import { tableEdges } from './pptx-table-fill.js';
import type { PptxBox, PptxOverlayShape, PptxTable } from './pptx-types.js';

// When a frame straddles an edge, distinguish a small pen overhang from
// a genuinely ambiguous choice between two cells. Intervals are half-open.
function span(start: number, end: number, edges: number[]): [number, number] | undefined {
  let first: number | undefined, last: number | undefined;
  for (let i = 0; i + 1 < edges.length; i++) {
    const a = edges[i]!, b = edges[i + 1]!;
    if (start >= a && end <= b) return [i, i + 1];
    const share = (Math.min(end, b) - Math.max(start, a)) / (b - a);
    if (share <= .18) continue;
    if (share < .6) return;
    first ??= i;
    last = i + 1;
  }
  if (first !== undefined && last) return [first, last];
}

function weightedEdges(start: number, end: number, count: number, values?: number[]) {
  if (!values || values.length !== count || !values.every(n => n > 0 && Number.isSafeInteger(n))) return;
  const sum = values.reduce((n, v) => n + v, 0);
  if (Math.abs(sum - (end - start)) > .05 * (end - start)) return;
  return tableEdges(start, end, count, values);
}

// Associate only with a rectangular region. A frame inside a cell gives
// no character offsets and is never used as a style on the text itself.
export function tableMarks(table: PptxTable, outer: PptxBox, marks: PptxOverlayShape[]) {
  const { num_cols: cols, num_rows: rows, table_cells: cells } = table.data;
  if (!table.geometryTrusted || table.reconstruction && table.reconstruction.method !== 'shape-grid' || table.overlappingTables?.length) return;
  const x = weightedEdges(outer[0], outer[2], cols, table.columnWidths);
  const y = weightedEdges(outer[1], outer[3], rows, table.rowHeights);
  if (!x && !y || marks.length * (cells.length + rows + cols) > 500_000) return;
  const merged = cells.filter(c => c.row_span > 1 || c.col_span > 1);
  for (const mark of marks) {
    if (!mark.outline) continue;
    const [l, t, r, b] = mark.bounds;
    const across = x && span(l, r, x), down = y && span(t, b, y);
    if (!across || !down) {
      // Only disclose an axis when its own saved widths or heights are reliable.
      const axis = !y ? across : !x ? down : undefined;
      if (axis) {
        const [low, high] = axis, noun = across ? 'column' : 'row';
        mark.outline.address = mark.outline.position + ', ' + noun + (high === low + 1 ? ' ' + high : 's ' + (low + 1) + '–' + high);
      }
      continue;
    }
    let [col, right] = across, [row, bottom] = down;
    let ambiguous = false;
    for (const cell of merged) {
      const u = cell.start_row_offset_idx, v = cell.start_col_offset_idx;
      const h = u + cell.row_span, w = v + cell.col_span;
      if (row >= h || bottom <= u || col >= w || right <= v) continue;
      if (u <= row && bottom <= h && v <= col && right <= w) {
        row = u; col = v; bottom = h; right = w;
      } else if (row > u || h > bottom || col > v || w > right) ambiguous = true;
    }
    if (ambiguous || bottom > rows || right > cols || row < 0 || col < 0) continue;
    const a = 'r' + (row + 1) + 'c' + (col + 1), z = 'r' + bottom + 'c' + right;
    mark.outline.address = a === z ? a : a + ':' + z;
  }
}
