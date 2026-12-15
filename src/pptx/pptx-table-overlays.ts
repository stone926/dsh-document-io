import { tableCell } from './pptx-tables.js';
import type { PptxBounds, PptxTable, PptxTableCell, PptxText } from './pptx-types.js';

type Rect = Omit<PptxBounds, 'coord_origin'>;
export interface PositionedTableText { item: PptxText; text: string; box: Rect; formula: boolean }
interface OverlayCell { row: number; column: number; texts: PositionedTableText[]; formulaRow?: number; rowSpan?: number }
interface OverlayBand { rows: number; cells: OverlayCell[] }

const centerY = ({ box }: PositionedTableText): number => (box.t + box.b) / 2;
const centerX = ({ box }: PositionedTableText): number => (box.l + box.r) / 2;
const height = ({ box }: PositionedTableText): number => box.b - box.t;

function median(values: readonly number[]): number {
  const sorted = values.slice().sort((a, b) => a - b), mid = Math.floor(sorted.length / 2);
  return sorted.length % 2 ? sorted[mid]! : (sorted[mid - 1]! + sorted[mid]!) / 2;
}

function headerBand(columns: PositionedTableText[][]): OverlayBand | undefined {
  if (columns.some(texts => !texts.length || texts.length > 8 || texts.some(({ item }) => item.formulaColumnRows))) return undefined;
  return { rows: 1, cells: columns.map((texts, column) => ({ row: 0, column,
    texts: texts.slice().sort((a, b) => a.box.t - b.box.t || a.box.l - b.box.l) })) };
}

function matrixBand(columns: PositionedTableText[][]): OverlayBand | undefined {
  const first = columns[0]!;
  if (first.length < 2 || columns.some(column => column.length !== first.length)) return undefined;
  const cells: OverlayCell[] = [];
  let rows = 0, previousBottom = -Infinity;
  for (const [index, exemplar] of first.entries()) {
    const size = exemplar.item.formulaColumnRows?.length ?? 1;
    const band = columns.map(column => column[index]!);
    const top = Math.min(...band.map(({ box }) => box.t)), bottom = Math.max(...band.map(({ box }) => box.b));
    const referenceHeight = median(band.map(height)), referenceCenter = median(band.map(centerY));
    if (top < previousBottom || band.some(text => (text.item.formulaColumnRows?.length ?? 1) !== size
      || Math.abs(height(text) - referenceHeight) > 0.2 * referenceHeight
      || Math.abs(centerY(text) - referenceCenter) > 0.2 * referenceHeight
      || text.item.formulaColumnRows?.some(row => !row || /[\r\n]/u.test(row)))) return undefined;
    for (let index = 0; index < size; index++) for (const [column, text] of band.entries()) {
      cells.push({ row: rows + index, column, texts: [text], ...(size > 1 && { formulaRow: index + 1 }) });
    }
    rows += size;
    previousBottom = bottom;
  }
  return { rows, cells };
}

function scalarBand(columns: PositionedTableText[][]): OverlayBand | undefined {
  const rows = Math.max(...columns.map(column => column.length));
  const peers = columns.filter(column => column.length === rows);
  if (rows < 2 || peers.length < Math.max(3, Math.ceil(columns.length * 2 / 3))) return undefined;
  const centers = peers[0]!.map((_, index) => median(peers.map(column => centerY(column[index]!))));
  const pitch = Math.min(...centers.slice(1).map((value, index) => value - centers[index]!));
  if (pitch <= 0 || centers.some((value, index) => index > 0 && value - centers[index - 1]! > 1.5 * pitch)) return undefined;
  const cells: OverlayCell[] = [];
  for (const [column, texts] of columns.entries()) {
    if (texts.length > 1 && texts.length !== rows) return undefined;
    const fitted = new Set<number>();
    for (const text of texts) {
      if (height(text) > 1.5 * pitch) return undefined;
      const y = centerY(text), row = centers.findIndex(center => Math.abs(y - center) <= 0.25 * pitch);
      if (row >= 0 && !fitted.has(row)) {
        fitted.add(row);
        cells.push({ row, column, texts: [text] });
      } else if (row < 0 && texts.length === 1 && Math.abs(y - median(centers)) <= pitch / 3) {
        cells.push({ row: 0, column, texts: [text], rowSpan: rows });
      } else return undefined;
    }
  }
  return { rows, cells };
}

function bandFor(edges: number[], center: number): number {
  const right = edges.findIndex(edge => center < edge);
  return right > 0 && center > edges[right - 1]! ? right - 1 : -1;
}

function bandContains({ box }: PositionedTableText, x: number[], y: number[], column: number, row: number): boolean {
  const left = x[column]!, right = x[column + 1]!, top = y[row]!, bottom = y[row + 1]!;
  const horizontalSlack = row === 0 ? 0.2 * (right - left) : 2;
  const verticalSlack = row === 0 ? 0.1 * (bottom - top) : 2;
  return box.b > box.t && box.r > box.l && box.l >= left - horizontalSlack
    && box.r <= right + horizontalSlack && box.t >= top - verticalSlack && box.b <= bottom + verticalSlack;
}

function projectedCell(cell: OverlayCell, native: PptxTableCell, row: number): PptxTableCell {
  const { texts, column, formulaRow, rowSpan = 1 } = cell;
  const first = texts[0]!, formulas = texts.filter(text => text.formula), sources = texts.map(({ item }) => item.self_ref);
  const text = formulaRow ? `$${first.item.formulaColumnRows![formulaRow - 1]}$` : texts.map(({ text }) => text).join('\n');
  return tableCell(row, column, text, rowSpan, 1, { sourceObject: native.sourceObject, textSource: sources[0],
    ...(sources.length > 1 && { textSources: sources }),
    ...(formulas.length && { formulaSource: formulas[0]!.item.self_ref }), ...(formulaRow && { formulaRow }),
    associationConfidence: formulaRow ? 'overlay-matrix-row' : rowSpan > 1 ? 'overlay-band-span' : 'overlay-aligned' });
}

export function reconstructTableOverlays(table: PptxTable, x: number[], y: number[], candidates: PositionedTableText[],
  equationPreviews?: ReadonlyMap<PptxText, string>): Set<PptxText> | undefined {
  const { num_rows: rows, num_cols: columns, table_cells: cells } = table.data;
  const { rowHeights, columnWidths } = table;
  if (table.reconstruction || !rowHeights?.every(value => value > 0) || rowHeights.length !== rows
    || !columnWidths?.every(value => value > 0) || columnWidths.length !== columns
    || rows < 2 || rows > 16 || columns < 3 || columns > 32 || rows * columns !== cells.length
    || cells.some(cell => cell.rawText.trim() || cell.imageSources?.length || cell.row_span !== 1 || cell.col_span !== 1)
    || candidates.length > 512) return undefined;
  const native = new Map(cells.map(cell => [cell.start_row_offset_idx * columns + cell.start_col_offset_idx, cell]));
  if (native.size !== rows * columns || cells.some(cell => cell.start_row_offset_idx < 0 || cell.start_row_offset_idx >= rows
    || cell.start_col_offset_idx < 0 || cell.start_col_offset_idx >= columns)) return undefined;
  const grouped = Array.from({ length: rows }, () => Array.from({ length: columns }, (): PositionedTableText[] => []));
  for (const candidate of candidates) {
    const row = bandFor(y, centerY(candidate)), column = bandFor(x, centerX(candidate));
    if (row < 0 || column < 0 || !bandContains(candidate, x, y, column, row)) return undefined;
    grouped[row]![column]!.push(candidate);
  }
  let rowCount = 0, hasMatrix = false, formulaCells = 0, labelCells = 0;
  const output: PptxTableCell[] = [], nativeRows = [], labelSources = new Set<string>(), formulaSources = new Set<string>();
  const assigned = new Set<PptxText>(), formulaPreviews: NonNullable<PptxTable['formulaPreviews']> = [];
  for (const [nativeRow, group] of grouped.entries()) {
    for (const column of group) column.sort((a, b) => centerY(a) - centerY(b));
    const positioned = group.flat(), matrix = positioned.some(({ item }) => item.formulaColumnRows);
    if (nativeRow > 0 && positioned.some(text => !text.formula)) return undefined;
    const band = nativeRow === 0 ? headerBand(group) : matrix ? matrixBand(group) : scalarBand(group);
    if (!band || rowCount + band.rows > 128) return undefined;
    hasMatrix ||= matrix;
    nativeRows.push({ height: rowHeights[nativeRow]!, projectedRows: band.rows });
    for (const cell of band.cells) {
      const row = rowCount + cell.row;
      const record = projectedCell(cell, native.get(nativeRow * columns + cell.column)!, row);
      output.push(record);
      if (record.formulaSource) formulaCells++;
      else labelCells++;
      for (const { item, formula } of cell.texts) {
        if (assigned.has(item)) continue;
        assigned.add(item);
        (formula ? formulaSources : labelSources).add(item.self_ref);
        const picture = formula && equationPreviews?.get(item);
        if (picture) formulaPreviews.push({ row, column: cell.column, picture });
      }
    }
    rowCount += band.rows;
  }
  if (!hasMatrix) return undefined;
  table.data = { num_rows: rowCount, num_cols: columns, table_cells: output };
  delete table.rowHeights;
  table.geometryTrusted = false;
  table.reconstruction = { method: 'positioned-overlay-grid', nativeRows };
  Object.assign(table, { formulaCells, labelCells, labelSources: [...labelSources], formulaSources: [...formulaSources],
    ...(formulaPreviews.length && { formulaPreviews }) });
  return assigned;
}
