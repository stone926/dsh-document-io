import { isTableFormula, tableCell, tableCellReading } from './pptx-tables.js';
import { reconstructTableOverlays, type PositionedTableText } from './pptx-table-overlays.js';
import { annotateTableSemantics, IMAGE_CELL_MARKER } from '../table-semantics.js';
import type { PptxBounds, PptxProvenance, PptxStructure, PptxTable, PptxTableCell, PptxText } from './pptx-types.js';

type Rect = Omit<PptxBounds, 'coord_origin'>;
interface Slot { table: PptxTable; key: string; cell?: PptxTableCell; row: number; column: number; rect: Rect }
interface IndexedCell { cell: PptxTableCell; row: number; column: number; bottom: number; right: number; ordinal: number }
interface TableSlots {
  table: PptxTable; ordinal: number; x: number[]; y: number[]; columns: number;
  bounds: Rect;
  native: Map<number, IndexedCell>; merged: IndexedCell[];
}
const FILLABLE_LABELS = new Set(['paragraph', 'text', 'formula']);

export function tableEdges(start: number, end: number, count: number, weights?: number[]): number[] {
  const sizes = weights?.length === count && weights.every(weight => weight > 0) ? weights : Array<number>(count).fill(1);
  const result = [start], total = sizes.reduce((sum, value) => sum + value, 0);
  for (const weight of sizes) result.push(result.at(-1)! + weight * (end - start) / total);
  return result;
}

function fits(item: Rect, rect: Rect): boolean {
  return item.r > item.l && item.b > item.t && item.l >= rect.l - 2 && item.r <= rect.r + 2
    && item.t >= rect.t - 2 && item.b <= rect.b + 2;
}

function formulaFits(item: Rect, rect: Rect): boolean {
  const x = (item.l + item.r) / 2, y = (item.t + item.b) / 2;
  const width = item.r - item.l, height = item.b - item.t;
  return x >= rect.l - 2 && x <= rect.r + 2 && y >= rect.t - 2 && y <= rect.b + 2
    && width > 0 && width <= (rect.r - rect.l) * 1.15 && height > 0 && height <= (rect.b - rect.t) * 1.6;
}

function tableSlots(table: PptxTable, bounds: PptxBounds, ordinal: number): TableSlots | undefined {
  const { num_rows: rows, num_cols: columns, table_cells: cells } = table.data;
  if (rows < 1 || columns < 1 || bounds.l >= bounds.r || bounds.t >= bounds.b) return undefined;
  const x = tableEdges(bounds.l, bounds.r, columns, table.columnWidths), y = tableEdges(bounds.t, bounds.b, rows, table.rowHeights);
  const native = new Map<number, IndexedCell>(), merged: IndexedCell[] = [];
  for (const [ordinal, cell] of cells.entries()) {
    const { start_row_offset_idx: row, start_col_offset_idx: column, row_span: rowSpan, col_span: colSpan } = cell;
    const bottom = Math.min(rows, row + (rowSpan || 1)), right = Math.min(columns, column + (colSpan || 1));
    if (row < 0 || column < 0 || bottom <= row || right <= column) continue;
    const entry = { cell, row, column, bottom, right, ordinal };
    native.set(row * columns + column, entry);
    if (bottom > row + 1 || right > column + 1) merged.push(entry);
  }
  return { table, ordinal, x, y, columns, bounds, native, merged };
}

function edgeIndex(edges: number[], zero: number, inclusive: boolean): number {
  let low = 0, high = edges.length;
  while (low < high) {
    const middle = Math.floor((low + high) / 2), value = edges[middle]!;
    if (value < zero || inclusive && value === zero) low = middle + 1;
    else high = middle;
  }
  return low;
}

function* matchingSlots(slots: TableSlots, box: Rect, formula: boolean): IterableIterator<Slot> {
  const { table, ordinal, x, y, columns, native } = slots;
  const cx = (box.l + box.r) / 2, cy = (box.t + box.b) / 2;
  const top = Math.max(0, edgeIndex(y, cy - 2, false) - 1), bottom = Math.min(y.length - 1, edgeIndex(y, cy + 2, true));
  const left = Math.max(0, edgeIndex(x, cx - 2, false) - 1), right = Math.min(x.length - 1, edgeIndex(x, cx + 2, true));
  if (bottom <= top || right <= left) return;
  const merged = slots.merged.filter(entry => entry.bottom > top && entry.row < bottom && entry.right > left && entry.column < right);
  function owner(row: number, column: number): IndexedCell | undefined {
    let current = native.get(row * columns + column);
    for (const entry of merged) {
      if (entry.row <= row && entry.bottom > row && entry.column <= column && entry.right > column
        && (!current || current.ordinal < entry.ordinal)) current = entry;
    }
    return current;
  }
  function matched(row: number, column: number, bottom: number, right: number, cell?: PptxTableCell): Slot | undefined {
    if (cell) {
      const value = (cell.rawText ?? cell.text).trim();
      if (value && value !== IMAGE_CELL_MARKER) return undefined;
    }
    const rect = { l: x[column]!, r: x[right]!, t: y[row]!, b: y[bottom]! };
    return fits(box, rect) || formula && formulaFits(box, rect) ? { table, cell, row, column, rect, key: `${ordinal}:${row}:${column}` } : undefined;
  }
  for (const entry of merged) {
    if (owner(entry.row, entry.column) !== entry) continue;
    const match = matched(entry.row, entry.column, entry.bottom, entry.right, entry.cell);
    if (match) yield match;
  }
  for (let row = top; row < bottom; row++) for (let column = left; column < right; column++) {
    const entry = owner(row, column);
    if (entry && (entry.right !== column + 1 || entry.bottom !== row + 1 || entry.row !== row || entry.column !== column)) continue;
    const match = matched(row, column, row + 1, column + 1, entry?.cell);
    if (match) yield match;
  }
}

export function fillPptxTableCells(structure: Pick<PptxStructure, 'texts' | 'tables'>,
  equationPreviews?: ReadonlyMap<PptxText, string>, reconstructLegacyRows = false): { filled: number; sources: string[] } {
  const candidates: (PositionedTableText & { prov: PptxProvenance })[] = [], pageSlots = new Map<number, TableSlots[]>();
  for (const item of structure.texts) {
    if (item.occluded) continue;
    const text = item.text.trim(), prov = item.prov[0], box = prov?.bbox;
    if (!text || [...text].length > 500 || item.prov.length !== 1 || !box || box.coord_origin !== 'TOPLEFT'
      || item.content_layer !== 'body' || !FILLABLE_LABELS.has(item.label)) continue;
    candidates.push({ item, text, prov, box, formula: isTableFormula(text) || item.label.toLowerCase() === 'formula' });
    if (!pageSlots.has(prov.page_no)) pageSlots.set(prov.page_no, []);
  }
  for (const [ordinal, table] of structure.tables.entries()) {
    const prov = table.prov[0], bounds = prov?.bbox;
    if (table.geometryTrusted === false || !bounds || bounds.coord_origin !== 'TOPLEFT') continue;
    const slots = pageSlots.get(prov.page_no);
    if (!slots) continue;
    const indexed = tableSlots(table, bounds, ordinal);
    if (indexed) slots.push(indexed);
  }
  let filled = 0;
  const sources: string[] = [], assigned = new Set<PptxText>();
  if (reconstructLegacyRows && candidates.some(({ item }) => item.formulaColumnRows)) {
    const owned = new Map<TableSlots, PositionedTableText[]>(), ambiguous = new Set<TableSlots>();
    for (const candidate of candidates) {
      const { box, prov } = candidate, x = (box.l + box.r) / 2, y = (box.t + box.b) / 2;
      const owners = pageSlots.get(prov.page_no)!.filter(({ bounds }) =>
        x >= bounds.l && x <= bounds.r && y >= bounds.t && y <= bounds.b);
      if (owners.length > 1) for (const owner of owners) ambiguous.add(owner);
      if (owners.length !== 1) continue;
      const owner = owners[0]!, list = owned.get(owner) ?? [];
      if (!list.length) owned.set(owner, list);
      list.push(candidate);
    }
    for (const [slots, texts] of owned) {
      if (ambiguous.has(slots) || !texts.some(({ item }) => item.formulaColumnRows)) continue;
      const result = reconstructTableOverlays(slots.table, slots.x, slots.y, texts, equationPreviews);
      if (!result) continue;
      filled += (slots.table.formulaCells ?? 0) + (slots.table.labelCells ?? 0);
      for (const item of result) { assigned.add(item); sources.push(item.self_ref); }
    }
  }
  const associations = new Map<string, { slot: Slot; item: PptxText; text: string; box: Rect; formula: boolean } | null>();
  for (const candidate of candidates) {
    if (assigned.has(candidate.item)) continue;
    let match: Slot | undefined, ambiguous = false;
    findMatch: for (const table of pageSlots.get(candidate.prov.page_no)!) {
      if (table.table.geometryTrusted === false) continue;
      for (const slot of matchingSlots(table, candidate.box, candidate.formula)) {
        if (match) { ambiguous = true; break findMatch; }
        match = slot;
      }
    }
    if (match && !ambiguous) associations.set(match.key, associations.has(match.key) ? null : { slot: match, ...candidate });
  }
  for (const entry of associations.values()) {
    if (!entry) continue;
    const { slot, item, text, box, formula } = entry;
    const { table, row, column, rect } = slot;
    const cell = slot.cell ?? tableCell(row, column, '', 1, 1, { column_header: false, fillable: false });
    if (!slot.cell) table.data.table_cells.push(cell);
    Object.assign(cell, tableCellReading(text), { associationConfidence: fits(box, rect) ? 'geometry-contained-unique' : 'geometry-center-unique' });
    const source = item.self_ref;
    if (source) {
      cell.sourceObject ??= source;
      cell.textSource = source;
      if (formula) cell.formulaSource = source;
      sources.push(source);
      const key = formula ? 'formulaSources' : 'labelSources';
      (table[key] ??= []).push(source);
    }
    const picture = formula && equationPreviews?.get(item);
    if (picture) (table.formulaPreviews ??= []).push({ row, column, picture });
    assigned.add(item);
    const counter = formula ? 'formulaCells' : 'labelCells';
    table[counter] = (table[counter] ?? 0) + 1;
    filled++;
  }
  for (const { item, formula, box, prov } of candidates) {
    if (!formula || assigned.has(item)) continue;
    const containingTables = pageSlots.get(prov.page_no)!.filter(slot => fits(box, slot.bounds));
    if (containingTables.length !== 1) continue;
    const { table } = containingTables[0]!;
    (table.formulaOverlaySources ??= []).push(item.self_ref);
  }
  for (const table of structure.tables) annotateTableSemantics(table);
  return { filled, sources };
}
