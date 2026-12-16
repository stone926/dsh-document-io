import type { Rectangle, WorkbookIR, WorksheetAutoFilter, WorksheetIR } from '../grid-types.js';

export interface SheetHiddenMeta {
  isHiddenSheet: boolean;
  hiddenRows: ReadonlySet<number>;
  hiddenColumns: readonly { first: number; last: number }[];
  defaultRowsHidden: boolean;
  defaultColumnsHidden: boolean;
  filterDataRows?: { firstRow: number; lastRow: number };
  hiddenDrawingCount: number;
}

function parseAutoFilterRows(autoFilter: unknown): { firstRow: number; lastRow: number } | undefined {
  if (!autoFilter || typeof autoFilter !== 'object') return undefined;
  const rec = autoFilter as WorksheetAutoFilter;
  if (!rec.savedCriteriaPresent || typeof rec.range !== 'string') return undefined;
  const match = /^([A-Z]+)([1-9]\d*)(?::([A-Z]+)([1-9]\d*))?$/iu.exec(rec.range.trim());
  if (!match) return undefined;
  const start = Number(match[2]);
  const end = match[4] ? Number(match[4]) : start;
  return end > start ? { firstRow: start + 1, lastRow: end } : undefined;
}

export function sheetHiddenMeta(sheet: WorksheetIR | undefined): SheetHiddenMeta {
  const isHiddenSheet = Boolean(sheet?.state && sheet.state !== 'visible');
  const hiddenRows = new Set<number>();
  for (const item of sheet?.hiddenRows ?? []) {
    if (typeof item === 'number' && Number.isSafeInteger(item) && item > 0) hiddenRows.add(item);
    else if (item && typeof item === 'object' && 'first' in item && 'last' in item) {
      const { first, last } = item as { first: number; last: number };
      for (let r = first; r <= last && hiddenRows.size < 200_000; r++) hiddenRows.add(r);
    }
  }
  const hiddenColumns: { first: number; last: number }[] = [];
  for (const item of sheet?.hiddenColumns ?? []) {
    if (typeof item === 'number' && Number.isSafeInteger(item) && item > 0) {
      hiddenColumns.push({ first: item, last: item });
    } else if (item && typeof item === 'object' && 'first' in item && 'last' in item) {
      const { first, last } = item as { first: number; last: number };
      if (Number.isSafeInteger(first) && Number.isSafeInteger(last) && first > 0 && last >= first) {
        hiddenColumns.push({ first, last });
      }
    }
  }
  let hiddenDrawingCount = 0;
  for (const object of sheet?.objects ?? []) {
    for (const item of object.drawing?.textShapes ?? []) if (item.hidden) hiddenDrawingCount++;
    for (const item of object.drawing?.pictures ?? []) if (item.hidden) hiddenDrawingCount++;
    for (const item of object.drawing?.charts ?? []) if (item.hidden) hiddenDrawingCount++;
    for (const item of object.drawing?.diagrams ?? []) if (item.hidden) hiddenDrawingCount++;
  }
  return {
    isHiddenSheet,
    hiddenRows,
    hiddenColumns,
    defaultRowsHidden: sheet?.defaultRowsHidden === true,
    defaultColumnsHidden: sheet?.defaultColumnsHidden === true,
    filterDataRows: parseAutoFilterRows(sheet?.autoFilter),
    hiddenDrawingCount,
  };
}

export function rowHiddenKind(meta: SheetHiddenMeta, row: number): 'filtered' | 'hidden' | undefined {
  if (!meta.hiddenRows.has(row)) return undefined;
  if (meta.filterDataRows && row >= meta.filterDataRows.firstRow && row <= meta.filterDataRows.lastRow) {
    return 'filtered';
  }
  return 'hidden';
}

export function isColHidden(meta: SheetHiddenMeta, col: number): boolean {
  if (meta.defaultColumnsHidden) return true;
  for (const span of meta.hiddenColumns) {
    if (col >= span.first && col <= span.last) return true;
  }
  return false;
}

export function countHiddenColumnsInBox(meta: SheetHiddenMeta, box: Rectangle): number {
  let count = 0;
  for (let col = box.firstCol; col <= box.lastCol; col++) {
    if (isColHidden(meta, col)) count++;
  }
  return count;
}

export function workbookHiddenSummary(book: WorkbookIR, singleSheet?: string): {
  count: number;
  summary?: string;
} {
  let hiddenSheets = 0, hiddenRows = 0, hiddenCols = 0, hiddenDrawings = 0;
  for (const sheet of book.sheets ?? []) {
    if (singleSheet !== undefined && sheet.name !== singleSheet) continue;
    const meta = sheetHiddenMeta(sheet);
    if (meta.isHiddenSheet) {
      hiddenSheets++;
      continue;
    }
    hiddenRows += meta.hiddenRows.size;
    for (const span of meta.hiddenColumns) hiddenCols += span.last - span.first + 1;
    hiddenDrawings += meta.hiddenDrawingCount;
  }
  const count = hiddenSheets + hiddenRows + hiddenCols + hiddenDrawings;
  if (!count) return { count: 0 };
  const parts: string[] = [];
  if (hiddenSheets) parts.push(`${hiddenSheets} hidden sheet${hiddenSheets === 1 ? '' : 's'}`);
  if (hiddenRows) parts.push(`${hiddenRows} hidden row${hiddenRows === 1 ? '' : 's'}`);
  if (hiddenCols) parts.push(`${hiddenCols} hidden col${hiddenCols === 1 ? '' : 's'}`);
  if (hiddenDrawings) parts.push(`${hiddenDrawings} hidden drawing${hiddenDrawings === 1 ? '' : 's'}`);
  return { count, summary: parts.join(', ') };
}
