import type { ResourceAlert } from './resource-types.js';
import { cellPicture, drawingPictures, portablePicture, worksheetImageLine, worksheetImageMarker, type WorksheetImageLine } from './xlsx/worksheet-images.js';
import { highlighted, slideInlineTokens } from './office/office-highlights.js';
import { objectCaption } from './office/object-caption.js';
import { annotationLine, conditionalLines, formatOperator, pivotLines } from './xlsx/worksheet-annotations.js';
import { portableDiagrams, worksheetDrawings } from './xlsx/worksheet-drawings.js';
import { annotationPieces } from './resource-projection-utils.js';
import type { WorkbookCell, WorkbookIR, WorksheetIR, WorksheetObject, TableIR, TableCell, Rectangle, GridLimits, GridOptions,
  GridLocation, LineBlock, WorksheetDrawingAnchor, WorksheetReading } from './grid-types.js';
import { DEFAULT_CONFIG } from './config.js';
import { DocumentError } from './errors.js';
import { hasMergedFollowerContent, hasStoredValue, quoteCell, quotedTextRecord, worksheetCellPortable, worksheetCellRecord, worksheetPortableValue } from './cell-records.js';
import { mergeSweep } from './merge-sweep.js';
import { columnSlots, renderTableRecords, tableVisibleText, wrappedCells } from './table-records.js';
import { markdownTableCell, markdownTableRow, markdownTableSeparator, publicTableId, tableCellText, tableContextRows, tableHeaderLayout, tableVisualWarnings, TABLE_MARKDOWN_CONTRACT, TABLE_GRID_CONTRACT } from './table-semantics.js';
import { displayRoute } from './resource-uri.js';
import { tableOutlines } from './office/outline-reading.js';
import { compactScripts } from './office/office-scripts.js';
import { tableFormulaCases } from './office/formula-cases.js';
import { chartPreview, chartReading, hasChartMatrix, portableChart, TABLE_PREVIEW_BYTES, TABLE_PREVIEW_ROWS } from './office/chart-reading.js';
import { chartLookupValue, parseChartFormulaRange } from './office/ooxml-charts.js';
import { worksheetRangeSegment } from './selection.js';
import { RECALCULATED_WORKBOOK, worksheetAuditRoute, worksheetCellRoute, worksheetChartRoute, worksheetDataRoute } from './xlsx/workbook-routes.js';
import { isColHidden, rowHiddenKind, sheetHiddenMeta, type SheetHiddenMeta } from './xlsx/workbook-hidden.js';

interface GridRecord { row: number; col: number; cell: WorkbookCell | TableCell; text?: string }
interface GridMerge extends Rectangle { anchor: string; range: string; raw: import('./grid-types.js').WorkbookMerge | TableCell }
interface ProjectedSheet { name: string; id: string; index: number; sheet?: WorksheetIR; table?: TableIR; box: Rectangle | null;
  records: Map<string, GridRecord>; merges: GridMerge[]; auditCells: (WorkbookCell | TableCell)[]; expanded: boolean; deferredAfter?: number }

export const GRID_DEFAULTS = Object.freeze({
  maxCellCharacters: DEFAULT_CONFIG.readMaxLineLength,
  maxViewBytes: DEFAULT_CONFIG.maxArtifactBytes,
  maxRangeCells: DEFAULT_CONFIG.maxRangeCells,
  maxSelectedCells: Number.MAX_SAFE_INTEGER,
  maxMergeChecks: Number.MAX_SAFE_INTEGER,
  maxAuditBytes: DEFAULT_CONFIG.maxArtifactBytes,
});
const own = (object: object, key: PropertyKey) => Object.prototype.hasOwnProperty.call(object, key);
const positive = (n: unknown): n is number => Number.isSafeInteger(n) && typeof n === 'number' && n > 0;
function failure(message: string, large = false): never {
  throw new DocumentError(large ? 'DOCUMENT_TOO_LARGE' : 'DOCUMENT_WORKER_PROTOCOL', message,
    { stage: 'project-grid', reason: large ? 'grid-budget-exceeded' : 'grid-invalid' });
}
export function gridPolicy(options: GridOptions): GridLimits & GridOptions {
  return policy(options);
}
function policy(options: GridOptions): GridLimits & GridOptions {
  const result = { ...GRID_DEFAULTS, ...Object.fromEntries(Object.entries(options).filter(([, v]) => v !== undefined)) };
  for (const key of Object.keys(GRID_DEFAULTS)) if (!positive(result[key as keyof GridLimits])) throw new TypeError(`${key} must be a positive integer`);
  if (options.maxLineChars !== undefined && !positive(options.maxLineChars)) {
    throw new TypeError('Cell preview and line limits must be positive safe integers.');
  }
  return result;
}

export function columnName(number: number) {
  if (!positive(number) || number > 16384) failure('Invalid worksheet column.');
  let name = '';
  while (number) { number--; name = String.fromCharCode(65 + number % 26) + name; number = Math.floor(number / 26); }
  return name;
}
export function parseAddress(address: unknown) {
  const match = typeof address === 'string' && /^\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})$/.exec(address);
  if (!match) failure('Invalid worksheet address.');
  let col = 0;
  for (const ch of match[1]!.toUpperCase()) col = col * 26 + ch.charCodeAt(0) - 64;
  const row = Number(match[2]);
  if (col > 16384 || row > 1048576) failure('Worksheet address exceeds Excel bounds.');
  return { col, row };
}
export function parseRange(range: unknown) {
  if (typeof range !== 'string' || range.length > 40) failure('Use a closed worksheet rectangle.');
  const parts = range.split(':');
  if (parts.length > 2) failure('Use a single worksheet rectangle.');
  const first = parseAddress(parts[0]), last = parseAddress(parts.at(-1));
  if (first.row > last.row || first.col > last.col) failure('Worksheet rectangle endpoints are reversed.');
  return { firstRow: first.row, firstCol: first.col, lastRow: last.row, lastCol: last.col };
}
function address(row: number, col: number) { return `${columnName(col)}${row}`; }
function rangeName(box: Rectangle, worksheet = true) {
  return worksheet ? `${address(box.firstRow, box.firstCol)}:${address(box.lastRow, box.lastCol)}`
    : `r${box.firstRow}c${box.firstCol}:r${box.lastRow}c${box.lastCol}`;
}
function contains(box: Rectangle, row: number, col: number) { return box.firstRow <= row && row <= box.lastRow && box.firstCol <= col && col <= box.lastCol; }
function intersect(a: Rectangle, b: Rectangle) {
  const box = { firstRow: Math.max(a.firstRow, b.firstRow), firstCol: Math.max(a.firstCol, b.firstCol),
    lastRow: Math.min(a.lastRow, b.lastRow), lastCol: Math.min(a.lastCol, b.lastCol) };
  return box.firstRow <= box.lastRow && box.firstCol <= box.lastCol ? box : null;
}
export function worksheetMergeLayout(area: Rectangle) {
  return (area.lastRow - area.firstRow + 1) * (area.lastCol - area.firstCol + 1) <= 10_000
    && area.lastRow <= 100_000 && area.lastCol <= 1_024;
}
export function worksheetDrawingInRange(drawing: { range?: string }, range?: Rectangle) {
  return !range || !!drawing.range && !!intersect(range, parseRange(drawing.range));
}
export function worksheetObjectNeedsDiagnostic(object: WorksheetObject) {
  return !['shape-text', 'picture-anchors', 'shape-text-and-picture-anchors', 'chart-data', 'drawing-content', 'interpreted-via-comments', 'embedded-document', 'table-metadata', 'pivot-metadata', 'empty'].includes(object.coverage);
}
function worksheetObjectsInRange(objects: WorksheetObject[] | undefined, range: Rectangle) {
  return objects?.map(object => {
    if (!object.drawing) return object;
    const { inventory } = object.drawing;
    const pictures = object.drawing.pictures?.filter(picture => worksheetDrawingInRange(picture, range));
    const charts = object.drawing.charts?.filter(chart => worksheetDrawingInRange(chart, range));
    const diagrams = object.drawing.diagrams?.filter(diagram => worksheetDrawingInRange(diagram, range));
    return {
      ...object,
      drawing: {
        part: object.drawing.part,
        ...(inventory && { inventory: { ...inventory, outsideSelection: inventory.ranges.reduce(
          (count, anchor) => count + Number(!worksheetDrawingInRange({ range: anchor ?? undefined }, range)), 0) } }),
        textShapes: (object.drawing.textShapes ?? []).filter(shape => worksheetDrawingInRange(shape, range)),
        ...(pictures?.length ? { pictures } : {}),
        ...(charts?.length ? { charts } : {}),
        ...(diagrams?.length ? { diagrams } : {}),
      },
    };
  });
}
function exceedsArea(box: Rectangle, limit: number): boolean {
  return box.lastRow - box.firstRow + 1 > Math.floor(limit / (box.lastCol - box.firstCol + 1));
}
function checkArea(box: Rectangle | null, limit: number) {
  if (box && exceedsArea(box, limit)) failure('Selection area exceeds the grid budget; choose a smaller closed range.', true);
}
function includeExtent(box: Rectangle | null, firstRow: number, firstCol: number, lastRow = firstRow, lastCol = firstCol): Rectangle {
  if (!box) return { firstRow, firstCol, lastRow, lastCol };
  box.firstRow = Math.min(box.firstRow, firstRow);
  box.firstCol = Math.min(box.firstCol, firstCol);
  box.lastRow = Math.max(box.lastRow, lastRow);
  box.lastCol = Math.max(box.lastCol, lastCol);
  return box;
}
export function worksheetDetailExtent(sheet: WorksheetIR, cellRange?: string) {
  const range = sheet.contentRange ?? cellRange;
  let extent = range ? parseRange(range) : null;
  for (const object of sheet.objects ?? []) {
    for (const shape of object.drawing?.textShapes ?? []) {
      if (shape.range) {
        const { firstRow, firstCol, lastRow, lastCol } = parseRange(shape.range);
        extent = includeExtent(extent, firstRow, firstCol, lastRow, lastCol);
      }
    }
    for (const picture of object.drawing?.pictures ?? []) {
      if (picture.range) {
        const { firstRow, firstCol, lastRow, lastCol } = parseRange(picture.range);
        extent = includeExtent(extent, firstRow, firstCol, lastRow, lastCol);
      }
    }
    for (const chart of object.drawing?.charts ?? []) {
      if (chart.range) {
        const { firstRow, firstCol, lastRow, lastCol } = parseRange(chart.range);
        extent = includeExtent(extent, firstRow, firstCol, lastRow, lastCol);
      }
    }
  }
  return extent;
}
function withinSelectedBudget(cells: readonly GridRecord[], merges: readonly { area: Rectangle }[], limit: number) {
  const totalRecords = cells.length + merges.length;
  if (totalRecords <= limit) return { keptRows: Number.MAX_SAFE_INTEGER, deferred: false };
  const rows = cells.map(cell => cell.row);
  for (const { area } of merges) rows.push(area.firstRow);
  rows.sort((a, b) => a - b);
  const keptRows = rows[limit - 1]!;
  return { keptRows, deferred: keptRows < rows.at(-1)! };
}

function workbookSheets(raw: WorkbookIR, options: GridLimits & GridOptions): { sheets: ProjectedSheet[]; selection: import('./grid-types.js').Selection; deferred: string[]; trimmed: { name: string; count: number; contentRange?: string; storedRange?: string }[] } {
  if (!raw || !Array.isArray(raw.sheets)) failure('Expected canonical workbook IR.');
  const selected = options.selection ?? raw.selection ?? {};
  if (!selected || typeof selected !== 'object' || Array.isArray(selected) || Object.keys(selected).some(key => !['sheet', 'range'].includes(key))) throw new TypeError('Invalid workbook selection.');
  if (selected.range !== undefined && !selected.sheet) throw new TypeError('A range requires a sheet.');
  if (selected.sheet !== undefined && (typeof selected.sheet !== 'string' || !selected.sheet)) throw new TypeError('Sheet must be an exact nonempty name.');
  if (selected.sheet !== undefined && !raw.sheets.some(sheet => sheet.name === selected.sheet)) throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'Worksheet not found.', { reason: 'sheet-not-found' });
  const sheets: ProjectedSheet[] = [], names = new Set<string>();
  const windowed: string[] = [], trimmed: { name: string; count: number; contentRange?: string; storedRange?: string }[] = [];
  for (const [sheetPosition, sheet] of raw.sheets.entries()) {
    if (!sheet || typeof sheet.name !== 'string' || names.has(sheet.name)) failure('Invalid or duplicate worksheet identity.');
    names.add(sheet.name);
    if (selected.sheet !== undefined && sheet.name !== selected.sheet) continue;
    if (!Array.isArray(sheet.cells ?? [])) failure('Invalid worksheet cells.');
    if (!Array.isArray(sheet.merges ?? [])) failure('Invalid or excessive worksheet merges.');
    const sheetIndex = sheetPosition + 1;
    const requested = selected.range ? parseRange(selected.range) : sheet.selectedRange ? parseRange(sheet.selectedRange) : null;
    if (requested && sheet.selectedRange) {
      const available = parseRange(sheet.selectedRange);
      if (!contains(available, requested.firstRow, requested.firstCol) || !contains(available, requested.lastRow, requested.lastCol)) {
        failure('Requested range exceeds the canonical selection; parse this selection first.');
      }
    }
    const cells = sheet.cells ?? [], mergeRecords = sheet.merges ?? [];
    const coordinates: GridRecord[] = [];
    for (const cell of cells) {
      const { row, col } = parseAddress(cell.address);
      if (!requested || contains(requested, row, col)) coordinates.push({ row, col, cell });
    }
    const selectedMerges = mergeRecords.map(merge => ({ merge, area: parseRange(merge.range) }))
      .filter(({ area }) => !requested || intersect(requested, area));
    const classified = withinSelectedBudget(coordinates, selectedMerges, options.maxSelectedCells);
    const records = new Map<string, GridRecord>(), merges: GridMerge[] = [], auditCells: WorkbookCell[] = [];
    let extent: Rectangle | null = null;
    for (const entry of coordinates) {
      if (entry.row > classified.keptRows) continue;
      const key = `${entry.row}:${entry.col}`;
      if (records.has(key)) failure('Duplicate stored cell address.');
      records.set(key, entry);
      extent = includeExtent(extent, entry.row, entry.col);
    }
    for (const { merge, area } of selectedMerges) {
      if (area.firstRow > classified.keptRows) continue;
      const anchor = parseAddress(merge.anchor ?? address(area.firstRow, area.firstCol));
      if (anchor.row !== area.firstRow || anchor.col !== area.firstCol) failure('Merge anchor is not its top left cell.');
      merges.push({ ...area, anchor: address(anchor.row, anchor.col), range: merge.range, raw: merge });
      extent = includeExtent(extent, anchor.row, anchor.col);
      if (worksheetMergeLayout(area)) {
        extent = includeExtent(extent, Math.min(area.lastRow, classified.keptRows), area.lastCol);
      }
    }
    if (!selected.range && extent && sheet.contentRange) {
      const content = parseRange(sheet.contentRange);
      extent = { ...extent, lastRow: Math.min(extent.lastRow, content.lastRow), lastCol: Math.min(extent.lastCol, content.lastCol) };
    }
    if (Number.isSafeInteger(sheet.trimmedStyleOnlyBlankCells) && sheet.trimmedStyleOnlyBlankCells! > 0) trimmed.push({ name: sheet.name,
      count: sheet.trimmedStyleOnlyBlankCells!, contentRange: sheet.contentRange, storedRange: sheet.storedRange });
    if (classified.deferred) {
      windowed.push(sheet.name);
      if (extent) extent = { ...extent, lastRow: Math.min(extent.lastRow, classified.keptRows) };
      if (requested && extent) extent = intersect(extent, requested) ?? extent;
    }
    const box = requested ?? extent;
    checkArea(requested, options.maxRangeCells);
    if (box) for (const entry of records.values()) if (contains(box, entry.row, entry.col)) auditCells.push(entry.cell as WorkbookCell);
    const scoped = requested && selected.range !== sheet.selectedRange
      ? { ...sheet, objects: worksheetObjectsInRange(sheet.objects, requested) } : sheet;
    sheets.push({ name: sheet.name, sheet: scoped, box, records, merges, auditCells, index: sheetIndex,
      id: `sheet:${sheetIndex}`, expanded: sheet.expanded !== false,
      ...(classified.deferred ? { deferredAfter: classified.keptRows } : {}) });
  }
  return { sheets, selection: selected, deferred: windowed, trimmed };
}

function repairTableSpans(records: Map<string, GridRecord>, merges: GridMerge[], name: string): string[] {
  const accepted: GridMerge[] = [];
  const sorted = [...merges].sort((a, b) => (b.lastRow - b.firstRow + 1) * (b.lastCol - b.firstCol + 1)
    - (a.lastRow - a.firstRow + 1) * (a.lastCol - a.firstCol + 1) || a.firstRow - b.firstRow || a.firstCol - b.firstCol);
  let folded = 0, empty = 0, duplicates = 0, demoted = 0;
  const fold = (owner: GridMerge, follower: GridRecord) => {
    const text = follower.text ?? '';
    if (!text.trim()) { empty++; return; }
    const anchor = records.get(`${owner.firstRow}:${owner.firstCol}`)!;
    const original = anchor.cell as TableCell, covered = follower.cell as TableCell;
    if (covered.sourceObject && covered.sourceObject === original.sourceObject
      && covered.text === original.text && covered.rawText === original.rawText && covered.formulaSource === original.formulaSource
      && !covered.visualOnly && !covered.imageSources?.length && !covered.readingAtoms?.length) {
      duplicates++;
      return;
    }
    anchor.text = anchor.text ? `${anchor.text}\n${text}` : text;
    folded++;
  };
  for (const merge of sorted) {
    const key = `${merge.firstRow}:${merge.firstCol}`;
    const owner = accepted.find(item => contains(item, merge.firstRow, merge.firstCol));
    if (owner) {
      fold(owner, records.get(key)!);
      records.delete(key);
      continue;
    }
    if (accepted.some(item => Boolean(intersect(item, merge)))) { demoted++; continue; }
    accepted.push(merge);
  }
  for (const [key, record] of [...records]) {
    const owner = accepted.find(item => contains(item, record.row, record.col));
    if (!owner) continue;
    const anchorKey = `${owner.firstRow}:${owner.firstCol}`;
    if (key === anchorKey) continue;
    fold(owner, record);
    records.delete(key);
  }
  merges.length = 0; merges.push(...accepted);
  if (!folded && !empty && !duplicates && !demoted) return [];
  return [`TABLE_SPAN_OVERLAP_REPAIRED: ${name} reported overlapping table span anchors; ${folded} covered cell text(s) were folded into the enclosing anchor, ${empty} empty and ${duplicates} proven duplicate covered cell(s) were skipped, and ${demoted} conflicting span(s) were demoted to single cells. Table-local coordinates are a best-effort repair; verify against the page image.`];
}

function tableCellPosition(cell: TableCell) {
  return { row: cell.row ?? (cell.start_row_offset_idx ?? NaN) + 1, col: cell.col ?? (cell.start_col_offset_idx ?? NaN) + 1,
    rowSpan: cell.rowSpan ?? cell.row_span ?? 1, colSpan: cell.colSpan ?? cell.col_span ?? 1 };
}

function tableStructureIssues(table: TableIR): string[] {
  const data = table.data ?? table;
  const rows = data.num_rows ?? data.rowCount, cols = data.num_cols ?? data.colCount;
  if (!positive(rows) || !positive(cols) || rows < 2 || cols < 2 || rows * cols > 500_000) return [];
  const cells = data.table_cells ?? data.cells ?? [], indexed = new Map<string, TableCell>();
  for (const cell of cells) {
    const { row, col } = tableCellPosition(cell);
    indexed.set(`${row}:${col}`, cell);
  }
  const value = (row: number, col: number) => indexed.get(`${row}:${col}`)?.text.trim() ?? '';
  if (!/^(序号|编号|no\.?|serial(?: number)?|#)$/i.test(value(1, 1))) return [];
  const textLines = (text: string) => text.split(/\r\n?|\n/).map(line => line.trim()).filter(Boolean);
  const completeColumn = (row: number, col: number, count: number) => {
    for (let offset = 0; offset < count; offset++) if (!value(row + offset, col)) return false;
    return true;
  };
  const affected: number[] = [];
  for (let row = 2; row <= rows; row++) {
    const serial = indexed.get(`${row}:1`);
    if (!serial) continue;
    const lines = textLines(serial.text);
    if (lines.length < 2 || !lines.every(line => /^\d+(?:[-./]\d+)*$/.test(line))) continue;
    const { rowSpan } = tableCellPosition(serial);
    for (let col = 2; col <= cols; col++) {
      const alignedLines = textLines(value(row, col)).length === lines.length;
      const alignedRows = rowSpan === lines.length && completeColumn(row, col, rowSpan);
      if (alignedLines || alignedRows) {
        affected.push(row);
        break;
      }
    }
  }
  if (!affected.length) return [];
  const shown = affected.slice(0, 12).join(', '), remaining = affected.length - 12;
  return [`serials for multiple source rows may share one cell at row(s) ${shown}${remaining > 0 ? ` … (+${remaining} more)` : ''}`];
}

export function ensureTableDimensions(table: TableIR): TableIR {
  const data = table?.data ?? table;
  if (!data || (positive(data.num_rows ?? data.rowCount) && positive(data.num_cols ?? data.colCount))) return table;
  const cells = data.table_cells ?? data.cells ?? [];
  let rows = 0, cols = 0;
  for (const cell of cells) {
    const { row, col, rowSpan, colSpan } = tableCellPosition(cell);
    if (![row, col, rowSpan, colSpan].every(positive)) continue;
    rows = Math.max(rows, row + rowSpan - 1);
    cols = Math.max(cols, col + colSpan - 1);
  }
  return { ...table, data: { ...data, num_rows: rows, num_cols: cols } };
}

export function tableSheet(table: TableIR, options: GridLimits & GridOptions, warnings: string[] = []): ProjectedSheet {
  const data = table?.data ?? table;
  const rows = data?.num_rows ?? data?.rowCount, cols = data?.num_cols ?? data?.colCount;
  if (!positive(rows) || !positive(cols)) failure('Invalid Document table dimensions.');
  const cells = data.table_cells ?? data.cells;
  if (!Array.isArray(cells) || cells.length > options.maxSelectedCells) failure('Invalid or excessive Document table cells.');
  const records = new Map<string, GridRecord>(), merges: GridMerge[] = [];
  const box = { firstRow: 1, firstCol: 1, lastRow: rows, lastCol: cols };
  checkArea(box, options.maxRangeCells);
  for (const cell of cells) {
    const { row, col, rowSpan, colSpan } = tableCellPosition(cell);
    if (![row, col, rowSpan, colSpan].every(positive) || row + rowSpan - 1 > rows || col + colSpan - 1 > cols || typeof cell.text !== 'string') failure('Invalid Document table anchor or span.');
    const key = `${row}:${col}`;
    if (records.has(key)) failure('Duplicate Document table anchor.');
    records.set(key, { row, col, cell, text: tableCellText(cell) });
    if (rowSpan > 1 || colSpan > 1) {
      const area = { firstRow: row, firstCol: col, lastRow: row + rowSpan - 1, lastCol: col + colSpan - 1 };
      merges.push({ ...area, anchor: `r${row}c${col}`, range: rangeName(area, false), raw: cell });
    }
  }
  warnings.push(...repairTableSpans(records, merges, publicTableId(table, options.tableId)));
  return { name: publicTableId(table, options.tableId), id: publicTableId(table, options.tableId),
    table, box, records, merges, auditCells: cells, index: 1, expanded: true };
}

function cellRecordLimit(options: GridLimits & GridOptions) {
  const width = options.maxLineChars ?? 2000;
  return Math.min(options.maxCellCharacters, width > 64 ? width - 64 : width);
}

function hiddenRuns(items: readonly unknown[], render: (value: number) => string, path: string) {
  const ranges: [number, number][] = [];
  for (const item of items) {
    if (positive(item)) ranges.push([item, item]);
    else if (item && typeof item === 'object' && 'first' in item && 'last' in item
      && positive(item.first) && positive(item.last) && item.first <= item.last) {
      ranges.push([item.first, item.last]);
    }
  }
  ranges.sort((a, b) => a[0] - b[0]);
  const runs: [number, number][] = [];
  for (const range of ranges) {
    const previous = runs.at(-1);
    if (previous && previous[1] + 1 >= range[0]) previous[1] = Math.max(previous[1], range[1]);
    else runs.push(range);
  }
  const shown = runs.slice(0, 12).map(([first, last]) => first === last
    ? render(first) : `${render(first)}-${render(last)}`);
  return shown.join(',') + (runs.length > 12 ? ` +${runs.length - 12} more (${path})` : '');
}

function summarizeAutoFilter(filter: unknown): string | undefined {
  if (!filter || typeof filter !== 'object') return undefined;
  const rec = filter as import('./grid-types.js').WorksheetAutoFilter;
  const cols = rec.columns;
  if (!Array.isArray(cols) || !cols.length) return undefined;
  const parts: string[] = [];
  for (const col of cols.slice(0, 6)) {
    const label = col.column ?? `column ${col.colId + 1}`;
    if (col.values?.length || col.blank) {
      const items = [
        ...(col.values ?? []).slice(0, 4).map(v => quoteCell(v)),
        ...(col.blank ? ['(blank)'] : []),
      ];
      const more = (col.values?.length ?? 0) > 4 ? ` +${col.values!.length - 4}` : '';
      parts.push(`${label} in [${items.join(', ')}${more}]`);
    } else if (col.custom?.length) {
      const joiner = col.customAnd ? ' AND ' : ' OR ';
      parts.push(col.custom.map(c => `${label} ${formatOperator(c.operator)} ${quoteCell(c.val ?? '')}`).join(joiner));
    } else if (col.dynamicType) {
      parts.push(`${label} ${formatOperator(col.dynamicType)}`);
    } else if (col.top10) {
      parts.push(`${label}: ${col.top10.top === false ? 'bottom' : 'top'} ${col.top10.val ?? 10}${col.top10.percent ? '%' : ''}`);
    }
  }
  if (!parts.length) return undefined;
  const moreCols = cols.length > 6 ? ` +${cols.length - 6} more` : '';
  return `active filters (${rec.range ?? 'autoFilter'}): ${parts.join('; ')}${moreCols}`;
}

function markerAttributes(projected: ProjectedSheet, selection: import('./grid-types.js').Selection, path: string) {
  const { sheet, deferredAfter } = projected;
  const attributes: string[] = [];
  if (sheet?.state && sheet.state !== 'visible') attributes.push(sheet.state);
  if (selection.range) attributes.push(`range ${selection.range} selected`);
  const rows = hiddenRuns(sheet?.hiddenRows ?? [], String, path);
  const columns = hiddenRuns(sheet?.hiddenColumns ?? [], columnName, path);
  if (rows) attributes.push(`hidden rows ${rows}`);
  if (columns) attributes.push(`hidden columns ${columns}`);
  const filterSummary = summarizeAutoFilter(sheet?.autoFilter);
  if (filterSummary) attributes.push(filterSummary);
  if (sheet?.objects?.length) {
    const counts = new Map<string, number>();
    let partialDrawing = false;
    for (const item of sheet.objects) {
      if (!worksheetObjectNeedsDiagnostic(item)) continue;
      partialDrawing ||= item.coverage === 'partial-shape-text' || item.coverage === 'partial-drawing';
      const value = item.type;
      const kind = typeof value === 'string' && /^[A-Za-z][A-Za-z0-9_-]*$/u.test(value) ? value : 'object';
      counts.set(kind, (counts.get(kind) ?? 0) + 1);
    }
    const label = partialDrawing ? 'objects with uninterpreted content' : 'objects not interpreted';
    if (counts.size) attributes.push(`${selection.range ? 'worksheet ' : ''}${label}: ${[...counts].map(([kind, count]) => `${count} ${kind}`).join(', ')}`);
  }
  if (deferredAfter !== undefined) attributes.push(`rows after ${deferredAfter} not loaded`);
  return attributes;
}

function chartAlreadyInCells(chart: import('./grid-types.js').WorksheetDrawingChart, sheet: ProjectedSheet,
  visible: (row: number, column: number) => boolean): boolean {
  if (!chart.analysis?.series.length || !sheet.box || sheet.merges.length) return false;
  return chart.analysis.series.every(series => series.dimensions?.length && series.dimensions.every(d => {
    const range = d.formula && parseChartFormulaRange(d.formula);
    if (!range || (range.sheet && range.sheet !== sheet.name) || d.differences?.length) return false;
    const vertical = range.firstCol === range.lastCol;
    if (!vertical && range.firstRow !== range.lastRow) return false;
    if (d.count !== 1 + (vertical ? range.lastRow - range.firstRow : range.lastCol - range.firstCol)) return false;
    const points = new Map(d.points);
    for (let i = 0; i < d.count; i++) {
      const row = range.firstRow + (vertical ? i : 0), col = range.firstCol + (vertical ? 0 : i);
      if (!contains(sheet.box!, row, col) || !visible(row, col)) return false;
      const cell = sheet.records.get(row + ':' + col)?.cell as WorkbookCell | undefined;
      const value = chartLookupValue(cell);
      if (String(value ?? '') !== (points.get(i) ?? '')) return false;
    }
    return true;
  }));
}

type AppendRecord = (line: string, id?: string, locations?: GridLocation[], marker?: import('./line-marker.js').LineMarker) => number;

function drawingScope(sheet: WorksheetIR | undefined, selection: import('./grid-types.js').Selection, mode: GridOptions['content']) {
  const hiddenMeta = sheetHiddenMeta(sheet);
  const revealSelected = Boolean(selection.sheet && (selection.range || hiddenMeta.isHiddenSheet));
  const keepObject = (hidden?: boolean) => mode === 'all'
    || (mode === 'hidden' ? hiddenMeta.isHiddenSheet || Boolean(hidden) : revealSelected || !hidden);
  return { hiddenMeta, revealSelected, keepObject };
}

function worksheetRecords(
  projected: ProjectedSheet,
  selection: import('./grid-types.js').Selection,
  total: number,
  options: GridLimits & GridOptions,
  prefix: string,
  append: AppendRecord,
  imageLines: WorksheetImageLine[],
  omitSheetMarker = false,
) {
  const { sheet, box, index, name } = projected;
  let followerExample: string | undefined;
  const dataPath = worksheetDataRoute(index, selection.range, prefix);
  const auditPath = worksheetAuditRoute(index, selection.range, prefix);
  const attributes = markerAttributes(projected, selection, auditPath);
  const range = box ? rangeName(box) : undefined;
  const contentMode = options.content ?? 'visible';
  const { hiddenMeta, revealSelected, keepObject } = drawingScope(sheet, selection, contentMode);
  const { drawings, relations, diagrams, pictures } = worksheetDrawings(sheet?.objects, options, keepObject);
  const charts = sheet?.objects?.flatMap(item => item.drawing?.charts ?? []) ?? [];
  const offerPreview = (item: WorksheetDrawingAnchor, line: number) => {
    if (sheet?.sourceChartSheet || item.hidden || item.anchor === 'absolute') return;
    const estimated = item.anchor === 'one-cell';
    const area = estimated ? item.previewRange : item.range;
    if (!area || exceedsArea(parseRange(area), options.maxRangeCells)) return;
    const route = `${prefix}sheets/${index}/ranges/${worksheetRangeSegment(area)}/image.png`;
    (reading.drawingPreviews ??= []).push({ line, route, estimated });
  };
  const embeddedObjects = sheet?.objects?.flatMap(item => item.embeddedDocument ? [item.embeddedDocument] : []) ?? [];
  const maxLine = options.maxLineChars ?? 2000;
  let startLine = 0, endLine = 0;
  const selectionDetails = omitSheetMarker
    ? attributes.filter(attr => attr !== `range ${selection.range} selected` && attr !== sheet?.state)
    : [];
  if (!omitSheetMarker) {
    const extent = sheet?.sourceChartSheet ? 'chart sheet' : range ?? (sheet?.objects?.length ? 'no cell records' : 'empty');
    const marker = `[Sheet ${index}/${total} ${quoteCell(name)} ${extent}`
      + (attributes.length ? `; ${attributes.join('; ')}]` : ']');
    let firstPart = true;
    for (const part of annotationPieces(marker, maxLine)) {
      endLine = append(part, `sheet:${index}:summary`, [{ sheet: name, range, coordinateSpace: 'worksheet-cell' }], firstPart ? 'sheet' : undefined);
      startLine ||= endLine;
      firstPart = false;
    }
  }
  const trackAppend: AppendRecord = (line, id, locations, marker) => {
    const lineNo = append(line, id, locations, marker);
    if (startLine === 0) startLine = lineNo;
    return lineNo;
  };
  const reading: WorksheetReading = { index, name, startLine, endLine, range, rows: [], merges: [], hasFormulas: false };
  if (sheet?.state === 'hidden' || sheet?.state === 'veryHidden') reading.visibility = sheet.state;
  const maxCell = cellRecordLimit(options);
  let drawingCuts = 0;
  const drawingLine = (text: string, key: string, range?: string) => {
    let first: number | undefined;
    const value = tableVisibleText(text).replaceAll('\n', ' ');
    for (const part of annotationPieces(value, maxLine)) {
      reading.endLine = trackAppend(part, key,
        [{ sheet: name, range, coordinateSpace: 'worksheet-drawing-anchor' }]);
      first ??= reading.endLine;
    }
    return first ?? reading.endLine;
  };
  for (const [scope, lines] of relations.entries()) {
    for (const [i, line] of lines.entries()) drawingLine(line, `sheet:${index}:graph:${scope + 1}:${i + 1}`);
  }
  for (const [shapeIndex, shape] of drawings.entries()) {
    const anchor = shape.range ? ` ${shape.range}` : shape.anchor === 'absolute' ? ' (absolute anchor)' : ' (cell anchor unavailable)';
    const label = `[Drawing text ${shapeIndex + 1}${anchor}${shape.hidden ? '; hidden' : ''}]`;
    const nonEmpty = shape.paragraphs
      .map((paragraph, paragraphIndex) => ({ paragraph, paragraphIndex }))
      .filter(entry => entry.paragraph.trim());
    if (nonEmpty.length === 1) {
      const { paragraph, paragraphIndex } = nonEmpty[0]!;
      const item = quotedTextRecord(`${label} `, paragraph, maxLine, dataPath);
      if (item.cut) drawingCuts++;
      reading.endLine = trackAppend(item.text, `sheet:${index}:drawing:${shapeIndex + 1}:${paragraphIndex + 1}`,
        [{ sheet: name, range: shape.range, coordinateSpace: 'worksheet-drawing-anchor' }]);
    } else if (nonEmpty.length > 1) {
      reading.endLine = trackAppend(label, `sheet:${index}:drawing:${shapeIndex + 1}:header`,
        [{ sheet: name, range: shape.range, coordinateSpace: 'worksheet-drawing-anchor' }]);
      for (const { paragraph, paragraphIndex } of nonEmpty) {
        const item = quotedTextRecord('  ', paragraph, maxLine, dataPath);
        if (item.cut) drawingCuts++;
        reading.endLine = trackAppend(item.text, `sheet:${index}:drawing:${shapeIndex + 1}:${paragraphIndex + 1}`,
          [{ sheet: name, range: shape.range, coordinateSpace: 'worksheet-drawing-anchor' }]);
      }
    }
  }
  let pictureIndex = 0;
  for (const { image, sources } of drawingPictures(pictures)) {
    const marker = worksheetImageMarker(image, maxLine);
    const key = `sheet:${index}:drawing:${++pictureIndex}:${image.caption ? 'picture' : 'image'}`;
    reading.endLine = trackAppend(marker, key, sources.map(picture => ({
      sheet: name, range: picture.range, coordinateSpace: 'worksheet-drawing-anchor',
    })));
    const binding = worksheetImageLine(image, reading.endLine, marker);
    if (binding) imageLines.push(binding);
    else offerPreview(sources[0]!, reading.endLine);
  }
  for (const [chartIndex, chart] of charts.entries()) {
    if (!keepObject(chart.hidden)) continue;
    const anchor = sheet?.sourceChartSheet ? '' : chart.range ? ` ${chart.range}` : chart.anchor === 'absolute' ? ' (absolute anchor)' : '';
    const titleText = chart.title ?? objectCaption(chart.name);
    const titlePart = titleText ? ` ${quoteCell(titleText)}` : '';
    const hiddenPart = chart.hidden ? '; hidden' : '';
    const hasData = Boolean(chart.columns?.length && chart.rows?.length);
    const inCells = hasData && chartAlreadyInCells(chart, projected, (r, c) => contentMode === 'all' || revealSelected
      || (contentMode === 'visible' && !rowHiddenKind(hiddenMeta, r) && !isColHidden(hiddenMeta, c)));
    const { details, table, summary, count } = chartPreview(chart, maxLine, inCells);
    const sourcePart = !hasData && chart.formulas?.length ? `; refs: ${chart.formulas.slice(0, 3).join(', ')}` : '';
    const defer = hasData && !table.length;
    const data = hasData ? (summary ? `; ${summary}` : '') + (defer && !inCells ? `; ${count} rows` : '') : '; no cached chart values';
    const chartGrid = defer ? '; ' + worksheetChartRoute(index, chartIndex + 1, selection.range, prefix) : '';
    const header = `[Chart ${chartIndex + 1}${anchor}${titlePart}${hiddenPart}${data}${sourcePart}${chartGrid}]`;
    const id = `sheet:${index}:chart:${chartIndex + 1}:`;
    const chartStart = drawingLine(header, id + 'header', chart.range);
    if (!hasData) { offerPreview(chart, reading.endLine); continue; }
    for (const [n, detail] of details.entries()) drawingLine(detail, id + 'detail:' + n, chart.range);
    if (defer) continue;
    const columnLine = reading.endLine + 1;
    for (const [i, line] of table.entries()) {
      const suffix = i === 0 ? 'columns' : i === 1 ? 'separator' : 'row:' + (i - 1);
      reading.endLine = trackAppend(line, id + suffix, [{ sheet: name, range: chart.range, coordinateSpace: 'worksheet-drawing-anchor' }]);
    }
    (reading.chartContexts ??= []).push({ startLine: chartStart, endLine: reading.endLine,
      tableWindow: { firstRowLine: columnLine - chartStart, lastRowLine: reading.endLine - chartStart, headerLines: 1 } });
  }
  for (const [diagIndex, { diagram, projection }] of diagrams.entries()) {
    const id = `sheet:${index}:diagram:${diagIndex + 1}:`;
    for (const [n, text] of [projection.header, ...projection.lines].entries()) {
      const suffix = n ? (projection.mermaid ? 'mermaid:' : 'point:') + n : 'header';
      drawingLine(text, id + suffix, diagram.range);
      if (!n && projection.visual) offerPreview(diagram, reading.endLine);
    }
  }
  const selectionBox = selection.range ? parseRange(selection.range) : undefined;
  const extent = (range: string) => {
    try { return parseRange(range.replaceAll('$', '')); } catch { return undefined; }
  };
  let remaining = options.maxMergeChecks;
  for (const [pivotIndex, pivot] of (sheet?.pivotTables ?? []).entries()) {
    const target = pivot.ref && extent(pivot.ref);
    if (selectionBox && target && !intersect(selectionBox, target)) continue;
    let stored: number | undefined;
    if (target && projected.records.size <= remaining) {
      remaining -= projected.records.size;
      stored = 0;
      for (const record of projected.records.values()) {
        if (contains(target, record.row, record.col) && hasStoredValue(record.cell as WorkbookCell)) stored++;
      }
    }
    for (const line of pivotLines(pivot, stored, dataPath)) {
      reading.endLine = trackAppend(annotationLine(line, maxLine, dataPath),
        'sheet:' + index + ':pivot:' + (pivotIndex + 1),
        [{ sheet: name, range: pivot.ref, coordinateSpace: 'worksheet-cell' }]);
    }
  }
  if (!selectionBox) for (const [n, control] of (sheet?.controls ?? []).entries()) {
    const text = '[' + control.kind + ' ' + quoteCell(control.name) + ' · no verified pivot binding]';
    reading.endLine = trackAppend(annotationLine(text, maxLine, dataPath), 'sheet:' + index + ':control:' + n, [{ sheet: name }]);
  }
  const conditional = (sheet?.conditionalFormattings ?? []).filter(cf => !selectionBox
    || cf.sqref.split(/\s+/u).some(value => {
      const range = extent(value);
      return range && intersect(selectionBox, range);
    }));
  for (const [i, item] of conditionalLines(conditional, dataPath).entries()) {
    reading.endLine = trackAppend(annotationLine(item.line, maxLine, dataPath), 'sheet:' + index + ':cf:' + (i + 1),
      [{ sheet: name, range: item.range || undefined, coordinateSpace: 'worksheet-cell' }]);
  }
  for (const [tableIndex, tbl] of (sheet?.tables ?? []).entries()) {
    if (selectionBox && tbl.ref) {
      try {
        if (!intersect(selectionBox, parseRange(tbl.ref))) continue;
      } catch { /* retain */ }
    }
    const parts: string[] = [`Table ${quoteCell(tbl.displayName)} at ${tbl.ref}`];
    if (tbl.columns.length) {
      const shown = tbl.columns.slice(0, 12).join(', ');
      parts.push(`columns: ${shown}${tbl.columns.length > 12 ? ` (+${tbl.columns.length - 12} more)` : ''}`);
    }
    if (tbl.totalsRowCount > 0) parts.push('totals row');
    const line = `[${parts.join('; ')}]`;
    reading.endLine = trackAppend(line.length <= maxLine ? line : line.slice(0, Math.max(1, maxLine - 1)) + '…',
      `sheet:${index}:table:${tableIndex + 1}`,
      [{ sheet: name, range: tbl.ref, coordinateSpace: 'worksheet-cell' }]);
  }
  const embeddedLines: { sourceId: string; uri: string; format: string; line: number; inline: boolean }[] = [];
  for (const embedded of embeddedObjects) {
    const boundDoc = options.embeddedDocuments?.get(embedded.sourceId);
    if (!boundDoc) continue;
    const type = boundDoc.format.toUpperCase();
    const details: string[] = [];
    const decodedUri = (() => {
      try { return decodeURIComponent(boundDoc.uri).toLowerCase(); } catch { return boundDoc.uri.toLowerCase(); }
    })();
    if (boundDoc.originalFilename && !decodedUri.includes(`/embedded/${boundDoc.originalFilename.toLowerCase()}`)) {
      details.push(`name=${JSON.stringify(boundDoc.originalFilename)}`);
    }
    if (boundDoc.sheetNames?.length) {
      const shown = boundDoc.sheetNames.slice(0, 4).map(s => JSON.stringify(s)).join(', ');
      const more = boundDoc.sheetNames.length > 4 ? ` (+${boundDoc.sheetNames.length - 4} more)` : '';
      details.push(`sheets: ${shown}${more}`);
    }
    const full = details.length ? `[embedded ${type} ${boundDoc.uri}; ${details.join('; ')}]` : `[embedded ${type} ${boundDoc.uri}]`;
    const bare = `[embedded ${type} ${boundDoc.uri}]`;
    const line = full.length <= maxLine ? full : bare.length <= maxLine ? bare : `[embedded ${type}]`;
    const inline = line.includes(boundDoc.uri);
    const lineNo = trackAppend(line, `sheet:${index}:embedded:${embeddedLines.length + 1}`,
      [{ sheet: name, range: selection.range ?? range, coordinateSpace: 'worksheet-cell' }]);
    reading.endLine = lineNo;
    embeddedLines.push({ sourceId: embedded.sourceId, uri: boundDoc.uri, format: boundDoc.format, line: lineNo, inline });
  }
  const finalizeEmpty = () => {
    if (omitSheetMarker && startLine === 0) {
      const emptyLine = trackAppend(`[Empty range ${selection.range ?? range ?? 'selection'}]`, `sheet:${index}:empty`,
        [{ sheet: name, range: selection.range ?? range, coordinateSpace: 'worksheet-cell' }]);
      reading.startLine = emptyLine;
      reading.endLine = emptyLine;
    } else if (omitSheetMarker) {
      reading.startLine = startLine;
    }
  };
  if (!box) {
    finalizeEmpty();
    return { reading, cuts: 0, followers: 0, followerExample, drawingCuts, selectionDetails, embeddedLines };
  }
  const byRow = new Map<number, Set<number>>();
  const anchors = new Map<string, GridMerge>();
  const add = (row: number, col: number) => {
    const columns = byRow.get(row) ?? new Set<number>();
    columns.add(col);
    byRow.set(row, columns);
  };
  for (const cell of projected.records.values()) if (contains(box, cell.row, cell.col)) add(cell.row, cell.col);
  for (const merge of projected.merges) {
    if (contains(box, merge.firstRow, merge.firstCol)) {
      anchors.set(`${merge.firstRow}:${merge.firstCol}`, merge);
      add(merge.firstRow, merge.firstCol);
    } else if (intersect(box, merge)) {
      reading.endLine = trackAppend(`[Merged ${merge.range} reaches into this range; its anchor ${merge.anchor} is outside the selection]`, 'sheet:' + index + ':merge');
      if (merge.lastRow > merge.firstRow) {
        reading.merges.push({ firstRow: merge.firstRow, lastRow: merge.lastRow, token: `${merge.range} (anchor ${merge.anchor} outside selection)` });
      }
    }
  }

  const wholeDayDateCols = new Set<number>();
  {
    const colDateStats = new Map<number, { count: number; allMidnight: boolean }>();
    const MIDNIGHT_DATE = /^\d{4}-\d{2}-\d{2}(?:T00:00:00(?:\.0+)?)?$/u;
    const inspectDate = (col: number, val: { kind?: string; normalizedValue?: string; value?: unknown } | undefined) => {
      if (!val || val.kind !== 'date') return;
      const text = val.normalizedValue ?? (typeof val.value === 'string' ? val.value : undefined);
      if (!text) return;
      const entry = colDateStats.get(col) ?? { count: 0, allMidnight: true };
      entry.count++;
      if (!MIDNIGHT_DATE.test(text)) entry.allMidnight = false;
      colDateStats.set(col, entry);
    };
    for (const record of projected.records.values()) {
      if (!contains(box, record.row, record.col)) continue;
      const cell = record.cell as WorkbookCell;
      if (cell.kind === 'date') inspectDate(record.col, cell);
      else if (cell.kind === 'formula') {
        inspectDate(record.col, cell.cached);
        inspectDate(record.col, cell.recalculated);
      }
    }
    for (const [col, stats] of colDateStats) {
      if (stats.count >= 2 && stats.allMidnight) wholeDayDateCols.add(col);
    }
  }

  const sweep = mergeSweep(projected.merges, options.maxMergeChecks);
  const filter = sheet?.autoFilter;
  const filterRow = filter && typeof filter === 'object' && 'range' in filter && typeof filter.range === 'string'
    ? parseRange(filter.range).firstRow : undefined;
  let tableHeaderRow: number | undefined;
  for (const tbl of sheet?.tables ?? []) {
    if (tbl.headerRowCount <= 0 || !tbl.ref) continue;
    try {
      const area = parseRange(tbl.ref);
      if (intersect(box, area)) {
        tableHeaderRow = tableHeaderRow === undefined ? area.firstRow : Math.min(tableHeaderRow, area.firstRow);
      }
    } catch { /* ignore malformed table ref */ }
  }
  const explicitHeaderRow = tableHeaderRow ?? filterRow;
  const usedColumns = box.lastCol - box.firstCol + 1;
  let cuts = 0, followers = 0, storedRows = 0;
  let pendingHiddenRun: { start: number; end: number; kind: 'hidden' | 'filtered' } | undefined;
  const flushHiddenRun = () => {
    if (!pendingHiddenRun) return;
    const { start, end, kind } = pendingHiddenRun;
    const count = end - start + 1;
    const label = start === end
      ? `[row ${start} ${kind}]`
      : `[rows ${start}-${end} ${kind} (${count} rows)]`;
    reading.endLine = trackAppend(label);
    pendingHiddenRun = undefined;
  };
  const foldHiddenVisible = contentMode === 'visible' && !revealSelected;
  for (const [row, columns] of [...byRow].sort((a, b) => a[0] - b[0])) {
    const rowKind = rowHiddenKind(hiddenMeta, row);
    sweep.advance(row);
    if (foldHiddenVisible && rowKind) {
      if (pendingHiddenRun && pendingHiddenRun.kind === rowKind && pendingHiddenRun.end + 1 === row) {
        pendingHiddenRun.end = row;
      } else {
        flushHiddenRun();
        pendingHiddenRun = { start: row, end: row, kind: rowKind };
      }
      continue;
    }
    flushHiddenRun();
    const sortedCols = [...columns].sort((a, b) => a - b);
    const activeCols = sortedCols.filter(col => {
      const colHidden = isColHidden(hiddenMeta, col);
      if (foldHiddenVisible) return !colHidden;
      if (contentMode === 'hidden' && !hiddenMeta.isHiddenSheet && !rowKind) return colHidden;
      return true;
    });
    if (!activeCols.length) continue;
    const firstLine = reading.endLine + 1;
    let line = '', strings = 0, values = 0;
    for (const col of activeCols) {
      const key = `${row}:${col}`;
      const merge = anchors.get(key);
      let cell = projected.records.get(key)?.cell as WorkbookCell | undefined;
      if (!merge && sweep.covers(col)) {
        if (hasMergedFollowerContent(cell)) {
          followers++;
          followerExample ??= worksheetCellRoute(index, address(row, col), prefix);
        }
        if (!cell?.comments?.length) continue;
        cell = { address: cell.address, kind: 'missing', comments: cell.comments };
      }
      if (!merge && !cell?.comments?.length && !hasStoredValue(cell)) continue;
      const addr = address(row, col);
      const ref = merge?.range ?? addr;
      let token = ref;
      if (cell?.comments?.length || hasStoredValue(cell)) {
        if (hasStoredValue(cell)) {
          values++;
          if (cell.kind === 'string') strings++;
        }
        const path = worksheetCellRoute(index, addr, prefix);
        const record = worksheetCellRecord(ref, cell, maxCell, path, wholeDayDateCols.has(col));
        cuts += Number(record.cut);
        token = record.text;
        if (merge && merge.lastRow > row && hasStoredValue(cell)) {
          const mergeValue = worksheetPortableValue(cell);
          if (Buffer.byteLength(mergeValue) <= 480) {
            reading.merges.push({ firstRow: row, lastRow: merge.lastRow, token: `${ref}=${quoteCell(mergeValue)}` });
          }
        }
      }
      if (line && line.length + 1 + token.length > maxLine) {
        reading.endLine = trackAppend(line);
        line = '';
      }
      if (cell?.richImage) {
        const image = cellPicture(cell);
        const binding = image && worksheetImageLine(image, reading.endLine + 1, token);
        if (binding) imageLines.push(binding);
      }
      if (cell?.kind === 'formula') {
        reading.hasFormulas = true;
        const n = reading.endLine + 1;
        const spans = reading.formulaLines ??= [];
        const last = spans.at(-1);
        if (last && last.end + 1 >= n) last.end = n;
        else spans.push({ start: n, end: n });
      }
      line += line ? ` ${token}` : token;
    }
    const rowTag = rowKind && (contentMode !== 'visible' || revealSelected)
      ? ` [${rowKind}]`
      : contentMode === 'hidden' && !hiddenMeta.isHiddenSheet && !rowKind
        ? ' [hidden col]'
        : '';
    if (line) {
      if (rowTag && line.length + rowTag.length <= maxLine) line += rowTag;
      reading.endLine = trackAppend(line);
    }
    if (reading.endLine < firstLine) continue;
    if (values) storedRows++;
    const linesPerRow = reading.endLine - firstLine + 1;
    const previous = reading.rows.at(-1);
    if (previous && previous.linesPerRow === linesPerRow && previous.firstRow + previous.rowCount === row) {
      previous.rowCount++;
    } else {
      reading.rows.push({ startLine: firstLine, firstRow: row, rowCount: 1, linesPerRow });
    }
    if (!reading.header && (explicitHeaderRow === row
      || explicitHeaderRow === undefined && storedRows <= 10 && strings * 2 >= usedColumns)) {
      reading.header = { startLine: firstLine, endLine: reading.endLine };
    }
  }
  flushHiddenRun();
  finalizeEmpty();
  reading.merges.sort((a, b) => a.firstRow - b.firstRow || a.lastRow - b.lastRow);
  return { reading, cuts, followers, followerExample, drawingCuts, selectionDetails, embeddedLines };
}

export function projectWorkbook(raw: WorkbookIR, options: GridOptions = {}) {
  const config = policy(options);
  const { sheets, selection, deferred, trimmed } = workbookSheets(raw, config);
  const lines: string[] = [], blocks: LineBlock[] = [];
  const alerts: ResourceAlert[] = [];
  let example: string | undefined;
  const projected: WorksheetReading[] = [];
  const route = options.route ?? 'reading.txt';
  const prefix = raw.recalculation ? RECALCULATED_WORKBOOK : '';
  const width = config.maxLineChars ?? 2000;
  let bytes = 0, cutCount = 0, followerCount = 0, drawingCutCount = 0;
  const append: AppendRecord = (line, id, locations, marker) => {
    bytes += Buffer.byteLength(line) + 1;
    if (line.length > width || bytes > config.maxViewBytes) {
      failure('Workbook reading exceeds its line or view budget; choose a smaller selection.', true);
    }
    const number = lines.push(line);
    if (id) blocks.push({ blockId: id, startLine: number, endLine: number, locations,
      ...((id.startsWith('workbook:') || /:(?:summary|drawing:\d+:image|merge|separator|chart-sheet)$/u.test(id)) && { generated: true }),
      ...(marker && { marker }) });
    return number;
  };
  const explicitSheet = Boolean(selection.sheet);
  const explicitRange = Boolean(selection.sheet && selection.range);
  const unreadSheets = raw.sheets
    .filter(sheet => sheet.type !== 'chartsheet' && (sheet.expanded === false || selection.sheet && selection.sheet !== sheet.name))
    .map(sheet => sheet.name);
  const unavailable = raw.sheets.flatMap((sheet, i) => sheet.type !== 'chartsheet' && (sheet.expanded === false || selection.sheet && selection.sheet !== sheet.name)
    ? [`${i + 1} ${quoteCell(sheet.name)}${sheet.state && sheet.state !== 'visible' ? ` ${sheet.state}` : ''}`] : []);
  if (!explicitSheet) {
    for (const [i, sheet] of raw.sheets.entries()) {
      if (sheet.type !== 'chartsheet' || sheet.expanded) continue;
      const label = `[Chart sheet ${i + 1} ${quoteCell(sheet.name)}; unparsed]`;
      append(label.length <= width ? label : `[Chart sheet ${i + 1}; unparsed]`, `sheet:${i + 1}:chart-sheet`);
    }
  }
  if (!explicitSheet && unavailable.length && (route === 'reading.txt' || route === 'recalculated/reading.txt')) {
    const names = unavailable.slice(0, 8);
    const inventory = () => `[Workbook: ${raw.sheets.length} sheets; not read: ${names.join(', ')}`
      + (unavailable.length > names.length ? ` (+${unavailable.length - names.length} more)` : '')
      + '; read one with range="name"]';
    while (names.length && inventory().length > width) names.pop();
    append(inventory(), 'workbook:inventory');
  }
  if (deferred.length) {
    alerts.push({ code: 'GRID_CELL_BUDGET', severity: 'warning',
      message: `The selected cell budget retained the leading stored records of ${deferred.map(quoteCell).join(', ')}; their remaining stored rows are deferred to the canonical selection.` });
  }
  if (trimmed.length) {
    const details = trimmed.slice(0, 8).map(item => `${quoteCell(item.name)}: ${item.count} record(s)`
      + ` ${item.storedRange ?? 'unknown'} -> ${item.contentRange ?? 'unknown'}`);
    alerts.push({ code: 'GRID_STYLE_BLANKS', severity: 'info',
      message: `Style-only blank cells outside the content extent: ${details.join('; ')}.` });
  }
  const contentMode = options.content ?? 'visible';
  const selectionDetails: string[] = [];
  const imageLines: WorksheetImageLine[] = [];
  const embeddedLines: { sourceId: string; uri: string; format: string; line: number; inline: boolean }[] = [];
  for (const sheet of sheets) {
    if (!sheet.expanded) continue;
    if (contentMode === 'hidden' && !explicitSheet) {
      const meta: SheetHiddenMeta = sheetHiddenMeta(sheet.sheet);
      if (!meta.isHiddenSheet && !meta.hiddenRows.size && !meta.hiddenColumns.length && !meta.defaultColumnsHidden && !meta.hiddenDrawingCount) {
        continue;
      }
    }
    const { reading, cuts, followers, followerExample, drawingCuts, selectionDetails: details, embeddedLines: sheetEmbedded } = worksheetRecords(
      sheet, selection, raw.sheets.length, config, prefix, append, imageLines, explicitRange,
    );
    projected.push(reading);
    if (details.length) selectionDetails.push(...details);
    if (sheetEmbedded.length) embeddedLines.push(...sheetEmbedded);
    cutCount += cuts;
    followerCount += followers;
    example ??= followerExample;
    drawingCutCount += drawingCuts;
    for (const run of reading.rows) {
      blocks.push({ blockId: `sheet:${sheet.index}:rows:${run.firstRow}`, startLine: run.startLine,
        endLine: run.startLine + run.rowCount * run.linesPerRow - 1, locations: [{ sheet: sheet.name, range: reading.range,
          rows: [run.firstRow, run.firstRow + run.rowCount - 1], coordinateSpace: 'worksheet-cell' }] });
    }
  }
  if (contentMode === 'hidden' && !lines.length) {
    append(explicitSheet ? '(No hidden content on this worksheet)' : '(No hidden content in this document)');
  }
  if (cutCount) alerts.push({ code: 'GRID_CELL_PREVIEWS', severity: 'warning',
    message: 'Long cells have explicitly marked previews. Full values and comments are available in the cell JSON resources.' });
  if (drawingCutCount) alerts.push({ code: 'GRID_DRAWING_PREVIEWS', severity: 'warning',
    message: 'Long drawing paragraphs have explicitly marked previews. Full text is available in the worksheet JSON resources.' });
  if (followerCount) alerts.push({ code: 'GRID_MERGED_FOLLOWERS', severity: 'warning',
    message: `${followerCount} stored ${followerCount === 1 ? 'value' : 'values'} in merged non-anchor cells omitted from the reading`,
    params: { followers: followerCount, ...(example && { exampleRoute: example }) } });
  return { lines, text: lines.length ? `${lines.join('\n')}\n` : '', sheets: projected, unreadSheets, hasFormulas: projected.some(s => s.hasFormulas), embeddedLines, imageLines,
    ...(selectionDetails.length ? { selectionDetails: selectionDetails.join('; ') } : {}),
    index: { totalLines: lines.length, blocks },
    alerts, warnings: alerts.map(alert => alert.message), coverage: { ...raw.coverage, projection: 'worksheet-cell-records',
      displayEscaping: true, ...(deferred.length ? { selectedCellBudget: 'leading-records-retained; remaining stored rows deferred' } : {}),
      ...(trimmed.length ? { normalizedExtent: 'trailing style-only blank records excluded from the content extent' } : {}),
      missingCells: 'implicit-blank-unless-annotated', cacheFreshness: 'unverified',
      formulaEvaluation: raw.recalculation ? 'office-engine' : 'not-performed' } };
}

export function workbookAudit(raw: WorkbookIR, options: GridOptions = {}) {
  const config = policy(options);
  const { sheets, selection } = workbookSheets(raw, { ...config, maxSelectedCells: Number.MAX_SAFE_INTEGER });
  return { ...raw, selection, sheets: sheets.map(item => ({ ...item.sheet!, cells: item.auditCells as WorkbookCell[],
    merges: (item.sheet!.merges ?? []).filter(merge => item.box && intersect(item.box, parseRange(merge.range))) })) };
}

function analyzedTable(table: TableIR, config: GridLimits & GridOptions) {
  const warnings: string[] = [];
  const sheet = tableSheet(table, config, warnings);
  const repaired = warnings.length > 0;
  warnings.push(...tableVisualWarnings(table));
  const issues = tableStructureIssues(table);
  if (issues.length) {
    warnings.push(`TABLE_STRUCTURE_UNVERIFIED: ${issues.join('; ')}. The table is projected with explicit table-local row and column coordinates; verify the rows against the page image or native text.`);
  }
  return { sheet, warnings, issues, repaired };
}

export function projectTable(table: TableIR, options: GridOptions = {}) {
  const marks = tableOutlines(table);
  const config = policy(options);
  const { sheet, warnings, issues, repaired } = analyzedTable(table, config);
  const { lastRow: rows, lastCol: columns } = sheet.box!;
  const headerLayout = tableHeaderLayout(table);
  const headerRequiresRecords = columns === 1 ? headerLayout === 'first-row' || headerLayout === 'other'
    : headerLayout === 'none' || headerLayout === 'other';
  const chart = table.chart && chartReading(table.chart);
  const cellRecords = new Map([...sheet.records].map(([key, record]) => {
    const cell = record.cell as TableCell;
    const value = record.text ?? '';
    let text = chart?.cell(record.row, record.col, value) ?? value;
    let atomic = record.text === cell.text ? cell.readingAtoms : undefined;
    if (cell.highlights?.length && value === cell.text && !cell.inlineImages?.length && !atomic?.length && !chart) {
      text = highlighted(value, cell.highlights);
      atomic = Array.from(text.matchAll(slideInlineTokens), m => ({ start: m.index!, end: m.index! + m[0].length }));
    } else if (atomic?.length && !chart && value === cell.rawText && !cell.inlineImages?.length
        && atomic.every(a => !a.pictures?.length && /^<\/?su[bp]>$/u.test(value.slice(a.start, a.end)))) {
      text = compactScripts(value);
      if (text !== value) atomic = undefined;
    }
    return [key, { row: record.row, col: record.col, text, headerScope: cell.headerScope, atomic }];
  }));
  const clean = !marks.length && !repaired && !issues.length;
  const width = Math.min(config.maxLineChars ?? 2000, config.maxCellCharacters);
  const candidate = clean && columns >= 2 ? tableFormulaCases(table, width) : undefined;
  const cases = candidate && candidate.lines.every(line => line.length <= (config.maxLineChars ?? 2000))
    && Buffer.byteLength(candidate.lines.join('\n')) + 1 <= Math.min(TABLE_PREVIEW_BYTES, config.maxViewBytes) ? candidate : undefined;
  const slots = clean && columns === 1 && !chart && !table.visualOnly && !table.imageCells?.length && !table.cellImageRoute
    && !table.formulaOverlaySources?.length && !headerRequiresRecords && !sheet.merges.length
    ? columnSlots(rows, cellRecords, width, config.maxViewBytes) : undefined;
  const result = cases ?? slots ?? renderTableRecords({ rows, columns, cells: cellRecords, merges: sheet.merges,
    preamble: chart ? [chart.caption, ...chart.details] : table.cellImageRoute
      ? [...marks, '[crop · read_image ' + displayRoute(table.cellImageRoute, 'read_image') + ']'] : marks,
    forceRecords: headerRequiresRecords || repaired || issues.length > 0, maxLineChars: config.maxLineChars ?? 2000,
    maxCellCharacters: config.maxCellCharacters, maxViewBytes: config.maxViewBytes, maxMergeChecks: config.maxMergeChecks,
    cellPath: options.cellPath });
  const { lines, attribution, format, cuts } = result;
  if (cuts) warnings.push('Long cells have explicitly marked previews; full original values are available in cell resources and JSON audit.');
  const contract = format === 'pipe' ? TABLE_MARKDOWN_CONTRACT : format === 'records' ? TABLE_GRID_CONTRACT
    : { format: 'text', syntheticHeader: false, sourceHeader: false, coordinates: 'table-data-and-source-map' };
  const headerCoverage = headerLayout === 'unknown' ? {} : {
    sourceHeader: headerLayout !== 'none',
    headerPolicy: headerLayout === 'none' ? 'no-source-header'
      : format === 'pipe' ? 'first-source-row; explicit-column-headers' : 'explicit-cell-roles',
  };
  const headerRows = repaired || issues.length ? 0 : tableContextRows(headerLayout, format, rows, sheet.merges, cellRecords);
  const tableWindow = { firstRowLine: 0, lastRowLine: 0, headerLines: 0, ...wrappedCells(attribution) };
  const blocks: LineBlock[] = [];
  let previewEnd = lines.length, shownRows = rows, bytes = 0;
  for (const { line, row, lastRow, columns: cols, pictures } of attribution) {
    if (row > 0) {
      tableWindow.firstRowLine ||= line;
      tableWindow.lastRowLine = line;
      if (cases ? line === 1 : row <= headerRows) tableWindow.headerLines = line - tableWindow.firstRowLine + 1;
      blocks.push({ blockId: `${sheet.id}:row:${row}`, startLine: line, endLine: line, mapping: `source-table-${format}`,
        ...(pictures ? { tablePictures: pictures } : {}),
        locations: [{ table: sheet.name, rows: [row, lastRow ?? row], columns: cols, coordinateSpace: 'table-local' }] });
    }
    bytes += Buffer.byteLength(lines[line - 1]!) + 1;
    if (!repaired && !issues.length && (row > TABLE_PREVIEW_ROWS || bytes > TABLE_PREVIEW_BYTES) && previewEnd === lines.length) {
      let previous = line - 1;
      while (previous > 0 && attribution[previous - 1]?.row === row) previous--;
      previewEnd = Math.max(previous, line === 1 ? 1 : 0);
      shownRows = attribution[previewEnd - 1]?.row || (previewEnd > 1 ? 1 : 0);
    }
  }
  return { lines, text: lines.length ? `${lines.join('\n')}\n` : '', format, warnings,
    preview: { lines: lines.slice(0, previewEnd), shownRows, rows, columns, ...(cases && { cases: rows }), chartCaption: chart?.caption },
    index: { totalLines: lines.length, blocks },
    tableRows: attribution, tableWindow, cuts,
    coverage: { ...contract, ...headerCoverage, projection: cases ? 'formula-cases' : slots ? 'column-slots' : `table-${format}`, displayEscaping: true,
      source: 'document-table-IR', recognitionAccuracy: 'unverified',
      merges: repaired ? 'anchor-spans-repaired' : sheet.merges.length ? 'anchor-spans' : 'none',
      ...(issues.length ? { tableStructure: 'unverified', tableStructureIssues: issues.length } : {}) } };
}

function delimitedValue(entry: GridRecord | undefined, worksheet: boolean, useRecalculated = false) {
  if (!entry) return '';
  if (!worksheet) return entry.text ?? '';
  const cell = entry.cell as WorkbookCell;
  if (cell.kind === 'formula') {
    if (useRecalculated && cell.recalculated) {
      const recalc = cell.recalculated;
      if (recalc.kind === 'number' || recalc.kind === 'date') {
        if (recalc.rawNumericText !== undefined) return String(recalc.rawNumericText);
        if (own(recalc, 'value') && recalc.value !== null && recalc.value !== undefined) return String(recalc.value);
      }
      if (own(recalc, 'value') && recalc.value !== null && recalc.value !== undefined) return String(recalc.value);
      if (recalc.kind === 'empty') return '';
    }
    return cell.formula ?? '';
  }
  if (!own(cell, 'value')) return '';
  if (cell.kind === 'number' || cell.kind === 'date') return String(cell.rawNumericText ?? cell.value);
  return String(cell.value);
}
function quote(value: string, delimiter: string) {
  return value.includes(delimiter) || /["\r\n]/.test(value) ? `"${value.replace(/"/g, '""')}"` : value;
}
export function isDelimitedSource(raw: unknown): raw is WorkbookIR | TableIR {
  if (!raw || typeof raw !== 'object') return false;
  const value = raw as { sheets?: unknown; data?: unknown; table_cells?: unknown; cells?: unknown };
  const table = value.data && typeof value.data === 'object' ? value.data as { table_cells?: unknown; cells?: unknown } : value;
  return Array.isArray(value.sheets) || Array.isArray(table.table_cells) || Array.isArray(table.cells);
}

export function exportDelimited(raw: WorkbookIR | TableIR, delimiter = ',', options: GridOptions = {}) {
  if (delimiter !== ',' && delimiter !== '\t') throw new TypeError('Delimiter must be comma or tab.');
  if (options.maxExportBytes !== undefined && !positive(options.maxExportBytes)) throw new TypeError('maxExportBytes must be a positive integer');
  const config = policy(options), workbook = Array.isArray('sheets' in raw ? raw.sheets : undefined);
  const resolved = workbook ? workbookSheets(raw as WorkbookIR, config) : { sheets: [tableSheet(raw as TableIR, config)], selection: {} };
  if (resolved.sheets.length !== 1 || !resolved.sheets[0]!.expanded) throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'CSV/TSV requires exactly one available worksheet or table.', { reason: 'table-selection-required' });
  const sheet = resolved.sheets[0]!, box = sheet.box, chunks = [];
  let bytes = 0, excludedHiddenRows = 0, excludedHiddenCols = 0;
  checkArea(box, config.maxRangeCells);
  const sweep = mergeSweep(sheet.merges, config.maxMergeChecks);
  const anchors = new Set(sheet.merges.map(merge => `${merge.firstRow}:${merge.firstCol}`));
  const useRecalculated = workbook && Boolean('recalculation' in raw && raw.recalculation);
  const contentMode = options.content ?? 'visible';
  const hiddenMeta = workbook ? sheetHiddenMeta(sheet.sheet) : undefined;
  const wbSelection = workbook ? (resolved.selection as import('./grid-types.js').Selection) : undefined;
  const revealSelected = Boolean(workbook && wbSelection?.sheet && (wbSelection.range || hiddenMeta?.isHiddenSheet));
  const includedCols: number[] = [];
  if (box) {
    for (let col = box.firstCol; col <= box.lastCol; col++) {
      const colHidden = hiddenMeta ? isColHidden(hiddenMeta, col) : false;
      if (contentMode === 'visible' && !revealSelected && colHidden) {
        excludedHiddenCols++;
        continue;
      }
      includedCols.push(col);
    }
    const onlyHiddenCols = contentMode === 'hidden' && hiddenMeta && !hiddenMeta.isHiddenSheet && !hiddenMeta.hiddenRows.size;
    for (let row = box.firstRow; row <= box.lastRow; row++) {
      sweep.advance(row);
      const rowKind = hiddenMeta ? rowHiddenKind(hiddenMeta, row) : undefined;
      if (contentMode === 'visible' && !revealSelected && rowKind) {
        excludedHiddenRows++;
        continue;
      }
      if (contentMode === 'hidden' && hiddenMeta && !hiddenMeta.isHiddenSheet && !rowKind && !onlyHiddenCols) {
        continue;
      }
      const cols = onlyHiddenCols ? includedCols.filter(col => isColHidden(hiddenMeta!, col)) : includedCols;
      if (!cols.length) continue;
      const values = [];
      for (const col of cols) {
        const key = `${row}:${col}`;
        const isFollower = !anchors.has(key) && sweep.covers(col);
        if (!workbook && isFollower && sheet.records.has(key)) failure('Document table anchor overlaps another span.');
        values.push(quote(isFollower ? '' : delimitedValue(sheet.records.get(key), workbook, useRecalculated), delimiter));
      }
      const line = values.join(delimiter) + '\r\n';
      bytes += Buffer.byteLength(line);
      if (bytes > (options.maxExportBytes ?? config.maxAuditBytes)) failure('Delimited export exceeds its byte budget; choose a smaller selection.', true);
      chunks.push(line);
    }
  }
  const metadata = { delimiter, encoding: 'utf-8', lineEnding: 'CRLF',
    sourceKind: workbook ? 'workbook' : 'document-table', selection: resolved.selection,
    sheet: workbook ? sheet.name : undefined, table: workbook ? undefined : sheet.name,
    sourceRange: box ? rangeName(box, workbook) : null, dateSystem: raw.dateSystem, valueOrigin: raw.valueOrigin,
    formulaPolicy: useRecalculated ? 'recalculated values; source expressions retained in cells' : 'stored expressions; no evaluation or recalculation', cacheFreshness: 'unverified',
    ...('recalculation' in raw && raw.recalculation ? { recalculation: raw.recalculation } : {}),
    missingCells: workbook ? 'implicit blank; annotated coordinates have kind missing' : 'implicit blank; absent from cells',
    mergedFollowers: 'empty fields; anchors identified by merges',
    cells: sheet.auditCells, merges: sheet.merges.filter(merge => box && intersect(box, merge)).map(merge => workbook
      ? { ...merge.raw, anchorOutsideSelection: !contains(box!, merge.firstRow, merge.firstCol) } : merge.raw),
    hiddenRows: sheet.sheet?.hiddenRows ?? [], hiddenColumns: sheet.sheet?.hiddenColumns ?? [],
    sheetState: sheet.sheet?.state, formulaRanges: sheet.sheet?.formulaRanges ?? [],
    objects: sheet.sheet?.objects ?? [], coverage: raw.coverage ?? { recognitionAccuracy: 'unverified' },
    calculationSettings: raw.calculationSettings, definedNames: raw.definedNames, autoFilter: sheet.sheet?.autoFilter,
    tableProvenance: sheet.table?.prov,
    caveat: 'Delimited fields cannot distinguish missing cells, empty strings, exact types, merged coverage, or formula cache states; consult this sidecar. Formula text is not sanitized or evaluated.' };
  const semanticsBytes = Buffer.from(JSON.stringify(metadata));
  if (semanticsBytes.length > config.maxAuditBytes) failure('Delimited semantics sidecar exceeds its artifact byte budget.', true);
  return { bytes: Buffer.from(chunks.join('')), metadata, semanticsBytes, extension: delimiter === ',' ? 'csv' : 'tsv',
    mime: delimiter === ',' ? 'text/csv' : 'text/tab-separated-values', excludedHiddenRows, excludedHiddenCols };
}

const safeHref = (value: string) => /^(?:https?:|mailto:)/iu.test(value);
const escapeHtmlAttr = (value: string) => value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;');
const escapeMdHeading = (value: string) => value.replace(/\r\n?|\n/g, ' ').replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');

function formatSheetCommentsMarkdown(comments: readonly { cell: string; items: readonly { author?: string; text: string }[] }[], append: (line: string) => void) {
  if (!comments.length) return;
  append('');
  append('### Comments');
  append('');
  for (const { cell, items } of comments) {
    for (const item of items) {
      const header = item.author ? `- **${cell}** (${item.author}):` : `- **${cell}**:`;
      const lines = item.text.replace(/\r\n?/g, '\n').split('\n');
      if (lines.length === 1) {
        append(`${header} ${lines[0]}`);
      } else {
        append(header);
        for (const line of lines) append(`  ${line}`);
      }
    }
  }
}

export function exportWorkbookPortable(raw: WorkbookIR, options: GridOptions = {}, format: 'html' | 'markdown' = 'html'): string {
  const config = policy(options);
  const { sheets, selection } = workbookSheets(raw, { ...config, maxSelectedCells: Number.MAX_SAFE_INTEGER });
  const html = (value: string) => value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
  const output: string[] = [];
  let bytes = 0;
  const append = (line: string) => {
    bytes += Buffer.byteLength(line) + 1;
    if (bytes > (options.maxExportBytes ?? config.maxAuditBytes)) failure('Workbook export exceeds its byte budget.', true);
    output.push(line);
  };
  let sheetNumber = 0;
  for (const sheet of sheets) {
    if (!sheet.expanded) continue;
    sheetNumber++;
    const box = sheet.box;
    checkArea(box, config.maxRangeCells);
    const comments: { cell: string; items: readonly { author?: string; text: string }[] }[] = [];
    const spans = box ? sheet.merges.filter(merge => contains(box, merge.firstRow, merge.firstCol)) : [];
    const outsideMerges = box ? sheet.merges.filter(merge => !contains(box, merge.firstRow, merge.firstCol) && intersect(box, merge)) : [];
    const columns = box ? box.lastCol - box.firstCol + 1 : 0;
    const usePipeTable = format === 'markdown' && !!box && !spans.length && !outsideMerges.length && columns <= 256;
    const { keepObject } = drawingScope(sheet.sheet, selection, options.content);
    const drawingView = worksheetDrawings(sheet.sheet?.objects, options, keepObject);
    const { drawings, pictures, diagrams, relations } = drawingView;
    const charts = (sheet.sheet?.objects?.flatMap(item => item.drawing?.charts ?? []) ?? []).filter(chart => keepObject(chart.hidden));
    const hasDrawings = pictures.length || drawings.length || diagrams.length || relations.length || charts.some(hasChartMatrix);
    if (format === 'markdown') {
      if (output.length) append('');
      append(`## ${escapeMdHeading(sheet.name)}`);
      append('');
      for (const line of portableDiagrams(drawingView, format)) append(line);
      for (const shape of drawings) {
        const nonEmpty = shape.paragraphs.filter(p => p.trim());
        if (!nonEmpty.length) continue;
        const loc = shape.range ? ` (${shape.range})` : '';
        append(`> **Drawing text${loc}:**`);
        for (const p of nonEmpty) {
          for (const line of p.replace(/\r\n?/g, '\n').split('\n')) append(`> ${line}`);
        }
        append('');
      }
      for (const chart of charts) if (hasChartMatrix(chart)) {
        for (const line of portableChart(chart, format, chart.name, chart.range)) append(line);
      }
    } else {
      append(`<section><h2>${html(sheet.name)}</h2>`);
      for (const line of portableDiagrams(drawingView, format)) append(line);
      if (drawings.some(shape => shape.paragraphs.some(p => p.trim()))) {
        append('<aside class="sheet-drawings">');
        for (const shape of drawings) {
          const nonEmpty = shape.paragraphs.filter(p => p.trim());
          if (!nonEmpty.length) continue;
          const loc = shape.range ? ` data-range="${escapeHtmlAttr(shape.range)}"` : '';
          append(`<div class="drawing-text"${loc}>${nonEmpty.map(p => `<p>${html(p).replace(/\r\n?|\n/g, '<br>')}</p>`).join('')}</div>`);
        }
        append('</aside>');
      }
      for (const chart of charts) if (hasChartMatrix(chart)) {
        for (const line of portableChart(chart, format, chart.name, chart.range)) append(line);
      }
    }
    for (const { image } of drawingPictures(pictures)) {
      append(portablePicture(image, options.imageAssets, format));
      if (format === 'markdown') append('');
    }
    if (format === 'html' && box) append('<table>');
    if (usePipeTable && box) {
      for (let row = box.firstRow; row <= box.lastRow; row++) {
        const values: string[] = [];
        for (let col = box.firstCol; col <= box.lastCol; col++) {
          const coord = address(row, col);
          const portable = worksheetCellPortable(sheet.records.get(`${row}:${col}`)?.cell as WorkbookCell);
          let value = portable.image ? '' : portable.text;
          if (portable.hyperlink) {
            value = value ? `${value} (${portable.hyperlink})` : portable.hyperlink;
          }
          if (portable.comments?.length) {
            comments.push({ cell: coord, items: portable.comments });
            value = value ? `${value} [comment ${coord}]` : `[comment ${coord}]`;
          }
          const body = markdownTableCell(value);
          const picture = portable.image && portablePicture(portable.image, options.imageAssets, 'markdown');
          values.push([picture, body].filter(Boolean).join(' '));
        }
        append(markdownTableRow(values));
        if (row === box.firstRow) append(markdownTableSeparator(columns));
      }
    } else if (box) {
      if (format === 'markdown') append('<table>');
      const anchors = new Map(spans.map(merge => [`${merge.firstRow}:${merge.firstCol}`, merge]));
      const sweep = mergeSweep(spans, config.maxMergeChecks);
      const outside = mergeSweep(outsideMerges, config.maxMergeChecks);
      for (let row = box.firstRow; row <= box.lastRow; row++) {
        sweep.advance(row);
        outside.advance(row);
        const cells = [];
        for (let col = box.firstCol; col <= box.lastCol; col++) {
          const key = `${row}:${col}`, anchor = anchors.get(key), coord = address(row, col);
          if (!anchor && sweep.covers(col)) continue;
          const portable = outside.covers(col) ? { text: '' } : worksheetCellPortable(sheet.records.get(key)?.cell as WorkbookCell);
          const attrs = (anchor
            ? ` rowspan="${Math.min(anchor.lastRow, box.lastRow) - row + 1}" colspan="${Math.min(anchor.lastCol, box.lastCol) - col + 1}"` : '')
            + (portable.formula ? ` data-formula="${escapeHtmlAttr(portable.formula)}"` : '')
            + (format === 'html' && portable.fill ? ` style="background-color:${escapeHtmlAttr(portable.fill)}"` : '');
          let inner = portable.image ? portablePicture(portable.image, options.imageAssets, 'html') : html(portable.text);
          if (portable.hyperlink) {
            inner = safeHref(portable.hyperlink)
              ? `<a href="${escapeHtmlAttr(portable.hyperlink)}">${inner || html(portable.hyperlink)}</a>`
              : inner ? `${inner} (${html(portable.hyperlink)})` : html(portable.hyperlink);
          }
          if (portable.comments?.length) {
            comments.push({ cell: coord, items: portable.comments });
            inner += `${inner ? ' ' : ''}<a href="#sheet-${sheetNumber}-comment-${coord}">[comment ${coord}]</a>`;
          }
          cells.push(`<td data-cell="${coord}"${attrs}>${inner}</td>`);
        }
        append(`<tr>${cells.join('')}</tr>`);
      }
      if (format === 'markdown') append('</table>');
    } else if (!hasDrawings && format === 'markdown') {
      append('*(empty sheet)*');
    }
    if (format === 'markdown') {
      formatSheetCommentsMarkdown(comments, append);
    } else {
      if (box) append('</table>');
      if (comments.length) {
        append('<aside class="sheet-comments"><h3>Comments</h3><ul>');
        for (const { cell, items } of comments) {
          for (const item of items) {
            const label = item.author ? `<strong>${html(cell)}</strong> (${html(item.author)}): ` : `<strong>${html(cell)}</strong>: `;
            append(`<li id="sheet-${sheetNumber}-comment-${cell}" data-cell="${cell}">${label}${html(item.text).replace(/\r\n?|\n/g, '<br>')}</li>`);
          }
        }
        append('</ul></aside>');
      }
      append('</section>');
    }
  }
  return output.join('\n');
}
