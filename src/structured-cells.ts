import { formatHasTime, hasStoredValue } from './cell-records.js';
import type { DocumentConfig } from './config.js';
import { columnName, ensureTableDimensions, gridPolicy, parseAddress, parseRange, tableSheet } from './grid.js';
import type { CellValue, Rectangle, Selection, TableCell, TableIR, WorkbookCell, WorkbookIR, WorksheetIR, WorksheetReading, WorksheetRowRun } from './grid-types.js';
import { mergeSweep } from './merge-sweep.js';
import type { ResourceRegistry } from './resource-registry.js';
import type { ResourceState, TextResource } from './resource-types.js';
import { contentModeFromRoute } from './resource-uri.js';
import { readWorkbookEvidence } from './xlsx/workbook-evidence.js';
import { isColHidden, rowHiddenKind, sheetHiddenMeta } from './xlsx/workbook-hidden.js';
import { cellPicture } from './xlsx/worksheet-images.js';
import { parseWorksheetRoute } from './xlsx/workbook-routes.js';

export type StructuredCellKind = 'string' | 'number' | 'boolean' | 'date' | 'error' | 'blank' | 'missing' | 'image';

export interface StructuredCell {
  ref: string;
  row: number;
  col: number;
  value: string | number | boolean | null;
  kind?: StructuredCellKind;
  formula?: string;
  comment?: string;
  link?: string;
}

export type CellResolver = (
  lines: readonly { number: number; role?: string }[],
  signal?: AbortSignal,
) => Promise<ReadonlyMap<number, StructuredCell[]>>;

function contains(box: Rectangle, row: number, col: number): boolean {
  return box.firstRow <= row && row <= box.lastRow && box.firstCol <= col && col <= box.lastCol;
}

function intersect(a: Rectangle, b: Rectangle): boolean {
  return Math.max(a.firstRow, b.firstRow) <= Math.min(a.lastRow, b.lastRow)
    && Math.max(a.firstCol, b.firstCol) <= Math.min(a.lastCol, b.lastCol);
}

function resolveRowFromRuns(
  runs: readonly WorksheetRowRun[],
  lineNumber: number,
  allowContinuation: boolean,
): number | undefined {
  let lo = 0, hi = runs.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (runs[mid]!.startLine <= lineNumber) lo = mid + 1;
    else hi = mid;
  }
  const run = runs[lo - 1];
  if (!run) return undefined;
  const delta = lineNumber - run.startLine;
  if (delta < 0 || delta >= run.rowCount * run.linesPerRow) return undefined;
  if (!allowContinuation && delta % run.linesPerRow !== 0) return undefined;
  return run.firstRow + Math.floor(delta / run.linesPerRow);
}

function resolveScalarValue(
  cell: CellValue,
  numberFormat?: string,
): { value: string | number | boolean | null; kind: StructuredCellKind } {
  if (cell.kind === 'number') {
    if (typeof cell.value === 'number' && Number.isFinite(cell.value)) {
      return { value: cell.value, kind: 'number' };
    }
    const parsed = Number(cell.rawNumericText ?? cell.value);
    return Number.isFinite(parsed)
      ? { value: parsed, kind: 'number' }
      : { value: String(cell.rawNumericText ?? cell.value ?? ''), kind: 'string' };
  }
  if (cell.kind === 'boolean') {
    return { value: cell.value === true, kind: 'boolean' };
  }
  if (cell.kind === 'error') {
    return { value: String(cell.value ?? ''), kind: 'error' };
  }
  if (cell.kind === 'date') {
    const normalized = cell.normalizedValue ?? (cell.rawNumericText === undefined && cell.value !== undefined ? String(cell.value) : undefined);
    if (normalized !== undefined) {
      const formatted = !formatHasTime(numberFormat) ? normalized.replace(/T00:00:00(?:\.0+)?$/u, '') : normalized;
      return { value: formatted, kind: 'date' };
    }
    return { value: String(cell.rawNumericText ?? cell.value ?? ''), kind: 'date' };
  }
  return {
    value: cell.readingValue ?? (typeof cell.value === 'string' ? cell.value : cell.value === undefined || cell.value === null ? '' : String(cell.value)),
    kind: 'string',
  };
}

function toStructuredWorkbookCell(
  ref: string,
  row: number,
  col: number,
  cell: WorkbookCell | undefined,
): StructuredCell {
  if (!cell) {
    return { ref, row, col, value: null, kind: 'blank' };
  }
  let value: string | number | boolean | null = null;
  let kind: StructuredCellKind | undefined;
  let formula: string | undefined;

  if (cellPicture(cell)) {
    kind = 'image';
    value = cell.richImage?.alt ?? cell.richImage?.route ?? null;
  } else if (cell.kind === 'formula') {
    formula = (cell.formula ?? '').replace(/^=/u, '') || '?';
    const active = cell.recalculated ?? cell.cached;
    if (!active || active.status === 'missing') {
      value = null;
    } else if (active.status === 'empty-result') {
      value = '';
      kind = 'string';
    } else if (active.status === 'error') {
      value = String(active.value ?? '');
      kind = 'error';
    } else if (active.status === 'present') {
      ({ value, kind } = resolveScalarValue(active, cell.numberFormat));
    }
  } else if (cell.kind === 'blank') {
    value = '';
    kind = 'blank';
  } else if (cell.kind === 'missing') {
    value = null;
    kind = 'missing';
  } else {
    ({ value, kind } = resolveScalarValue(cell, cell.numberFormat));
  }

  const target = cell.hyperlink?.target ?? cell.hyperlink?.location;
  const link = typeof target === 'string' && target.length > 0 ? target : undefined;
  const comment = cell.comments?.length
    ? cell.comments.map(c => c.author ? `${c.author}: ${c.text}` : c.text).join('\n')
    : undefined;

  return {
    ref,
    row,
    col,
    value,
    ...(kind !== undefined ? { kind } : {}),
    ...(formula !== undefined ? { formula } : {}),
    ...(comment !== undefined ? { comment } : {}),
    ...(link !== undefined ? { link } : {}),
  };
}

function buildWorksheetRowsExtractor(
  sheet: WorksheetIR,
  reading: WorksheetReading,
  selection: Selection,
  contentMode: ReturnType<typeof contentModeFromRoute>,
  maxMergeChecks: number,
  targetRows: ReadonlySet<number>,
): ReadonlyMap<number, StructuredCell[]> {
  const result = new Map<number, StructuredCell[]>();
  if (!targetRows.size) return result;
  const requested = selection.range
    ? parseRange(selection.range)
    : reading.range
      ? parseRange(reading.range)
      : sheet.selectedRange
        ? parseRange(sheet.selectedRange)
        : sheet.contentRange
          ? parseRange(sheet.contentRange)
          : null;

  const byRow = new Map<number, Map<number, WorkbookCell>>();
  let box = requested;
  for (const cell of sheet.cells ?? []) {
    const { row, col } = parseAddress(cell.address);
    if (requested && !contains(requested, row, col)) continue;
    box = box
      ? {
          firstRow: Math.min(box.firstRow, row),
          firstCol: Math.min(box.firstCol, col),
          lastRow: Math.max(box.lastRow, row),
          lastCol: Math.max(box.lastCol, col),
        }
      : { firstRow: row, firstCol: col, lastRow: row, lastCol: col };
    if (targetRows.has(row)) {
      let cols = byRow.get(row);
      if (!cols) {
        cols = new Map<number, WorkbookCell>();
        byRow.set(row, cols);
      }
      cols.set(col, cell);
    }
  }

  const merges: (Rectangle & { range: string })[] = [];
  const anchors = new Map<string, string>();
  for (const merge of sheet.merges ?? []) {
    const area = parseRange(merge.range);
    if (requested && !intersect(requested, area)) continue;
    merges.push({ ...area, range: merge.range });
    if (!box || contains(box, area.firstRow, area.firstCol)) {
      anchors.set(`${area.firstRow}:${area.firstCol}`, merge.range);
      if (targetRows.has(area.firstRow)) {
        let cols = byRow.get(area.firstRow);
        if (!cols) {
          cols = new Map<number, WorkbookCell>();
          byRow.set(area.firstRow, cols);
        }
        if (!cols.has(area.firstCol)) {
          cols.set(area.firstCol, { address: `${columnName(area.firstCol)}${area.firstRow}`, kind: 'blank', value: '' });
        }
      }
    }
  }
  if (!box) return result;

  const hiddenMeta = sheetHiddenMeta(sheet);
  const revealSelected = Boolean(selection.sheet && (selection.range || hiddenMeta.isHiddenSheet));
  const foldHiddenVisible = contentMode === 'visible' && !revealSelected;
  const sweep = mergeSweep(merges, maxMergeChecks);

  const sortedTargetRows = [...targetRows].sort((a, b) => a - b);
  for (const row of sortedTargetRows) {
    sweep.advance(row);
    const colsMap = byRow.get(row);
    if (!colsMap?.size) continue;
    const rowKind = rowHiddenKind(hiddenMeta, row);
    if (foldHiddenVisible && rowKind) continue;
    const sortedCols = [...colsMap.keys()].sort((a, b) => a - b);
    const cells: StructuredCell[] = [];
    for (const col of sortedCols) {
      if (!contains(box, row, col)) continue;
      const colHidden = isColHidden(hiddenMeta, col);
      if (foldHiddenVisible && colHidden) continue;
      if (contentMode === 'hidden' && !hiddenMeta.isHiddenSheet && !rowKind && !colHidden) continue;
      const key = `${row}:${col}`;
      const mergeRange = anchors.get(key);
      let cell = colsMap.get(col);
      if (!mergeRange && sweep.covers(col)) {
        if (!cell?.comments?.length) continue;
        cell = { address: cell.address, kind: 'missing', comments: cell.comments };
      }
      if (!mergeRange && !cell?.comments?.length && !hasStoredValue(cell)) continue;
      const addr = `${columnName(col)}${row}`;
      cells.push(toStructuredWorkbookCell(mergeRange ?? addr, row, col, cell));
    }
    if (cells.length) result.set(row, cells);
  }
  return result;
}

function isWorkbookIR(raw: unknown): raw is WorkbookIR {
  return Boolean(raw && typeof raw === 'object' && Array.isArray((raw as WorkbookIR).sheets));
}

function extractTableIR(raw: unknown): TableIR | undefined {
  if (!raw || typeof raw !== 'object') return undefined;
  const candidate = raw as TableIR & { table?: TableIR };
  if (candidate.data?.table_cells || candidate.table_cells || candidate.cells) return candidate;
  if (candidate.table && (candidate.table.data?.table_cells || candidate.table.table_cells || candidate.table.cells)) {
    return candidate.table;
  }
  return undefined;
}

function buildDocumentTableResolver(
  table: TableIR,
  resource: TextResource,
  config: DocumentConfig,
): CellResolver | undefined {
  const runs = resource.tableRows?.length
    ? resource.tableRows
    : resource.tableContexts?.flatMap(context => context.rows ?? []) ?? [];
  let lineToRow: Map<number, number> | undefined;
  if (!runs.length) {
    lineToRow = new Map<number, number>();
    const seenRows = new Set<number>();
    for (const block of resource.blocks ?? []) {
      const loc = block.locations?.[0];
      const row = loc?.coordinateSpace === 'table-local' ? loc.rows?.[0] : undefined;
      if (row && row >= 1 && !seenRows.has(row)) {
        seenRows.add(row);
        lineToRow.set(block.startLine, row);
      }
    }
    if (!lineToRow.size) return undefined;
  }

  let cachedRows: Map<number, StructuredCell[]> | undefined;
  return async lines => {
    const out = new Map<number, StructuredCell[]>();
    const needed: { line: { number: number; role?: string }; row: number }[] = [];
    for (const line of lines) {
      const row = runs.length
        ? resolveRowFromRuns(runs, line.number, line.role === 'hit')
        : lineToRow!.get(line.number);
      if (row !== undefined) needed.push({ line, row });
    }
    if (!needed.length) return out;
    if (!cachedRows) {
      cachedRows = new Map<number, StructuredCell[]>();
      const opts = gridPolicy({ maxRangeCells: config.maxRangeCells });
      const projected = tableSheet(ensureTableDimensions(table), opts);
      const box = projected.box;
      if (box) {
        const anchors = new Map(projected.merges.map(m => [`${m.firstRow}:${m.firstCol}`, m]));
        const sweep = mergeSweep(projected.merges, opts.maxMergeChecks);
        for (let r = box.firstRow; r <= box.lastRow; r++) {
          sweep.advance(r);
          const rowCells: StructuredCell[] = [];
          for (let c = box.firstCol; c <= box.lastCol; c++) {
            const key = `${r}:${c}`;
            const merge = anchors.get(key);
            if (!merge && sweep.covers(c)) continue;
            const record = projected.records.get(key);
            const text = record?.text ?? (record?.cell as TableCell | undefined)?.text ?? '';
            if (!merge && !record) continue;
            const ref = merge ? `r${r}c${c}:r${merge.lastRow}c${merge.lastCol}` : `r${r}c${c}`;
            rowCells.push({ ref, row: r, col: c, value: text, kind: 'string' });
          }
          if (rowCells.length) cachedRows.set(r, rowCells);
        }
      }
    }
    for (const { line, row } of needed) {
      const cells = cachedRows.get(row);
      if (cells?.length) out.set(line.number, cells);
    }
    return out;
  };
}

export function createCellResolver(
  registry: Pick<ResourceRegistry, 'bytes'>,
  state: ResourceState,
  route: string,
  resource: TextResource,
  config: DocumentConfig,
): CellResolver | undefined {
  const sheetsMeta = resource.workbookSheets;
  const evidence = resource.workbookEvidence;
  const inlineBook = isWorkbookIR(resource.raw) ? resource.raw : undefined;
  if (sheetsMeta?.length && (evidence || inlineBook)) {
    const contentMode = contentModeFromRoute(route);
    const parsedWorksheet = parseWorksheetRoute(route);
    const loadedSheets = new Map<number, WorksheetIR>();
    return async (lines, signal) => {
      const out = new Map<number, StructuredCell[]>();
      if (!lines.length) return out;
      const lineToSheetRow = new Map<number, { reading: WorksheetReading; row: number }>();
      const rowsBySheet = new Map<number, Set<number>>();
      const emittedRowsInSheet = new Map<number, Set<number>>();

      for (const line of lines) {
        const allowCont = line.role === 'hit';
        for (const sheetReading of sheetsMeta) {
          if (line.number < sheetReading.startLine || line.number > sheetReading.endLine) continue;
          const excelRow = resolveRowFromRuns(sheetReading.rows, line.number, allowCont);
          if (excelRow === undefined) break;
          let emitted = emittedRowsInSheet.get(sheetReading.index);
          if (!emitted) {
            emitted = new Set<number>();
            emittedRowsInSheet.set(sheetReading.index, emitted);
          }
          if (emitted.has(excelRow)) break;
          emitted.add(excelRow);
          lineToSheetRow.set(line.number, { reading: sheetReading, row: excelRow });
          let set = rowsBySheet.get(sheetReading.index);
          if (!set) {
            set = new Set<number>();
            rowsBySheet.set(sheetReading.index, set);
          }
          set.add(excelRow);
          break;
        }
      }
      if (!rowsBySheet.size) return out;

      for (const [sheetIndex, neededRows] of rowsBySheet) {
        let ir = loadedSheets.get(sheetIndex);
        if (!ir) {
          if (inlineBook) {
            ir = inlineBook.sheets[sheetIndex - 1] ?? inlineBook.sheets.find(s => s.name === sheetsMeta.find(m => m.index === sheetIndex)?.name);
          } else if (evidence) {
            const slot = evidence.sheets.length === 1 ? 0 : sheetIndex - 1;
            const file = evidence.sheets[slot];
            if (file) {
              const partial = await readWorkbookEvidence(registry, state, { ...evidence, sheets: [file] }, signal);
              ir = partial.sheets[0];
            }
          }
          if (ir) loadedSheets.set(sheetIndex, ir);
        }
        if (!ir) continue;
        const reading = sheetsMeta.find(m => m.index === sheetIndex)!;
        const selection: Selection = evidence?.selection ?? (
          parsedWorksheet?.kind === 'reading'
            ? { sheet: reading.name, ...(parsedWorksheet.range ? { range: parsedWorksheet.range } : {}) }
            : {}
        );
        const extracted = buildWorksheetRowsExtractor(
          ir,
          reading,
          selection,
          contentMode,
          Number.MAX_SAFE_INTEGER,
          neededRows,
        );
        for (const [lineNo, target] of lineToSheetRow) {
          if (target.reading.index !== sheetIndex) continue;
          const cells = extracted.get(target.row);
          if (cells?.length) out.set(lineNo, cells);
        }
      }
      return out;
    };
  }

  const table = resource.table ?? extractTableIR(resource.raw);
  if (table) {
    return buildDocumentTableResolver(table, resource, config);
  }
  return undefined;
}
