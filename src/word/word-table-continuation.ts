import { wrappedCells } from '../table-records.js';
import { quoteCell } from '../cell-records.js';
import type { Rectangle, TableContinuationContext, TableReadingLine, WorksheetMergeContext, WorksheetRowRun } from '../grid-types.js';
import type { Segment } from './word-projection-core.js';
import type { WordObject } from './word-types.js';

interface AnchorCell {
  area: Rectangle;
  text: string;
  parts: Segment[];
}

function headerEndRow(table: WordObject, cells: ReadonlyMap<string, AnchorCell>, rows: number, format: 'pipe' | 'records'): number {
  const metaRows = Array.isArray(table.attributes.rows) ? table.attributes.rows as { index?: number; header?: boolean }[] : [];
  let marked = 0;
  for (const item of metaRows) {
    if (item.header !== true || item.index !== marked + 1 || marked >= 4) break;
    marked++;
  }
  if (marked || format === 'pipe') return marked || 1;

  const head = [...cells.values()].filter(cell => cell.area.firstRow <= 3);
  let end = 1;
  while (end < Math.min(3, rows - 1)) {
    const next = head.filter(cell => cell.area.firstRow === end + 1 && cell.text.trim());
    const textLabels = next.length >= 2 && next.every(cell => cell.parts.some(part => !part.generated && /\p{L}/u.test(part.text)));
    const vertical = head.some(({ area }) => area.firstRow <= end && area.lastRow === end + 1);
    const grouped = textLabels && head.some(({ area }) => area.firstRow === end && area.firstCol < area.lastCol
      && next.filter(cell => cell.area.firstCol >= area.firstCol && cell.area.lastCol <= area.lastCol).length >= 2);
    if (!vertical && !grouped) break;
    end++;
  }
  return end;
}

export function wordTableContinuation(table: WordObject, cells: ReadonlyMap<string, AnchorCell>, rows: number,
  format: 'pipe' | 'records', attribution: readonly TableReadingLine[], startLine: number, endLine: number): TableContinuationContext | undefined {
  const wrapped = wrappedCells(attribution);
  if (rows < 2 && !wrapped.wrappedCells) return;
  const rowLines = new Map<number, { startLine: number; endLine: number }>();
  for (const { row, line } of attribution) {
    if (!row) continue;
    const number = startLine + line;
    const span = rowLines.get(row);
    if (span) span.endLine = number;
    else rowLines.set(row, { startLine: number, endLine: number });
  }
  const first = rowLines.get(1), last = rowLines.get(headerEndRow(table, cells, rows, format));
  const header = first && last && last.endLine < endLine ? { startLine: first.startLine, endLine: last.endLine } : undefined;

  const merges: WorksheetMergeContext[] = [];
  for (const { area, text } of cells.values()) {
    const { firstRow, lastRow, firstCol, lastCol } = area;
    if (lastRow <= firstRow) continue;
    const value = text.trim();
    if (!value) continue;
    const scalars: string[] = [];
    for (const scalar of value) {
      scalars.push(scalar);
      if (scalars.length > 160) break;
    }
    const preview = scalars.length > 160 ? `${scalars.slice(0, 160).join('')}…` : value;
    const token = `r${firstRow}c${firstCol}:r${lastRow}c${lastCol}=${quoteCell(preview)}`;
    if (Buffer.byteLength(token) <= 440) merges.push({ firstRow, lastRow, token });
  }
  if (!header && !merges.length && !wrapped.wrappedCells) return;
  if (!merges.length) return { startLine, endLine, ...(header && { header }), ...wrapped };
  merges.sort((a, b) => a.firstRow - b.firstRow || a.lastRow - b.lastRow);

  const runs: WorksheetRowRun[] = [];
  for (const [row, span] of rowLines) {
    const linesPerRow = span.endLine - span.startLine + 1;
    const prior = runs.at(-1);
    if (prior && prior.linesPerRow === linesPerRow && prior.firstRow + prior.rowCount === row
      && prior.startLine + prior.rowCount * linesPerRow === span.startLine) prior.rowCount++;
    else runs.push({ startLine: span.startLine, firstRow: row, rowCount: 1, linesPerRow });
  }
  return { startLine, endLine, ...(header ? { header } : {}), ...wrapped, rows: runs, merges };
}
