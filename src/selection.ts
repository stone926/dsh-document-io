import { DEFAULT_CONFIG } from './config.js';
import type { Selection } from './grid-types.js';
import { isWorkbook } from './document-formats.js';
import { DocumentError } from './errors.js';

export function invalidSelection(reason: string, message: string): never {
  throw new DocumentError('INVALID_ARGS', message, { stage: 'inspect', backend: 'workbook', reason });
}
export function selectionCell(value: string) {
  const match = /^\$?([A-Z]{1,3})\$?([1-9][0-9]{0,6})$/i.exec(value);
  if (!match) invalidSelection('range-invalid', 'range must be one A1 cell or a closed A1:D20 rectangle in the selected sheet');
  const column = [...match[1]!.toUpperCase()].reduce((result, letter) => result * 26 + letter.charCodeAt(0) - 64, 0);
  const row = Number(match[2]);
  if (column > 16384 || row > 1048576) invalidSelection('range-invalid', 'range exceeds the Excel worksheet boundaries (XFD1048576)');
  return { column, row, address: `${match[1]!.toUpperCase()}${row}` };
}

export function worksheetRangeSegment(range: string): string {
  const [start, end = start] = range.split(':');
  return `${start}-${end}`;
}

export function normalizeSelection(format: string, args: { sheet?: unknown; range?: unknown } = {}, caps: { maxRangeCells?: number } = {}): Selection | undefined {
  const { sheet, range } = args;
  if (!isWorkbook(format)) {
    if (sheet !== undefined || range !== undefined) invalidSelection('range-invalid', 'sheet and range are supported only for XLSX/XLS workbooks');
    return undefined;
  }
  const result: Selection = {};
  if (sheet !== undefined) {
    if (typeof sheet !== 'string' || !sheet.trim() || /[\u0000-\u001f]/.test(sheet) || sheet.length > 31) invalidSelection('sheet-invalid', 'sheet must be an exact, non-empty worksheet name');
    result.sheet = sheet;
  }
  if (range !== undefined) {
    if (sheet === undefined) invalidSelection('sheet-required', 'range requires the exact sheet name');
    result.range = closedRange(range, caps.maxRangeCells).address;
  }
  return result;
}

export function closedRange(range: unknown, maximum = DEFAULT_CONFIG.maxRangeCells) {
  if (typeof range !== 'string') invalidSelection('range-invalid', 'range must be an A1 string');
  const parts = range.split(':');
  if (parts.length > 2) invalidSelection('range-invalid', 'range must be a single closed rectangle');
  const start = selectionCell(parts[0]!);
  const end = parts.length === 2 ? selectionCell(parts[1]!) : start;
  if (start.column > end.column || start.row > end.row) invalidSelection('range-invalid', 'range endpoints must be in increasing row and column order');
  const cells = (end.column - start.column + 1) * (end.row - start.row + 1);
  if (cells > maximum) invalidSelection('range-too-large', `range exceeds the ${maximum}-cell selection budget; choose a smaller range`);
  return { address: start.address === end.address ? start.address : `${start.address}:${end.address}`, cells };
}
