import type { AdapterCaps } from '../config.js';
import type { Selection } from '../grid-types.js';
import { closedRange, invalidSelection as invalid, normalizeSelection, selectionCell } from '../selection.js';

export interface WorksheetProbe {
  references: WorksheetReference[];
  index?: number;
}

type Axis = { kind: 'rows' | 'columns'; start: string; end: string };

// Only closed, sheet-qualified selections can become resource routes. Open axes
// and implicit sheets stay in the view until the workbook revision is bound.
export interface WorksheetReference {
  allSheets?: true;
  sheet?: string;
  range?: string;
  axis?: Axis;
}

const CELL = /^\$?[A-Z]{1,3}\$?\d{1,7}$/iu;
const QUOTED = /^'((?:[^']|'')*)'(?:!(.*))?$/u;

export function sheetReference(name: string): string {
  return /^[\p{L}_][\p{L}\p{N}_.]*$/u.test(name) && !CELL.test(name)
    ? name : "'" + name.replaceAll("'", "''") + "'";
}

export function formatReference({ sheet, range, axis, allSheets }: WorksheetReference): string {
  if (allSheets) return '*';
  const address = axis ? axis.start + ':' + axis.end : range;
  return sheet === undefined ? address! : sheetReference(sheet) + (address ? '!' + address : '');
}

function parseArea(value: string): Axis | undefined {
  const rows = /^\$?([1-9]\d{0,6}):\$?([1-9]\d{0,6})$/u.exec(value);
  const cols = /^\$?([A-Z]{1,3}):\$?([A-Z]{1,3})$/iu.exec(value);
  const match = rows ?? cols;
  if (!match) return undefined;
  const start = match[1]!.toUpperCase(), end = match[2]!.toUpperCase();
  const ordinal = (s: string) => rows ? selectionCell('A' + s).row : selectionCell(s + '1').column;
  if (ordinal(start) > ordinal(end)) invalid('range-invalid', 'range endpoints must be in increasing order');
  return { kind: rows ? 'rows' : 'columns', start, end };
}

function parseReference(raw: unknown, maxCells: number): WorksheetReference {
  if (typeof raw !== 'string' || !raw.trim() || raw.length > 256) {
    invalid('range-invalid', 'range must be a worksheet name or A1 reference such as Sales!A1:F20, Sales!2:8 or Sales!B:D');
  }
  const value = raw.trim();
  let sheet: string | undefined, address: string | undefined;
  if (value.startsWith("'")) {
    const match = QUOTED.exec(value);
    if (!match) invalid('range-invalid', "Quote worksheet names as 'Sales Q1'!A1 and double embedded apostrophes");
    sheet = match[1]!.replaceAll("''", "'");
    address = match[2];
  } else {
    const split = value.indexOf('!');
    if (split >= 0) {
      sheet = value.slice(0, split);
      address = value.slice(split + 1);
    } else if (value.includes(':') || CELL.test(value) || value.includes('$')) {
      address = value;
    } else {
      sheet = value;
    }
    if (sheet?.includes("'")) invalid('range-invalid', "Quote worksheet names containing apostrophes, e.g. 'O''Brien'!A1");
  }
  if (sheet !== undefined) {
    if (/[\[\]:*?\/\\]/u.test(sheet)) invalid('sheet-invalid', 'Use a worksheet name from this workbook and an optional !A1 reference');
    normalizeSelection('xlsx', { sheet });
  }
  if (address === undefined) return { sheet };
  const axis = parseArea(address);
  return axis ? { sheet, axis } : { sheet, range: closedRange(address, maxCells).address };
}

export function parseReferences(input: string | string[], caps: Pick<AdapterCaps, 'maxWorkbookSheets' | 'maxRangeCells'>): WorksheetReference[] {
  const values = Array.isArray(input) ? input : [input];
  const unique = new Map<string, WorksheetReference>();
  const sheets = new Set<string>();
  let fixedCells = 0;
  for (const raw of values) {
    const ref = parseReference(raw, caps.maxRangeCells);
    const key = formatReference(ref);
    if (unique.has(key)) continue;
    if (ref.sheet) {
      sheets.add(ref.sheet);
      if (sheets.size > caps.maxWorkbookSheets) invalid('range-invalid', 'Too many worksheets (maximum ' + caps.maxWorkbookSheets + ')');
      if (ref.range) fixedCells += closedRange(ref.range, caps.maxRangeCells).cells;
      checkAreaBudget(fixedCells, caps.maxRangeCells);
    }
    unique.set(key, ref);
  }
  if (!unique.size) invalid('range-invalid', 'range must include at least one worksheet or area');
  return [...unique.values()];
}

export function checkAreaBudget(cells: number, maximum: number) {
  if (cells > maximum) invalid('range-too-large',
    'The selected areas together exceed the ' + maximum + '-cell budget. Choose fewer or smaller areas.');
}

export function fixedSelection(ref: WorksheetReference): Selection | undefined {
  return ref.sheet && !ref.axis ? { sheet: ref.sheet, ...(ref.range && { range: ref.range }) } : undefined;
}
