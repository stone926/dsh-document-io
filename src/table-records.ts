import { annotationPieces } from './resource-projection-utils.js';
import { DocumentError } from './errors.js';
import { CONTINUATION_PREFIX } from './inline-markup.js';
import { inlineFlow } from './office/inline-flow.js';
import { quoteCell, tableCellRecord } from './cell-records.js';
import { mergeSweep } from './merge-sweep.js';
import { markdownTableRow, markdownTableSeparator } from './table-semantics.js';
import type { Rectangle, TableHeaderScope, TablePictureFact, TableReadingAtom, TableReadingLine } from './grid-types.js';

export interface TableRecordCell {
  row: number;
  col: number;
  text: string;
  headerScope?: TableHeaderScope;
  verbatim?: boolean;
  pipeText?: string;
  atomic?: TableReadingAtom[];
}
interface TableRecordOptions {
  preamble?: readonly string[];
  rows: number; columns: number; cells: ReadonlyMap<string, TableRecordCell>;
  merges: readonly Rectangle[]; forceRecords: boolean; maxLineChars: number; maxCellCharacters: number;
  maxMergeChecks: number; maxViewBytes: number; cellPath?: (row: number, column: number) => string;
}

const unicodeControls = /[\u0000-\u0009\u000b\u000c\u000e-\u001f\u007f-\u009f\u061c\u200e\u200f\u2028-\u202e\u2066-\u2069\uFEFF\uFFF9-\uFFFB\uD800-\uDFFF\u{E0000}-\u{E007F}]/gu;

export function tableVisibleText(text: string) {
  return text.replace(/\r\n?/g, '\n').replace(unicodeControls, value =>
    value.split('').map(unit => `\\u${unit.charCodeAt(0).toString(16).padStart(4, '0')}`).join(''));
}

export function pipeReadingCell(text: string, verbatim = false) {
  return tableVisibleText(text).replace(/(\\*)(\||<br>)/g, (whole, slashes, separator) =>
    verbatim && (separator === '<br>' || slashes.length % 2) ? whole
      : `${'\\'.repeat(slashes.length * 2 + 1)}${separator}`).replace(/\n/g, '<br>');
}

const coordinate = (row: number, col: number) => `r${row}c${col}`;

function addPictures(facts: TablePictureFact[], atoms?: readonly TableReadingAtom[], kept = Infinity) {
  for (const atom of atoms ?? []) {
    for (const occurrence of atom.pictures ?? []) facts.push({ occurrence, inline: atom.end <= kept });
  }
}

// For narrow windows a clipped record can spend its entire width on
// the full-value address. In that case keep one coordinate, then flow
// the value across physical lines. Do not turn an explicit smaller
// preview limit into an unbounded request for full data.
export function narrowCell(ref: string, value: string, width: number, maxCell: number, path: string) {
  if (maxCell < width || width >= ref.length + path.length + 32
    || ref.length + 1 + quoteCell(value).length <= width) return;
  const label = '[cell ' + ref.replace(/\[th(?::([a-z]+))?\]$/u, (_, scope) => ' th' + (scope ? ' ' + scope : '')) + '] ';
  if (label.length > width) return;
  const lines: string[] = [];
  for (const part of tableVisibleText(value).split('\n')) {
    const prefix = lines.length ? CONTINUATION_PREFIX : label;
    for (const line of inlineFlow(part, width, prefix)) lines.push(line);
  }
  return lines.length ? lines : undefined;
}

export function wrappedCells(attribution: readonly TableReadingLine[]) {
  const ranges: [number, number][] = [];
  for (const { line, cellEnd } of attribution) if (cellEnd && cellEnd > line) ranges.push([line, cellEnd]);
  return ranges.length ? { wrappedCells: ranges } : {};
}

// Short single-column data (stacks, register contents) needs the position
// of each empty slot. Ordinary prose and multi-line cells keep row breaks.
export function columnSlots(rows: number, cells: ReadonlyMap<string, TableRecordCell>, width: number, maxBytes: number) {
  if (rows < 3 || rows > 10 || cells.size !== rows) return;
  const parts: string[] = [];
  let empty = 0, blanks = 0, calls = 0;
  const flush = (end: number) => {
    if (!empty) return;
    parts.push('r' + empty + (end === empty ? '' : '–r' + end) + ' empty');
    empty = 0;
  };
  for (let row = 1; row <= rows; row++) {
    const cell = cells.get(row + ':1');
    if (!cell || cell.headerScope || cell.atomic?.length) return;
    const { text } = cell;
    if (!text) { empty ||= row; blanks++; continue; }
    if (text.length > 24 || /[\s\[\]`<>$"\\]/u.test(text) || tableVisibleText(text) !== text) return;
    const call = /^[\p{L}_][\p{L}\p{N}_]*\([\p{L}\p{N}_,.…+−-]*\)$/u.test(text);
    if (call) calls++;
    flush(row - 1);
    parts.push('r' + row + ' ' + (call ? text : quoteCell(text)));
  }
  if (!blanks && calls !== rows) return;
  flush(rows);
  const text = parts.join(' · ');
  if (text.length > Math.min(width, 180) || Buffer.byteLength(text) + 1 > maxBytes) return;
  const attribution: TableReadingLine[] = [{ line: 1, row: 1, lastRow: rows, columns: [1] }];
  return { lines: [text], format: 'text' as const, cuts: 0, attribution };
}

export function renderTableRecords(options: TableRecordOptions) {
  const { rows, columns, cells, merges, maxLineChars, maxViewBytes } = options;
  const maxCell = Math.min(options.maxCellCharacters, maxLineChars > 64 ? maxLineChars - 64 : maxLineChars);
  const lines: string[] = [], attribution: TableReadingLine[] = [];
  let bytes = 0, cuts = 0;
  const append = (line: string, row: number, sourceColumns: number[], pictures: TablePictureFact[] = []) => {
    bytes += Buffer.byteLength(line) + 1;
    if (line.length > maxLineChars || bytes > maxViewBytes) {
      throw new DocumentError('DOCUMENT_TOO_LARGE', 'Table reading exceeds its line or view budget.',
        { stage: 'project-grid', reason: 'grid-budget-exceeded' });
    }
    lines.push(line);
    attribution.push({ line: lines.length, row, columns: sourceColumns, ...(pictures.length ? { pictures } : {}) });
  };
  for (const text of options.preamble ?? []) {
    const line = tableVisibleText(text);
    for (const part of annotationPieces(line, maxLineChars)) append(part, 0, []);
  }
  const prefix = lines.length, prefixBytes = bytes;
  const simple = !merges.length && !options.forceRecords;
  const recordCell = (ref: string, row: number, col: number, cell?: TableRecordCell) => {
    const scope = cell?.headerScope;
    const label = scope ? `${ref}[th${scope === 'auto' ? '' : ':' + scope}]` : ref;
    const path = options.cellPath?.(row, col) ?? 'meta/ir.json';
    const limit = Math.min(maxLineChars, Math.max(maxCell, label.length + path.length + 24));
    const value = cell?.text ?? '';
    const flow = narrowCell(label, value, maxLineChars, options.maxCellCharacters, path);
    if (flow) return { text: flow[0]!, flow, cut: false, omitted: 0 };
    return { ...tableCellRecord(label, value, limit, path, cell?.atomic), flow: undefined };
  };
  if (simple && columns >= 2) {
    const separator = columns * 6 + 1 <= maxLineChars ? markdownTableSeparator(columns) : '';
    let fits = !!separator;
    for (let row = 1; fits && row <= rows; row++) {
      const values: string[] = [], sourceColumns: number[] = [];
      const pictures: TablePictureFact[] = [];
      for (let col = 1; col <= columns; col++) {
        const cell = cells.get(`${row}:${col}`);
        if (cell) sourceColumns.push(col);
        const value = cell?.pipeText ?? pipeReadingCell(cell?.text ?? '', cell?.verbatim);
        if (value.length > maxCell) { fits = false; break; }
        values.push(value);
        addPictures(pictures, cell?.atomic);
      }
      if (!fits) break;
      const line = markdownTableRow(values);
      if (line.length > maxLineChars) { fits = false; break; }
      append(line, row, sourceColumns, pictures);
      if (row === 1) append(separator, 0, []);
    }
    if (fits) return { lines, attribution, format: 'pipe' as const, cuts };
    lines.length = prefix;
    attribution.length = prefix;
    bytes = prefixBytes;
  }
  if (simple && columns === 1) {
    for (let row = 1; row <= rows; row++) {
      const cell = cells.get(`${row}:1`);
      const raw = cell?.text ?? '', value = tableVisibleText(raw);
      const fragments = value.split('\n');
      if (value.length <= options.maxCellCharacters && fragments.every(line => line.length <= maxLineChars)) {
        const atoms = cell?.atomic ?? [];
        const rawFragments = atoms.length ? raw.split(/(\r\n?|\n)/u) : [];
        let offset = 0, lastAtom = 0;
        for (const [index, line] of fragments.entries()) {
          const pictures: TablePictureFact[] = [];
          if (lastAtom < atoms.length) {
            const end = offset + rawFragments[index * 2]!.length;
            const firstAtom = lastAtom;
            while (lastAtom < atoms.length && atoms[lastAtom]!.start < end) lastAtom++;
            addPictures(pictures, atoms.slice(firstAtom, lastAtom));
            offset = end + (rawFragments[index * 2 + 1]?.length ?? 0);
          }
          append(line, row, cell ? [1] : [], pictures);
        }
      } else {
        const token = recordCell(coordinate(row, 1), row, 1, cell);
        const pictures: TablePictureFact[] = [];
        addPictures(pictures, cell?.atomic, raw.length - token.omitted);
        cuts += Number(token.cut);
        const start = attribution.length;
        for (const [i, part] of (token.flow ?? [token.text]).entries()) append(part, row, [1], i ? [] : pictures);
        if (token.flow) attribution[start]!.cellEnd = lines.length;
      }
    }
    return { lines, attribution, format: 'text' as const, cuts };
  }
  const sweep = mergeSweep(merges, options.maxMergeChecks);
  const anchors = new Map(merges.map(merge => [`${merge.firstRow}:${merge.firstCol}`, merge]));
  for (let row = 1; row <= rows; row++) {
    sweep.advance(row);
    const before = lines.length;
    let line = '', lineColumns: number[] = [];
    let pictures: TablePictureFact[] = [];
    let firstEmpty: number | undefined;
    for (let col = 1; col <= columns; col++) {
      const key = `${row}:${col}`;
      const anchor = anchors.get(key);
      if (!anchor && sweep.covers(col)) continue;
      const first = coordinate(row, col);
      const ref = anchor ? `${first}:${coordinate(anchor.lastRow, anchor.lastCol)}` : first;
      const cell = cells.get(key);
      if (!anchor && !cell?.text && !cell?.headerScope) {
        firstEmpty ??= col;
        if (cell) lineColumns.push(col);
        continue;
      }
      const token = recordCell(ref, row, col, cell);
      cuts += Number(token.cut);
      if (line && (token.flow || line.length + 1 + token.text.length > maxLineChars)) {
        append(line, row, lineColumns, pictures);
        line = '';
        lineColumns = [];
        pictures = [];
      }
      if (token.flow) {
        addPictures(pictures, cell?.atomic);
        const start = attribution.length;
        for (const [i, part] of token.flow.entries()) append(part, row, i ? [col] : [...lineColumns, col], i ? [] : pictures);
        attribution[start]!.cellEnd = lines.length;
        firstEmpty = undefined;
        pictures = [];
        lineColumns = [];
        continue;
      }
      line += line ? ` ${token.text}` : token.text;
      lineColumns.push(col);
      addPictures(pictures, cell?.atomic, (cell?.text.length ?? 0) - token.omitted);
    }
    if (!line && before === lines.length && firstEmpty !== undefined) line = recordCell(coordinate(row, firstEmpty), row, firstEmpty).text;
    if (line) append(line, row, lineColumns, pictures);
  }
  return { lines, attribution, format: 'records' as const, cuts };
}
