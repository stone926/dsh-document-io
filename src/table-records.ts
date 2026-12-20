import { annotationPieces } from './resource-projection-utils.js';
import { DocumentError } from './errors.js';
import { tableCellRecord } from './cell-records.js';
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
    return tableCellRecord(label, cell?.text ?? '', limit, path, cell?.atomic);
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
        append(token.text, row, [1], pictures);
      }
    }
    return { lines, attribution, format: 'text' as const, cuts };
  }
  const sweep = mergeSweep(merges, options.maxMergeChecks);
  const anchors = new Map(merges.map(merge => [`${merge.firstRow}:${merge.firstCol}`, merge]));
  for (let row = 1; row <= rows; row++) {
    sweep.advance(row);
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
      if (line && line.length + 1 + token.text.length > maxLineChars) {
        append(line, row, lineColumns, pictures);
        line = '';
        lineColumns = [];
        pictures = [];
      }
      line += line ? ` ${token.text}` : token.text;
      lineColumns.push(col);
      addPictures(pictures, cell?.atomic, (cell?.text.length ?? 0) - token.omitted);
    }
    if (!line && firstEmpty !== undefined) line = recordCell(coordinate(row, firstEmpty), row, firstEmpty).text;
    if (line) append(line, row, lineColumns, pictures);
  }
  return { lines, attribution, format: 'records' as const, cuts };
}
