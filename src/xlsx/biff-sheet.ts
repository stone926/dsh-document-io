import { columnName, parseAddress, parseRange, worksheetMergeLayout } from '../grid.js';
import type { Rectangle, Selection, WorksheetIR } from '../grid-types.js';
import { corruptLegacy } from '../office/legacy-office-errors.js';
import type { BinarySheet, BinaryWorkbook } from './biff-workbook.js';
import { binaryHyperlink } from '../office/binary-hyperlink.js';
import { conditionalRule, conditionalScope, validation } from './biff-annotations.js';
import { type BinaryCell, type SharedRange, materializeBinaryCell, readCellValue } from './biff-cells.js';
import { BiffDrawings } from './biff-drawings.js';
import { biffRectangle, continued, requireBytes } from './biff-records.js';
import { biffString, continuedString } from './biff-strings.js';
import { savedCellReader } from './xlsx-cell.js';
import { contains, includePoint, intersects, rangeName, sweep } from './xlsx-sheet.js';

const types = new Set([6, 0x201, 0x203, 0x204, 0x205, 0x27e, 0xbd, 0xbe, 0xd6, 0xfd]);
const address = (row: number, col: number) => columnName(col) + row;
interface Merged { area: Rectangle; record: { range: string; anchor: string; anchorOutsideSelection: boolean } }

export function readBiffSheet(book: BinaryWorkbook, sheet: BinarySheet, selection: Selection,
  measure?: (area: Rectangle) => void, cellsOnly = false): Partial<WorksheetIR> {
  const { reader, budget, formula } = book;
  const selected = selection.range && parseRange(selection.range);
  const relevant = (area: Rectangle) => !selected || intersects(selected, area);
  const hidden = new Set<number>(), hiddenColumns: { first: number; last: number }[] = [];
  let defaultRowsHidden = false, filters = 0, filtered = false;
  const links: { area: Rectangle; record: NonNullable<ReturnType<typeof binaryHyperlink>> }[] = [];
  const dataValidations = [], conditionalFormattings = [];
  let active: ReturnType<typeof conditionalScope> | undefined, priority = 0;
  const columns = new Uint8Array(257);
  const cells: BinaryCell[] = [], merged: Merged[] = [], groups = new Map<string, SharedRange>();
  let pending: BinaryCell | undefined, content: Rectangle | undefined, stored: Rectangle | undefined;
  const drawings = new BiffDrawings(budget, book.figures[sheet.order - 1]!, selected || undefined);
  const iter = reader.records(sheet.offset, sheet.end, measure || cellsOnly ? undefined : child => drawings.chartRecord(child));
  let item = iter.next();
  while (!item.done) {
    const record = item.value, { data, type } = record;
    if (types.has(type)) {
      requireBytes(data, 6);
      const row = data.readUInt16LE(0) + 1, first = data.readUInt16LE(2) + 1;
      const stride = type === 0xbd ? 6 : type === 0xbe ? 2 : 0;
      const last = stride ? data.readUInt16LE(data.length - 2) + 1 : first;
      if (last > 256 || first > last || stride && data.length !== 6 + (last - first + 1) * stride) {
        corruptLegacy('Invalid BIFF cell coordinates or packed cell length.');
      }
      budget.add('storedCells', last - first + 1);
      const blank = type === 0xbe || type === 0x201;
      pending = undefined;
      if (measure) {
        if (!blank) measure({ firstRow: row, lastRow: row, firstCol: first, lastCol: last });
      } else if (!selected || row >= selected.firstRow && row <= selected.lastRow) {
        for (let col = first; col <= last; col++) {
          if (selected && !contains(selected, row, col)) continue;
          budget.add('selectedCells');
          stored = includePoint(stored, row, col);
          if (!blank) content = includePoint(content, row, col);
          const value = readCellValue(book, record, 4 + (col - first) * stride);
          const entry: BinaryCell = { record, row, col, address: address(row, col), value };
          if (type === 6) {
            const length = data.readUInt16LE(20);
            requireBytes(data, 22 + length);
            entry.tokens = data.subarray(22, 22 + length);
            if (!value.cache) pending = entry;
          }
          cells.push(entry);
        }
      }
    } else if (type === 0x207 && pending) {
      const { chunks, next } = continued(record, iter);
      if (formula.version === 0x600) pending.value.raw = continuedString(chunks, budget);
      else {
        requireBytes(data, 2);
        pending.value.raw = biffString(data, 2, data.readUInt16LE(0), formula.version, formula.codepage);
      }
      pending.value.cache = true;
      pending = undefined;
      item = next;
      continue;
    } else if (!cellsOnly && type === 0x1c) {
      if (formula.version === 0x600) drawings.note(data, measure);
      else drawings.legacyNote(data, formula.codepage, measure);
    } else if (!measure && !cellsOnly && (type === 0xec || type === 0x1b6)) {
      const { chunks, next } = continued(record, iter);
      if (type === 0xec) drawings.drawing(chunks);
      else drawings.text(data, chunks.slice(1));
      item = next;
      continue;
    } else if (type === 0xe5) {
      requireBytes(data, 2);
      const count = data.readUInt16LE(0);
      requireBytes(data, 2 + count * 8);
      budget.add('objects', count);
      for (let i = 0; i < count; i++) {
        const area = biffRectangle(data, 2 + i * 8);
        if (measure) { measure(area); continue; }
        if (!relevant(area)) continue;
        const { firstRow, firstCol } = area;
        const anchor = address(firstRow, firstCol);
        merged.push({ area, record: { anchor, range: rangeName(area),
          anchorOutsideSelection: !!selected && !contains(selected, firstRow, firstCol) } });
        const clipped = selected ? { firstRow: Math.max(firstRow, selected.firstRow), firstCol: Math.max(firstCol, selected.firstCol),
          lastRow: Math.min(area.lastRow, selected.lastRow), lastCol: Math.min(area.lastCol, selected.lastCol) } : area;
        content = includePoint(content, clipped.firstRow, clipped.firstCol);
        if (worksheetMergeLayout(clipped)) content = includePoint(content, clipped.lastRow, clipped.lastCol);
      }
    } else if (!measure) {
      if (type === 0x208) {
        requireBytes(data, 14);
        if (data.readUInt16LE(12) & 0x20) hidden.add(data.readUInt16LE(0) + 1);
      } else if (type === 0x7d) {
        requireBytes(data, 10);
        const first = data.readUInt16LE(0) + 1, last = Math.min(256, data.readUInt16LE(2) + 1);
        if (first <= last && (data.readUInt16LE(8) & 1)) {
          hiddenColumns.push({ first, last });
          columns.fill(1, first, last + 1);
        }
      } else if (type === 0x225 && data.length >= 2) defaultRowsHidden = !!(data.readUInt16LE(0) & 2);
      else if (type === 0x4bc || type === 0x221) {
        const area = biffRectangle(data, 0, true);
        if (relevant(area)) {
          const start = type === 0x4bc ? 10 : 14;
          requireBytes(data, start);
          const length = data.readUInt16LE(start - 2);
          requireBytes(data, start + length);
          const key = area.firstRow + ':' + area.firstCol;
          if (groups.has(key)) corruptLegacy('Ambiguous shared BIFF formula anchor.');
          groups.set(key, { area, kind: type === 0x4bc ? 'shared' : 'array',
            tokens: data.subarray(start, start + length), offset: record.offset });
        }
      } else if (type === 0x9d || type === 0x9e) {
        if (type === 0x9d && data.length >= 2) filters = data.readUInt16LE(0);
        filtered ||= type === 0x9e;
      } else if (type === 0x5d && !cellsOnly) drawings.object(data);
      else if (type === 0x1b8) {
        const area = biffRectangle(data, 0);
        if (relevant(area)) {
          const record = binaryHyperlink(data.subarray(24));
          if (record) links.push({ area, record });
        }
      } else if (type === 0x1b0) {
        active = conditionalScope(data);
        if (active.areas.some(relevant)) conditionalFormattings.push(active.entry);
        else active = undefined;
      } else if (type === 0x1b1) {
        priority++;
        if (active && active.remaining-- > 0) active.entry.rules.push(conditionalRule(data, active.areas[0]!, formula, priority));
      } else if (type === 0x1be) {
        const { rule, areas } = validation(data, formula);
        if (areas.some(relevant)) dataValidations.push(rule);
      }
    }
    item = iter.next();
  }
  if (measure) return {};
  const { objects, comments } = drawings.finish(sheet.name, sheet.offset, filters, book.pictures, book.charts);
  for (const key of comments.keys()) {
    const { row, col } = parseAddress(key);
    content = includePoint(content, row, col);
  }
  const decode = savedCellReader(book.strings, book.formats, book.dateSystem, sheet.name, 'source-file', book.fontNames, book.fills);
  const mergeAt = sweep(merged.slice(), 'Merge'), linkAt = sweep(links.slice(), 'Hyperlink');
  cells.sort((a, b) => a.row - b.row || a.col - b.col);
  let trimmed = 0, lastAddress: string | undefined;
  const values = [];
  for (const entry of cells) {
    if (!selected && (!content || entry.row > content.lastRow || entry.col > content.lastCol)) { trimmed++; continue; }
    if (lastAddress === entry.address) corruptLegacy('Duplicate BIFF cell coordinate.');
    lastAddress = entry.address;
    const cell = materializeBinaryCell(entry, book, decode, groups, hidden.has(entry.row));
    cell.hiddenColumn = columns[entry.col] === 1;
    const notes = comments.get(entry.address);
    if (notes) {
      cell.comments = notes;
      comments.delete(entry.address);
    }
    const merge = mergeAt(entry.row, entry.col), link = linkAt(entry.row, entry.col);
    if (link) cell.hyperlink = link;
    if (merge) {
      cell.mergeAnchor = merge.anchor;
      if (cell.address !== merge.anchor && (cell.kind === 'formula' || cell.value !== undefined && cell.value !== '')) {
        cell.mergeWarning = 'Stored follower content retained; not an independent logical merged value';
      }
    }
    budget.addCellJson(Buffer.byteLength(JSON.stringify(cell)));
    values.push(cell);
  }
  if (comments.size) {
    for (const [key, notes] of comments) {
      budget.add('selectedCells');
      const { row, col } = parseAddress(key);
      const cell = { sheet: sheet.name, address: key, kind: 'missing', hiddenRow: hidden.has(row),
        hiddenColumn: columns[col] === 1, comments: notes };
      budget.addCellJson(Buffer.byteLength(JSON.stringify(cell)));
      values.push(cell);
    }
    const addresses = new Map(values.map(v => [v.address, parseAddress(v.address)]));
    values.sort((a, b) => {
      const x = addresses.get(a.address)!, y = addresses.get(b.address)!;
      return x.row - y.row || x.col - y.col;
    });
  }
  return { cells: values, merges: merged.map(item => item.record), hiddenRows: [...hidden], hiddenColumns, objects,
    ...(defaultRowsHidden && { defaultRowsHidden }),
    ...(filters && { autoFilter: { range: book.filters.get(sheet.order) ?? null, savedCriteriaPresent: filtered, applied: 'not-reexecuted' } }),
    ...(links.length && { hyperlinks: links.map(({ area, record }) => ({ range: rangeName(area), ...record })) }),
    ...(conditionalFormattings.length && { conditionalFormattings }),
    ...(dataValidations.length && { dataValidations }),
    selectedRange: selection.range, contentRange: content && rangeName(content),
    coverage: 'stored-cell-records', ...(trimmed && stored && { trimmedStyleOnlyBlankCells: trimmed, storedRange: rangeName(stored) }),
    formulaRanges: Array.from(groups.values(), ({ area, kind, offset }) => ({ type: kind, offset,
      anchor: address(area.firstRow, area.firstCol), range: rangeName(area) })) };
}
