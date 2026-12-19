import { corruptLegacy } from '../office/legacy-office-errors.js';
import type { Rectangle } from '../grid-types.js';
import type { BinaryWorkbook } from './biff-workbook.js';
import { biffError, biffFormula } from './biff-formula.js';
import { biffString } from './biff-strings.js';
import { type BiffRecord, requireBytes } from './biff-records.js';
import type { savedCellReader } from './xlsx-cell.js';
import { contains, rangeName } from './xlsx-sheet.js';

type Value = Parameters<ReturnType<typeof savedCellReader>>[2];
export interface BinaryCell {
  row: number;
  col: number;
  address: string;
  record: BiffRecord;
  value: Value;
  tokens?: Buffer;
}
export interface SharedRange {
  area: Rectangle;
  kind: 'shared' | 'array';
  tokens: Buffer;
  offset: number;
}

export function numberText(value: number) {
  if (!Number.isFinite(value)) corruptLegacy('Invalid numeric BIFF value.');
  return value.toString();
}

export function rkValue(n: number) {
  let value: number;
  if (n & 2) value = n >> 2;
  else {
    const ieee = Buffer.alloc(8);
    ieee.writeInt32LE(n & ~3, 4);
    value = ieee.readDoubleLE();
  }
  return numberText(n & 1 ? value / 100 : value);
}

function boolError(error: boolean, byte: number) {
  if (!error && byte <= 1) return { type: 'b', raw: String(byte) };
  const code = error && biffError(byte);
  if (!code) corruptLegacy('Invalid BIFF Boolean or error code.');
  return { type: 'e', raw: code };
}

function result(data: Buffer): Partial<Value> {
  if (data.readUInt16LE(12) !== 0xffff) return { raw: numberText(data.readDoubleLE(6)), encoding: 'ieee754' };
  switch (data[6]) {
    case 0: return { type: 'str', cache: false }; // the String record follows
    case 1: case 2: return boolError(data[6] === 2, data[8]!);
    case 3: return { type: 'str' };
    default: return corruptLegacy('Invalid BIFF formula result tag.');
  }
}

export function readCellValue(book: BinaryWorkbook, record: BiffRecord, start: number): Value {
  const { type, data } = record;
  const style = data.readUInt16LE(start), body = start + 2;
  const value: Value = { type: 'n', style, cache: true };
  switch (type) {
    case 0xbe: case 0x201: return value;
    case 0xbd: case 0x27e:
      requireBytes(data, body + 4);
      return { ...value, raw: rkValue(data.readInt32LE(body)), encoding: 'rk' };
    case 0x203:
      requireBytes(data, body + 8);
      return { ...value, raw: numberText(data.readDoubleLE(body)), encoding: 'ieee754' };
    case 0x205:
      requireBytes(data, body + 2);
      if (data[body + 1]! > 1) corruptLegacy('Invalid BIFF Boolean/error tag.');
      return { ...value, ...boolError(data[body + 1] === 1, data[body]!) };
    case 0xfd:
      requireBytes(data, body + 4);
      return { ...value, type: 's', raw: String(data.readUInt32LE(body)) };
    case 0x204: case 0xd6: {
      requireBytes(data, body + 2);
      const text = biffString(data, body + 2, data.readUInt16LE(body), book.formula.version, book.formula.codepage);
      return { ...value, type: 'inlineStr', raw: text };
    }
    case 6:
      requireBytes(data, 22);
      return { ...value, ...result(data), formula: { attributes: {} } };
    default: return corruptLegacy('Invalid BIFF cell type.');
  }
}

export function materializeBinaryCell(entry: BinaryCell, book: BinaryWorkbook,
  decode: ReturnType<typeof savedCellReader>, groups: ReadonlyMap<string, SharedRange>, hidden: boolean) {
  const { row, col, address, record, value, tokens } = entry;
  let group: SharedRange | undefined;
  if (value.formula && tokens) {
    let expression: string | undefined;
    if (tokens[0] === 1 && tokens.length === 5) {
      const anchor = tokens.readUInt16LE(1) + 1 + ':' + (tokens.readUInt16LE(3) + 1);
      const match = groups.get(anchor);
      if (match && contains(match.area, row, col)) {
        group = match;
        const { firstRow, firstCol } = group.area;
        value.formula.attributes = { t: group.kind, ref: rangeName(group.area) };
        expression = group.kind === 'shared' ? biffFormula(group.tokens, book.formula, row, col)
          : biffFormula(group.tokens, book.formula, firstRow, firstCol);
      }
    } else expression = biffFormula(tokens, book.formula, row, col);
    if (expression) {
      book.budget.add('expandedFormulaBytes', Buffer.byteLength(expression));
      value.formula.text = expression;
    }
  }
  const cell = decode(address, hidden, value);
  cell.binary = { stream: book.stream, offset: record.offset, type: record.type, xf: value.style };
  if (tokens) {
    if (group) {
      cell.formulaRange = rangeName(group.area);
      cell.formulaAnchor = cell.formulaRange.split(':')[0];
      cell.formulaCoverage = group.kind === 'shared' ? 'shared-expanded' : 'array-expression';
    }
    if (!cell.formula) {
      cell.formulaCoverage = 'BIFF expression unresolved';
      cell.binary.formulaTokens = (group?.tokens ?? tokens).toString('hex');
    }
  }
  return cell;
}
