import type { Rectangle, WorksheetConditionalFormatting, WorksheetDataValidation } from '../grid-types.js';
import { corruptLegacy } from '../office/legacy-office-errors.js';
import { biffFormula, type FormulaContext } from './biff-formula.js';
import { biffRectangle, requireBytes } from './biff-records.js';
import { biffString } from './biff-strings.js';
import { rangeName } from './xlsx-sheet.js';

const operators = ['between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual'];
const validations = ['none', 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom'];

function ranges(data: Buffer, start: number) {
  requireBytes(data, start + 2);
  const count = data.readUInt16LE(start);
  requireBytes(data, start + 2 + count * 8);
  if (!count) corruptLegacy('Missing BIFF target range.');
  return Array.from({ length: count }, (_, i) => biffRectangle(data, start + 2 + i * 8));
}

export function conditionalScope(data: Buffer) {
  const areas = ranges(data, 12);
  const entry: WorksheetConditionalFormatting = { sqref: areas.map(rangeName).join(' '), rules: [] };
  return { areas, entry, remaining: data.readUInt16LE(0) };
}

export function conditionalRule(data: Buffer, first: Rectangle, context: FormulaContext, priority: number) {
  requireBytes(data, 6);
  const len1 = data.readUInt16LE(2), len2 = data.readUInt16LE(4);
  const offset = data.length - len1 - len2;
  if (offset < 6) corruptLegacy('Invalid BIFF conditional format formula lengths.');
  const formulas = [data.subarray(offset, offset + len1), data.subarray(offset + len1)].flatMap(tokens =>
    tokens.length ? [biffFormula(tokens, context, first.firstRow, first.firstCol) ?? '[unresolved expression]'] : []);
  return { type: data[0] === 1 ? 'cellIs' : data[0] === 2 ? 'expression' : 'unknown',
    ...(data[0] === 1 && { operator: operators[data[1]! - 1] }), priority, formulas };
}

export function validation(data: Buffer, context: FormulaContext): { rule: WorksheetDataValidation; areas: Rectangle[] } {
  requireBytes(data, 4);
  const flags = data.readUInt32LE(0), code = flags & 15;
  let pos = 4;
  const read = () => {
    requireBytes(data, pos + 3);
    const length = data.readUInt16LE(pos), start = pos + 2;
    const value = biffString(data, start, length, context.version);
    pos += 3 + length * (1 + data[start]!);
    return value && value !== '\0' ? value : undefined;
  };
  const promptTitle = read(), errorTitle = read(), prompt = read(), error = read();
  const tokens = () => {
    requireBytes(data, pos + 4);
    const from = pos + 4;
    pos = from + data.readUInt16LE(pos);
    requireBytes(data, pos);
    return data.subarray(from, pos);
  };
  const a = tokens(), b = tokens(), areas = ranges(data, pos);
  const formula = (bytes: Buffer) => bytes.length
    ? biffFormula(bytes, context, areas[0]!.firstRow, areas[0]!.firstCol) : undefined;
  const one = formula(a), two = formula(b);
  return { areas, rule: { sqref: areas.map(rangeName).join(' '), type: validations[code] ?? 'unknown',
    ...(![0, 3, 7].includes(code) && { operator: operators[(flags >>> 20) & 15] }),
    allowBlank: !!(flags & 0x100), promptTitle, errorTitle, prompt, error,
    formula1: code === 3 && (flags & 0x80) ? one?.replaceAll('\0', ',') : one, formula2: two } };
}

// MS-OSHARED Hyperlink Object. Read only in-record strings and URL
// monikers. No resolution of external files, COM components or URLs.
export function hyperlink(data: Buffer) {
  if (data.length < 32 || data.readUInt32LE(24) !== 2) return;
  const flags = data.readUInt32LE(28);
  let offset = 32;
  const string = (byteLength = false) => {
    if (offset + 4 > data.length) return;
    const size = data.readUInt32LE(offset) * (byteLength ? 1 : 2);
    offset += 4;
    if (size % 2 || offset + size > data.length) return;
    const text = data.toString('utf16le', offset, offset + size).split('\0')[0];
    offset += size;
    return text;
  };
  const display = flags & 0x10 ? string() : undefined;
  if (flags & 0x80 && string() === undefined) return;
  let target: string | undefined;
  if (flags & 1) {
    if (flags & 0x100) target = string();
    else {
      const clsid = data.toString('hex', offset, offset + 16);
      offset += 16;
      if (clsid === 'e0c9ea79f9bace118c8200aa004ba90b') target = string(true);
      else if (clsid === '0303000000000000c000000000000046') {
        if (offset + 6 > data.length) return;
        const parents = data.readUInt16LE(offset), length = data.readUInt32LE(offset + 2);
        offset += 6;
        if (parents > 256 || !length || offset + length + 28 > data.length) return;
        const path = data.subarray(offset, offset + length - 1);
        offset += length + 24;
        const size = data.readUInt32LE(offset);
        offset += 4;
        if (size) {
          if (size < 6 || size % 2 || offset + size > data.length || data.readUInt32LE(offset) !== size - 6) return;
          target = data.toString('utf16le', offset + 6, offset + size).replace(/\0$/u, '');
          offset += size;
        } else if (path.every(byte => byte < 128)) target = path.toString('ascii');
        if (target) target = '..\\'.repeat(parents) + target;
      } else return;
    }
  }
  const location = flags & 8 ? string() : undefined;
  if (target || location) return { target, location, display, external: Boolean(target) };
}

// A simple button-style dropdown paired with a sheet AutoFilter is a
// filter control. A list box, picture or other drawing retains its identity.
export function filterButton(data: Buffer): boolean {
  if (data.length < 22 || data.readUInt16LE(0) !== 0x15 || data.readUInt16LE(4) !== 0x14) return false;
  for (let n = 22; n + 4 <= data.length;) {
    const ft = data.readUInt16LE(n), length = data.readUInt16LE(n + 2);
    if (ft === 0x13 && n + 16 <= data.length && data.readUInt16LE(n + 4) === 0) {
      return (data[n + 14]! & 3) === 2;
    }
    n += 4 + length;
  }
  return false;
}
