import { columnName } from '../grid.js';
import { biffFunction } from './biff-functions.js';
import { biffString } from './biff-strings.js';

const errors = new Map([[0, '#NULL!'], [7, '#DIV/0!'], [15, '#VALUE!'], [23, '#REF!'],
  [29, '#NAME?'], [36, '#NUM!'], [42, '#N/A'], [43, '#GETTING_DATA']]);
export function biffError(code: number) { return errors.get(code); }

export interface FormulaContext {
  version: number;
  codepage?: number;
  externalSheets: (string | undefined)[];
  names: (string | undefined)[];
}

interface Expression { text: string; precedence: number }
const operators = [
  ['+', 3], ['-', 3], ['*', 4], ['/', 4], ['^', 5], ['&', 2],
  ['<', 1], ['<=', 1], ['=', 1], ['>=', 1], ['>', 1], ['<>', 1],
  [' ', 9], [',', 8], [':', 10],
] as const;

function wrap(expr: Expression, precedence: number, right = false) {
  return expr.precedence < precedence || right && expr.precedence === precedence ? '(' + expr.text + ')' : expr.text;
}

// Parse the stored reverse-Polish expression. No evaluation, macro expansion
// or external lookups. A failed token leaves the entire expression unresolved.
export function biffFormula(data: Buffer, context: FormulaContext, row: number, column: number): string | undefined {
  let pos = 0, work = 0;
  const modern = context.version === 0x600;
  const take = (n: number) => {
    if (pos + n > data.length) throw new RangeError();
    pos += n;
    return pos - n;
  };
  const byte = () => data[take(1)]!, word = () => data.readUInt16LE(take(2));
  const stack: Expression[] = [];
  const push = (text: string, precedence = 11) => {
    work += text.length;
    if (text.length > 32767 || work > 2_000_000) throw new RangeError();
    stack.push({ text, precedence });
  };
  const pop = () => {
    if (!stack.length) throw new RangeError();
    return stack.pop()!;
  };
  const ref = (r: number, c: number, relative: boolean) => {
    const flags = modern ? c : r;
    const relRow = flags & 0x8000, relCol = flags & 0x4000;
    const mask = modern ? 0xffff : 0x3fff;
    if (modern && c & 0x3f00) throw new RangeError();
    const rn = 1 + ((r + (relative && relRow ? row - 1 : 0)) & mask);
    const cn = 1 + ((c + (relative && relCol ? column - 1 : 0)) & 0xff);
    return (relCol ? '' : '$') + columnName(cn) + (relRow ? '' : '$') + rn;
  };
  try {
    while (pos < data.length) {
      const raw = byte();
      if (raw >= 128) return;
      const token = raw >= 0x20 ? (raw & 31) | 0x20 : raw;
      const binary = operators[token - 3];
      if (binary) {
        const [op, order] = binary, b = pop(), a = pop();
        push(wrap(a, order) + op + wrap(b, order, true), order);
      } else if (token === 0x12 || token === 0x13) {
        push((token === 0x12 ? '+' : '-') + wrap(pop(), 7), 7);
      } else if (token === 0x14) push(wrap(pop(), 6) + '%', 6);
      else if (token === 0x15) push('(' + pop().text + ')');
      else if (token === 0x16) push('');
      else if (token === 0x17) {
        const length = byte(), wide = modern ? data[pos] : 0;
        if (wide !== 0 && wide !== 1) return;
        const start = take(Number(modern) + length * (1 + wide));
        push('"' + biffString(data, start, length, context.version, context.codepage).replaceAll('"', '""') + '"');
      } else if (token === 0x19) {
        const flags = byte(), arg = word();
        if (flags & 4) take(2 * (arg + 1));
        if (flags & 16) push('SUM(' + pop().text + ')');
      } else if (token === 0x1c) {
        const error = biffError(byte());
        if (!error) return;
        push(error);
      } else if (token === 0x1d) push(byte() ? 'TRUE' : 'FALSE');
      else if (token === 0x1e) push(String(word()));
      else if (token === 0x1f) {
        const value = data.readDoubleLE(take(8));
        if (!Number.isFinite(value)) return;
        push(String(value));
      } else if (token === 0x21 || token === 0x22) {
        const n = token === 0x22 ? byte() : undefined;
        const fn = biffFunction(word());
        const count = n ?? fn?.count;
        if (!fn || count === undefined || count > stack.length || fn.count !== undefined && count !== fn.count) return;
        const args = stack.splice(stack.length - count).map(e => e.precedence === 8 ? '(' + e.text + ')' : e.text);
        push(fn.name + '(' + args.join(',') + ')');
      } else if (token === 0x23 && modern) {
        const name = context.names[data.readUInt32LE(take(4)) - 1];
        if (!name) return;
        push(name);
      } else if ([0x24, 0x25, 0x2c, 0x2d, 0x3a, 0x3b].includes(token)) {
        const ext = token >= 0x3a, relative = token === 0x2c || token === 0x2d, area = Boolean(token & 1);
        if (ext && !modern) return;
        const sheet = ext ? context.externalSheets[word()] : '';
        if (sheet === undefined) return;
        const r1 = word(), r2 = area ? word() : r1;
        const col = modern ? word : byte;
        const start = ref(r1, col(), relative);
        push(sheet + start + (area ? ':' + ref(r2, col(), relative) : ''));
      } else if (token === 0x2a || token === 0x2b) {
        take((modern ? 4 : 3) * (token === 0x2b ? 2 : 1));
        push('#REF!');
      } else if (token === 0x29) take(2);
      else if (token === 0x26 || token === 0x27 || token === 0x28) take(6);
      else return;
    }
    if (stack.length === 1 && stack[0]!.text) return stack[0]!.text;
  } catch (error) {
    if (!(error instanceof RangeError)) throw error;
  }
}
