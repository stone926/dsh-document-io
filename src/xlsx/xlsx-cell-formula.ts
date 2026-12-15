import { columnName } from '../grid.js';

type Axis = 'row' | 'column';
interface Reference { start: number; end: number; axis: Axis; value: number }
export type FormulaTranslation = (rows: number, columns: number) => string | undefined;
export const MAX_SHARED_FORMULA_LENGTH = 65536;

const errors = /^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|UNKNOWN!|CONNECT!|BUSY!)/i;
const separator = /[+\-*/^&=><%,;{}()\s]/;
const rowPattern = /^\$?[1-9]\d{0,6}$/;
const columnPattern = /^\$?[A-Z]{1,3}$/i;
const addressPattern = /^(\$?[A-Z]{1,3})(\$?[1-9]\d{0,6})#?$/i;

function limit(axis: Axis): number { return axis === 'row' ? 1048576 : 16384; }

function coordinateValue(axis: Axis, literal: string): number {
  const raw = literal.startsWith('$') ? literal.slice(1) : literal;
  if (axis === 'row') return Number(raw);
  let value = 0;
  for (const letter of raw.toUpperCase()) value = value * 26 + letter.charCodeAt(0) - 64;
  return value;
}

function addReference(references: Reference[], axis: Axis, literal: string, value: number, start: number) {
  if (!literal.startsWith('$')) references.push({ start, end: start + literal.length, axis, value });
}

function skipQuoted(formula: string, from: number): number {
  const quote = formula[from]!;
  for (let at = from + 1; at < formula.length; at++) {
    if (formula[at] !== quote) continue;
    if (formula[at + 1] !== quote) return at + 1;
    at++;
  }
  return -1;
}

function skipBrackets(formula: string, from: number): number {
  let depth = 1;
  for (let at = from + 1; at < formula.length; at++) {
    if (formula[at] === "'" && /[['\]#@]/.test(formula[at + 1] ?? '')) at++;
    else if (formula[at] === '[') depth++;
    else if (formula[at] === ']' && --depth === 0) return at + 1;
  }
  return -1;
}

interface OperandPart { start: number; end: number }

function operand(formula: string, from: number): { end: number; parts: OperandPart[] } | undefined {
  const parts: OperandPart[] = [];
  let start = from, qualified = false, at = from;
  while (at < formula.length && !separator.test(formula[at]!)) {
    const token = formula[at]!;
    if (token === "'" || token === '[') {
      at = token === '[' ? skipBrackets(formula, at) : skipQuoted(formula, at);
      if (at < 0) return undefined;
      continue;
    }
    if (token === '!') {
      if (!qualified) parts.length = 0;
      qualified = true;
      start = at + 1;
    } else if (token === ':') {
      parts.push({ start, end: at });
      start = at + 1;
    } else if (token === '#' && at === start) {
      const error = errors.exec(formula.slice(at));
      if (!error) return undefined;
      at += error[0].length;
      continue;
    } else if (token === '"' || token === ']') return undefined;
    at++;
  }
  parts.push({ start, end: at });
  return { end: at, parts };
}

function operandReferences(formula: string, parts: OperandPart[], references: Reference[]) {
  const literals = parts.map(({ start, end }) => formula.slice(start, end));
  const axis = literals.length === 2 && (literals.every(value => rowPattern.test(value)) ? 'row'
    : literals.every(value => columnPattern.test(value)) ? 'column' : undefined);
  if (axis) {
    const values = literals.map(literal => coordinateValue(axis, literal));
    if (values.every(value => value <= limit(axis))) {
      for (const [index, part] of parts.entries()) addReference(references, axis, literals[index]!, values[index]!, part.start);
    }
    return;
  }
  for (const [index, part] of parts.entries()) {
    const literal = literals[index]!;
    const implicit = literal.startsWith('@') ? 1 : 0;
    const match = addressPattern.exec(literal.slice(implicit));
    if (!match) continue;
    const start = part.start + implicit;
    const column = coordinateValue('column', match[1]!);
    const row = coordinateValue('row', match[2]!);
    if (column > limit('column') || row > limit('row')) continue;
    addReference(references, 'column', match[1]!, column, start);
    addReference(references, 'row', match[2]!, row, start + match[1]!.length);
  }
}

export function compileSharedFormula(formula: string): FormulaTranslation | undefined {
  if (formula.length > MAX_SHARED_FORMULA_LENGTH) return undefined;
  const references: Reference[] = [], nesting: string[] = [];
  for (let at = 1; at < formula.length;) {
    const token = formula[at]!;
    if (token === '"') {
      at = skipQuoted(formula, at);
      if (at < 0) return undefined;
    } else if (separator.test(token)) {
      if (token === '(' || token === '{') nesting.push(token);
      if (token === ')' && nesting.pop() !== '(' || token === '}' && nesting.pop() !== '{') return undefined;
      at++;
    } else {
      const result = operand(formula, at);
      if (!result) return undefined;
      if (formula[result.end] !== '(') operandReferences(formula, result.parts, references);
      at = result.end;
    }
  }
  if (nesting.length) return undefined;
  return (rows, columns) => {
    const output: string[] = [];
    let at = 0;
    for (const item of references) {
      const value = item.value + (item.axis === 'row' ? rows : columns);
      if (value < 1 || value > limit(item.axis)) return undefined;
      output.push(formula.slice(at, item.start), item.axis === 'row' ? String(value) : columnName(value));
      at = item.end;
    }
    output.push(formula.slice(at));
    return output.join('');
  };
}
