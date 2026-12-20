import type { TableCell, TableIR, TableReadingLine } from '../grid-types.js';
import { MATH_GAP_LABEL } from './office-math-gaps.js';
import { formulaTokens } from './office-math-latex.js';
import { LatexLexicalError } from './office-math-latex-tokens.js';
import { uniformFormulaWeight } from './formula-weight.js';

const definition = /^(.+?=)\s*\\left\\\{\s*\\begin\{(gathered|matrix)\}(.+)\\end\{\2\}(?:\\ |\s)*\\right\.$/u;
const gap = /(?:\\(?:qquad|quad|[ ;,:])|\s)+$/u;

function formula(cell: TableCell | undefined) {
  if (!cell?.formulaSource || cell.text.length > 16384 || MATH_GAP_LABEL.test(cell.text)) return;
  const match = /^\$([^$\r\n]+)\$$/u.exec(cell.text.trim());
  return match?.[1];
}

function valid(value: string) {
  if (!value.trim() || /[&\r\n$]|\\(?:begin|end|left|right|middle)\b/u.test(value)) return false;
  try { formulaTokens(value); return true; }
  catch (error) { if (error instanceof LatexLexicalError) return false; throw error; }
}

function condition(source: string) {
  if (!valid(source)) return;
  const outer = formulaTokens(source).length === 2 && /^\\(boldsymbol|mathbf)\{(.+)\}$/u.exec(source);
  const body = outer ? outer[2]! : source;
  const match = /^(?:\\(?:text|mathrm|boldsymbol|mathbf)\{(if|when|若|当|如果)\}|(if|when)(?=\\ |\s))(?:\\ |\s)*(.*)$/iu.exec(body);
  if (!match || !valid(match[3]!)) return;
  const test = outer ? '\\' + outer[1] + '{' + match[3] + '}' : match[3]!;
  return (match[1] ?? match[2]) + ' $' + uniformFormulaWeight(test) + '$';
}

const split = /(?:\\,)?([,，]) *(?:\\(?:q?quad\b|mspace\{\d+mu\}|hspace\{\d+bp\}|[,;: ])) */gu;

// A brace can denote a system or a list. Add an alignment column only
// if every row has a value, a comma, explicit spacing and a condition.
export function inlineFormulaCases(text: string) {
  if (text.length > 8192 || !text.endsWith('\\right.') || MATH_GAP_LABEL.test(text)) return text;
  const match = definition.exec(text);
  if (!match || !valid(match[1]!) || /\\text\b/u.test(match[3]!)) return text;
  const rows = match[3]!.split('\\\\'), result: string[] = [];
  if (rows.length < 2 || rows.length > 16) return text;
  for (const row of rows) {
    const [delimiter, extra] = row.matchAll(split);
    if (!delimiter || extra) return text;
    const lhs = row.slice(0, delimiter.index).trim();
    const rhs = row.slice(delimiter.index + delimiter[0].length).trim();
    if (/[=<>]/u.test(lhs) || !/(?:[<>=≤≥]|\\(?:leq?|geq?|neq?|in|notin)(?![a-zA-Z]))/u.test(rhs)) return text;
    for (const part of [lhs, rhs]) {
      if (!valid(part)) return text;
      let depth = 0;
      for (const c of part) {
        if (c === '(' || c === '[') depth++;
        if ((c === ')' || c === ']') && --depth < 0) return text;
      }
      if (depth) return text;
    }
    result.push(lhs + delimiter[1] + ' & ' + rhs);
  }
  return match[1] + '\\begin{cases}' + result.join(' \\\\ ') + '\\end{cases}';
}

// A spanning formula with one explicit left brace can be written next
// to a column of conditions. Only pair rows when every slot agrees.
export function tableFormulaCases(table: TableIR, width = Infinity) {
  const { num_rows: rows, num_cols: columns, table_cells: cells } = table.data ?? table;
  if (!rows || rows < 2 || rows > 16 || columns !== 2 && columns !== 3 || !cells
    || cells.length !== 1 + rows * (columns - 1) || table.imageCells?.length || table.chart
    || cells.some(c => c.headerScope || (c.col_span ?? 1) !== 1 || c.imageSources?.length || c.contentParts)) return;
  const at = (r: number, c: number) => cells.find(v => v.start_row_offset_idx === r && v.start_col_offset_idx === c);
  const first = at(0, 0);
  if (first?.row_span !== rows || cells.some(c => c !== first && (c.row_span ?? 1) !== 1)) return;
  const match = definition.exec(formula(first) ?? '');
  if (!match || !valid(match[1]!)) return;
  const values = match[3]!.split('\\\\').map(row => row.trim().replace(gap, ''));
  if (values.length !== rows || !values.every(valid)) return;
  const lines = ['$' + uniformFormulaWeight(match[1]!) + '$'];
  const attribution: TableReadingLine[] = [{ line: 1, row: 1, columns: [1] }];
  for (const [i, value] of values.entries()) {
    const test = condition(formula(at(i, 1)) ?? '');
    if (!test) return;
    const label = columns === 3 ? at(i, 2)?.text.trim() : '';
    if (columns === 3 && !/^(?:[①-⑳]|[（(][a-z\d]{1,3}[）)])$/iu.test(label ?? '')) return;
    const left = '  ' + (label || '•') + ' $' + uniformFormulaWeight(value) + '$';
    const combined = left + '  ' + test;
    if (combined.length <= width) {
      attribution.push({ line: lines.push(combined), row: i + 1, columns: columns === 2 ? [1, 2] : [1, 2, 3] });
    } else {
      attribution.push({ line: lines.push(left), row: i + 1, columns: columns === 2 ? [1] : [1, 3] });
      attribution.push({ line: lines.push('    ' + test), row: i + 1, columns: [2] });
    }
  }
  return { lines, attribution, format: 'text' as const, cuts: 0 };
}
