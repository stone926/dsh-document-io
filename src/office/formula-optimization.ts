import { MATH_GAP_LABEL } from './office-math-gaps.js';
import { formulaTokens } from './office-math-latex.js';
import { LatexLexicalError, type Token } from './office-math-latex-tokens.js';

function slots(row: string) {
  const columns = row.split('&');
  if (columns.length !== 2 || columns.some(c => !c.trim())) return;
  let tokens: Token[];
  try {
    tokens = formulaTokens(columns[0]!.trim());
    formulaTokens(columns[1]!);
  } catch (error) {
    if (error instanceof LatexLexicalError) return;
    throw error;
  }
  return { tokens, expression: '$' + columns[1]!.trim() + '$' };
}

// Accept only words, styling and spacing in a label. Reject a second
// operator, a scripted term or a formula used as a matrix entry.
function label(tokens: Token[]): string | undefined {
  let value = '';
  for (let i = 0; i < tokens.length; i++) {
    const current = tokens[i]!;
    if (current.kind === 'group' && current.text === '{}') continue;
    if (current.kind === 'raw' && /^[A-Za-z. ]+$/u.test(current.text)) value += current.text;
    else if (current.kind === 'escape' && /^\\[ ,:;]$/u.test(current.text)) value += ' ';
    else if (current.kind === 'command' && /^(?:min|max)$/u.test(current.text)) value += current.text;
    else if (current.kind === 'command' && /^(?:text|operatorname|mathrm|mathbf)$/u.test(current.text)) {
      const next = tokens[++i];
      if (next?.kind !== 'group' || !/^\{[A-Za-z. ]+\}$/u.test(next.text)) return;
      value += next.text.slice(1, -1);
    } else return;
  }
  return value.replace(/\s+/gu, ' ').trim();
}

export function optimizationReading(text: string) {
  if (text.length > 8192 || !text.includes('\\begin{matrix}') || MATH_GAP_LABEL.test(text)) return;
  const match = /^\s*\$\\begin\{matrix\}(.+)\\end\{matrix\}\$\s*$/u.exec(text);
  if (!match || /\\(?:begin|end|left|right)\b|\\&|\$/u.test(match[1]!)) return;
  const rows = match[1]!.split('\\\\');
  if (rows.length < 2 || rows.length > 12) return;
  const objective = slots(rows[0]!), constraint = slots(rows[1]!);
  if (!objective || !constraint) return;
  let variables: string | undefined, name: string | undefined;
  const [op, scope, title] = objective.tokens;
  if (op?.kind === 'command' && op.text === 'underset' && scope?.kind === 'group' && title?.kind === 'group'
    && objective.tokens.slice(3).every(t => t.kind === 'group' && t.text === '{}' || t.kind === 'raw' && !t.text.trim())) {
    variables = scope.text.slice(1, -1).trim();
    if (!variables) return;
    name = label(title.children);
  } else name = label(objective.tokens);
  const subject = label(constraint.tokens);
  if (!name || !/^(?:min|max)(?:imi[sz]e)?$/iu.test(name) || !subject || !/^(?:subject to|s\.?\s*t\.?)$/iu.test(subject)) return;
  const result = [name + ' ' + objective.expression + (variables ? ' over $' + variables + '$' : ''),
    subject + ' ' + constraint.expression];
  for (const extra of rows.slice(2)) {
    const row = extra.split('&');
    if (row.length !== 2 || row[0]!.trim() || !row[1]!.trim()) return;
    try { formulaTokens(row[1]!); }
    catch (error) { if (error instanceof LatexLexicalError) return; throw error; }
    result.push('  $' + row[1]!.trim() + '$');
  }
  return result.join('\n');
}
