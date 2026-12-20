import { MATH_GAP_LABEL } from './office-math-gaps.js';
import { formulaTokens, latexText, normalizeLatex } from './office-math-latex.js';
import { SPACED_OPERATORS, LatexLexicalError, scripted, type Token } from './office-math-latex-tokens.js';

const structural = new Set(['frac', 'sqrt', 'left', 'right', 'neg', 'vdash', 'models', 'quad', 'qquad', 'cdots', 'ldots', 'dots']);
const capital = /^\\(?:Gamma|Delta|Theta|Lambda|Xi|Pi|Sigma|Upsilon|Phi|Psi|Omega)(?:\{\})?$/u;
const atom = /^(?:[a-zA-Z0-9]+|\\[A-Za-z]+(?:\{\})?)$/u;

export function mathTextOperators(text: string) {
  if (text.length > 65536 || !text.includes('\\text{') || MATH_GAP_LABEL.test(text)) return text;
  const next = text.replace(/(?<!\\)\\text\{([()[\]→←↔⇒⇔∀∃∧∨¬≤≥≠∈∉]+)\}/gu,
    (run, symbols: string) => /[→←↔⇒⇔∀∃∧∨¬≤≥≠∈∉]/u.test(symbols) ? latexText(symbols) : run);
  return next === text ? text : normalizeLatex(next).text;
}

// Some editors include the opening parenthesis of f(x_i) in the
// script base. A closing parenthesis directly after the script confirms
// the end of the argument. Leave closed compound bases alone.
function endsInArgument(items: Token[], i: number, body: string) {
  const before = items[i - 1], op = items[i + 1], script = items[i + 2], after = items[i + 3];
  if (before && (before.kind !== 'raw' || !/[=+\-(:,]$/u.test(before.text))) return false;
  if (op?.kind !== 'raw' || !/\([A-Za-z]$/u.test(body)) return false;
  const close = after?.kind === 'raw' && after.text.startsWith(')')
    || after?.kind === 'command' && /^(?:boldsymbol|mathbf)$/u.test(after.text) && items[i + 4]?.text === '{)}';
  if (!/^[_^][\da-zA-Z]\)/u.test(op.text) && !(/^[_^]$/u.test(op.text) && script?.kind === 'group' && close)) return false;
  let depth = 0;
  for (const c of body) {
    if (c === '(') depth++;
    if (c === ')' && --depth < 0) return false;
  }
  return depth === 1;
}

// Some authors apply the same weight to every mathematical letter.
// Keep one explicit scope. Mixed weights, other alphabets, prose
// and uncertain commands keep their individual runs.
export function uniformFormulaWeight(text: string): string {
  if (text.length < 21 || text.length > 65536 || MATH_GAP_LABEL.test(text)) return text;
  const style = text.includes('\\boldsymbol{') ? 'boldsymbol' : text.includes('\\mathbf{') ? 'mathbf' : undefined;
  if (!style) return text;
  let tokens: Token[];
  try { tokens = formulaTokens(text); }
  catch (error) {
    if (error instanceof LatexLexicalError) return text;
    throw error;
  }
  let styled = 0;
  function fold(items: Token[]): string | undefined {
    const out: string[] = [];
    let commandEnd = false;
    const append = (value: string) => {
      if (commandEnd && /^[a-zA-Z]/u.test(value)) out.push(' ');
      out.push(value);
      commandEnd = /\\[a-zA-Z]+$/u.test(value);
    };
    for (let i = 0; i < items.length; i++) {
      const token = items[i]!;
      if (token.kind === 'group') {
        const body = fold(token.children);
        if (body === undefined) return;
        append(endsInArgument(items, i, body) ? body : '{' + body + '}');
      } else if (token.kind !== 'command') {
        if (token.kind === 'raw' && /[\p{L}$&]/u.test(token.text) || token.text === '\\\\') return;
        append(token.text);
      } else if (token.text === 'boldsymbol' || token.text === 'mathbf') {
        const group = items[++i];
        if (group?.kind !== 'group') return;
        const value = group.text.slice(1, -1);
        const simple = atom.test(value);
        if (!simple && (token.text !== style || !value || !group.children.every(t =>
          t.kind === 'raw' ? /^[a-zA-Z0-9+\-=()/,.<>\s]+$/u.test(t.text)
            : t.kind === 'command' ? SPACED_OPERATORS.has(t.text) || structural.has(t.text)
              && /^(?:quad|qquad|cdots|ldots|dots)$/u.test(t.text)
              : t.kind === 'escape' && /^\\[ ;,:]$/u.test(t.text)))) return;
        if (token.text === 'mathbf' && style === 'boldsymbol' && !capital.test(value) && !/^\d+$/u.test(value)) {
          if (value.startsWith('\\')) return;
          append('\\mathrm{' + value + '}');
        } else {
          // Keep compound bases intact when an exponent applies to the
          // entire run. A TeX subscript without braces consumes one atom.
          const previous = items[i - 2];
          const implicit = previous?.kind === 'raw' && /[_^]\s*$/u.test(previous.text);
          const grouped = value.length > 1 && (implicit || scripted(items, i + 1));
          append(grouped ? group.text : value);
          styled++;
        }
      } else if (structural.has(token.text) || SPACED_OPERATORS.has(token.text)) {
        if (token.text === 'frac' && (items[i + 1]?.kind !== 'group' || items[i + 2]?.kind !== 'group')
          || token.text === 'sqrt' && items[i + 1]?.kind !== 'group') return;
        append('\\' + token.text);
      } else return;
    }
    return out.join('');
  }
  const body = fold(tokens);
  if (!body || styled < 2) return text;
  const normalized = normalizeLatex(body).text
    .replace(/\\(log|ln|exp)(_[a-zA-Z\d])?\s*\{([a-zA-Z\d])\}(?![a-zA-Z_^])/gu, '\\$1$2 $3');
  const compact = '\\' + style + '{' + normalized + '}';
  return compact.length < text.length ? compact : text;
}
