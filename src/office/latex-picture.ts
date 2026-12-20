import { formulaTokens, normalizeLatex } from './office-math-latex.js';
import { LatexLexicalError, type Token } from './office-math-latex-tokens.js';
import { inlineFormula } from './formula-reading.js';

const preamble = /^(?:\\pagestyle\{empty\}|\\usepackage\{(?:amsmath|amssymb|amsfonts|mathtools|CJKutf8)\})$/u;
const envelope = '\\begin{document}', end = '\\end{document}';
export const MAX_TEX_PICTURE = 16_384;

// Image metadata contains source, not an instruction to render TeX.
// Accept a closed grammar of mathematical tokens, matched environments
// and literal text. Everything else keeps the saved picture.
function environments(tokens: Token[]): boolean {
  const stack: string[] = [];
  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i]!;
    if (token.kind === 'group' && !environments(token.children)) return false;
    if (token.kind === 'escape' && !/^\\[\\,;:!{}|%_& ]$/u.test(token.text)) return false;
    if (token.kind !== 'command' || token.text !== 'begin' && token.text !== 'end') continue;
    const name = tokens[++i];
    if (name?.kind !== 'group') return false;
    if (token.text === 'begin') stack.push(name.text);
    else if (stack.pop() !== name.text) return false;
  }
  return !stack.length;
}

function formula(value: string) {
  const source = value.trim().replace(/^\\rm\{([a-zA-Z]{1,12})\}/u, '\\mathrm{$1}');
  if (!source || /[`#$]|\\(?:begin|end)(?!\{)/u.test(source)) return;
  try {
    if (!environments(formulaTokens(source))) return;
  } catch (error) {
    if (error instanceof LatexLexicalError) return;
    throw error;
  }
  const reading = normalizeLatex(source).text.trim();
  return inlineFormula(reading);
}

function line(text: string) {
  const chunks: string[] = [];
  let from = 0;
  while (from < text.length) {
    const open = text.indexOf('$', from);
    const literal = text.slice(from, open < 0 ? text.length : open);
    if (/[\\`%#{}^_&~]/u.test(literal)) return;
    if (literal.trim()) chunks.push(literal.trim().replace(/\s+/gu, ' '));
    if (open < 0) break;
    const delimiter = text[open + 1] === '$' ? '$$' : '$';
    const start = open + delimiter.length;
    const close = text.indexOf(delimiter, start);
    if (close < 0) return;
    const math = formula(text.slice(start, close));
    if (!math) return;
    chunks.push(math);
    from = close + delimiter.length;
  }
  return chunks.map((s, i) => i && !/^[，。！？；：、.,;]/u.test(s) && !/[，。！？；：、]$/u.test(chunks[i - 1]!) ? ' ' + s : s).join('');
}

export function latexPictureText(value: string) {
  if (value.length > MAX_TEX_PICTURE || /[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f-\u009f\u202a-\u202e\u2066-\u2069]/u.test(value)) return;
  const source = value.replace(/\r\n?/gu, '\n').trim();
  const start = source.indexOf(envelope);
  if (start < 1 || !source.endsWith(end)) return;
  const header = source.slice(0, start).split('\n').map(s => s.trim()).filter(Boolean);
  if (header.shift() !== '\\documentclass{article}' || header.some(s => !preamble.test(s))) return;
  let body = source.slice(start + envelope.length, -end.length).trim();
  const cjk = /^\\begin\{CJK\}\{UTF8\}\{[a-zA-Z0-9_-]+\}([\s\S]*?)\\end\{CJK\}$/u.exec(body);
  if (cjk) body = cjk[1]!.trim();
  if (!body.includes('$')) return;
  const list = body.indexOf('\\begin{itemize}');
  if (list < 0) return line(body);
  const intro = line(body.slice(0, list));
  if (intro === undefined || !body.endsWith('\\end{itemize}')) return;
  const [leading, ...items] = body.slice(list + '\\begin{itemize}'.length, -'\\end{itemize}'.length).split(/\\item\s+/u);
  if (leading?.trim() || !items.length || items.length > 64) return;
  const rows = intro ? [intro] : [];
  for (const item of items) {
    const content = line(item);
    if (!content) return;
    rows.push('• ' + content);
  }
  return rows.join('\n');
}
