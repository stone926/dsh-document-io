import { mathTextOperators, uniformFormulaWeight } from './formula-weight.js';
import { optimizationReading } from './formula-optimization.js';
import { inlineFormulaCases } from './formula-cases.js';
import { shortCaption } from './object-caption.js';
import { MATH_GAP_LABEL } from './office-math-gaps.js';
import { formulaTokens } from './office-math-latex.js';
import { commandArgumentCount, LatexLexicalError, scripted, type Token } from './office-math-latex-tokens.js';

type Part = { kind: 'math' | 'space' | 'prose'; value: string };
const raw = (t: Token) => t.kind === 'command' ? '\\' + t.text : t.text;
const word = /^[\p{Script=Han}，、。！？：； ]+$/u;
const punct = /^[,，。:：;；、.?？]/u;
const edge = /[，。！？：；、,.?]$/u;
const relation = /^(?:leq?|geq?|in|notin|to|neq?|approx|sim|cdot|times|pm|mp|div)$/u;
const boundary = /^(?:在|令|使|若|当|设|为|则|而|或|和|与|且|求|的|由|取|有|从|对|到|又|即|以|得|故|可|易)$/u;

function units(text: string) {
  if (text.length > 65536 || !/\\(?:text\{|mspace\{|quad|qquad|[,;: ])/u.test(text)
    || /[\r\n$&]|\\(?:begin|end|middle|limits|nolimits)\b|\\left(?![(\[|])|\\right(?![)\]|])|\\\\/u.test(text) || MATH_GAP_LABEL.test(text)) return;
  let tokens: Token[];
  try { tokens = formulaTokens(text); }
  catch (error) {
    if (error instanceof LatexLexicalError) return;
    throw error;
  }
  const parts: Part[] = [];
  let depth = 0, bars = 0, plainBar = false, pending = 0;
  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i]!, next = tokens[i + 1];
    if (pending) {
      // A command with an implicit or optional argument has no safe split
      // boundary here. Its contents must stay in the original formula.
      if (t.kind !== 'group') return;
      pending--;
    } else if (t.kind === 'command' && next?.kind === 'group') {
      if (t.text === 'text' && !depth && !bars && !plainBar && !scripted(tokens, i + 2)) {
        const body = next.text.slice(1, -1), trimmed = body.trim();
        const prior = parts.at(-1)?.value ?? '';
        if (!/[_^=+\-*/<>]\s*$/u.test(prior) && !/^\s*[_^=+\-*/<>]/u.test(tokens[i + 2]?.text ?? '')
          && !(prior.startsWith('\\') && relation.test(prior.slice(1)))
          && !(tokens[i + 2]?.kind === 'command' && relation.test(tokens[i + 2]!.text))
          && (word.test(body) && (trimmed.length > 1 || boundary.test(trimmed))
            || /^[A-Za-z]+(?: [A-Za-z]+){2,}[,.:;]?$/u.test(trimmed))) {
          parts.push({ kind: 'prose', value: trimmed });
          i++;
          continue;
        }
      }
      if (t.text === 'mspace' && /^\{\d+(?:\.\d+)?mu\}$/u.test(next.text) && !scripted(tokens, i + 2)) {
        parts.push({ kind: 'space', value: raw(t) + raw(next) });
        i++;
        continue;
      }
      pending = commandArgumentCount(t.text);
    } else if ((t.kind === 'escape' && /^\\[ ;:,]$/u.test(t.text)
      || t.kind === 'command' && (t.text === 'quad' || t.text === 'qquad')) && !scripted(tokens, i + 1)) {
      parts.push({ kind: 'space', value: raw(t) });
      continue;
    } else if (t.kind === 'command' && commandArgumentCount(t.text)) return;
    if (t.kind === 'raw') {
      const previous = tokens[i - 1];
      for (const [at, scalar] of Array.from(t.text).entries()) {
        if (scalar === '|') {
          if (!at && previous?.kind === 'command' && previous.text === 'left') bars++;
          else if (!at && previous?.kind === 'command' && previous.text === 'right') {
            if (--bars < 0) return;
          } else plainBar = !plainBar;
        }
        if ('([（'.includes(scalar)) depth++;
        if (')]）'.includes(scalar) && --depth < 0) return;
      }
    }
    parts.push({ kind: 'math', value: raw(t) });
  }
  if (!pending && !depth && !bars && !plainBar) return parts;
}

// The decoder retains its LaTeX. Only the body reading separates an
// unambiguous sentence from surrounding top-level mathematical spans.
export function inlineFormula(text: string, delimiter: '$' | '$$' = '$'): string {
  if (delimiter === '$$') {
    const optimization = optimizationReading('$' + text + '$');
    if (optimization) return optimization.replaceAll('\n', ' · ');
  }
  const ordinal = /^\\text\{第\}(\d{1,6})\\text\{([\p{Script=Han}]{1,12})\}$/u.exec(text);
  if (ordinal) return '第' + ordinal[1] + ordinal[2];
  text = uniformFormulaWeight(mathTextOperators(text));
  if (!MATH_GAP_LABEL.test(text)) {
    text = inlineFormulaCases(text)
      .replace(/(?<!\\)\\(sin|cos|tan|log|ln|angle|alpha|beta|gamma|delta|Delta|mu|rho|theta)\{\}(?=[a-zA-Z])/gu, '\\$1 ')
      .replace(/([,，])\\(?:hspace\{[1-3]bp\}|mspace\{[1-6]mu\}) *(?=[a-zA-Z\d]|\\(?:forall|exists)\b)/gu, '$1 ');
  }
  const original = delimiter + text + delimiter;
  const parts = units(text);
  if (!parts?.length) return original;
  const pieces: string[] = [];
  let math = '', prose = '';
  const flush = () => {
    const equation = math.trim();
    if (equation) pieces.push('$' + uniformFormulaWeight(equation) + '$');
    math = '';
  };
  for (let i = 0; i < parts.length; i++) {
    const part = parts[i]!;
    if (part.kind === 'space') {
      let end = i + 1;
      while (parts[end]?.kind === 'space') end++;
      const next = parts[end];
      if (next?.kind === 'math' && math.trim() && !punct.test(next.value)) {
        const pad = /^\s/u.test(next.value) ? '' : ' ';
        if (end - i >= 4) math += '\\quad' + pad;
        else if (end === i + 1 && /^\\mspace\{[1-6]mu\}$/u.test(part.value)
          && (/[=<>∵∴]$/u.test(math) || /^[=<>]/u.test(next.value) || relation.test(next.value.slice(1)) && next.value.startsWith('\\'))) math += pad;
        else if (edge.test(math) && part.value !== '\\quad' && part.value !== '\\qquad') math += pad;
        else for (let at = i; at < end; at++) math += parts[at]!.value;
      } else if (next?.kind === 'prose' && prose) {
        pieces.push(prose);
        prose = '';
      }
      i = end - 1;
      continue;
    }
    if (part.kind === 'prose') {
      const space = math.length > 0 && !math.trim();
      if (edge.test(math)) {
        const mark = math.at(-1)!;
        math = math.slice(0, -1);
        flush();
        if (pieces.length) pieces[pieces.length - 1] += mark;
        else prose += mark;
      } else flush();
      if (prose && (space || /[A-Za-z]$/u.test(prose))) {
        pieces.push(prose);
        prose = '';
        math = '';
      }
      prose += part.value;
    } else {
      let value = part.value;
      if (prose && punct.test(value)) {
        prose += value[0];
        value = value.slice(1);
      }
      if (prose && value.trim()) { pieces.push(prose); prose = ''; }
      math += value;
    }
  }
  if (prose) pieces.push(prose);
  if (!pieces.length) return math.trim() ? delimiter + math.trim() + delimiter : original;
  if (edge.test(math)) {
    const mark = math.at(-1)!;
    math = math.slice(0, -1);
    flush();
    if (pieces.length) pieces[pieces.length - 1] += mark;
    else pieces.push(mark);
  } else flush();
  return pieces.map((piece, i) => i && !/[，。！？：；、]$/u.test(pieces[i - 1]!) ? ' ' + piece : piece).join('') || original;
}

// A shortened target name must close every inline math delimiter. Use
// the left side of an equation when it ends at a top-level equality.
export function formulaCaption(text: string, limit = 80) {
  if (text.length <= limit) return text;
  const prefix = shortCaption(text, limit).slice(0, -1);
  const dollars = [...prefix.matchAll(/(?<!\\)\$/gu)];
  if (!(dollars.length % 2)) return prefix + '…';
  const open = dollars.at(-1)!.index!, close = text.indexOf('$', open + 1);
  if (close < 0) return prefix + '…';
  const lead = text.slice(0, open);
  const math = text.slice(open + 1, close).replace(/^\\begin\{(?:gathered|aligned)\}/u, '');
  let depth = 0, argumentsOpen = 0;
  for (let i = 0; i < math.length && lead.length + i + 4 <= limit; i++) {
    const c = math[i];
    if (c === '\\') {
      if (math[i + 1] === '\\') break;
      if (math.startsWith('\\left', i)) argumentsOpen++;
      if (math.startsWith('\\right', i)) argumentsOpen--;
      if (math[i + 1] === '{' || math[i + 1] === '}') i++;
    } else if (c === '{' || c === '(' || c === '[') depth++;
    else if (c === '}' || c === ')' || c === ']') depth--;
    else if (!depth && !argumentsOpen && c === '=' && i > 1) {
      return lead + '$' + math.slice(0, i) + '$ …';
    }
  }
  return lead.trimEnd() ? lead.trimEnd() + '…' : 'formula';
}

export function standaloneFormula(text: string) {
  return optimizationReading(text) ?? delimitedFormula(text);
}

export function delimitedFormula(text: string) {
  const trimmed = text.trim();
  if (trimmed.length <= 2 || !trimmed.startsWith('$') || !trimmed.endsWith('$')) return text;
  const start = text.length - text.trimStart().length;
  return text.slice(0, start) + inlineFormula(trimmed.slice(1, -1)) + text.slice(start + trimmed.length);
}
