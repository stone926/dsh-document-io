import { createHash } from 'node:crypto';
import { isPuaCode, symbolMarker } from '../font/symbol-maps.js';

export const LATEX_READABILITY_VERSION = 'latex-readability-v4';

export const MATH_FUNCTIONS: ReadonlySet<string> = new Set('sin cos tan cot sec csc sinh cosh tanh coth arcsin arccos arctan log ln exp lim limsup liminf max min sup inf det gcd ker dim arg deg hom Pr'.split(' '));
const mathSymbols = new Map(Object.entries({
  α: 'alpha', β: 'beta', γ: 'gamma', δ: 'delta', ε: 'varepsilon', ζ: 'zeta', η: 'eta', θ: 'theta', ι: 'iota', κ: 'kappa', λ: 'lambda', μ: 'mu', ν: 'nu', ξ: 'xi', π: 'pi', ρ: 'rho', σ: 'sigma', τ: 'tau', υ: 'upsilon', φ: 'varphi', χ: 'chi', ψ: 'psi', ω: 'omega',
  Γ: 'Gamma', Δ: 'Delta', Θ: 'Theta', Λ: 'Lambda', Ξ: 'Xi', Π: 'Pi', Σ: 'Sigma', Υ: 'Upsilon', Φ: 'Phi', Ψ: 'Psi', Ω: 'Omega',
  'ϵ': 'epsilon', 'ϑ': 'vartheta', 'ϰ': 'varkappa', 'ϕ': 'phi', 'ϖ': 'varpi', 'ϱ': 'varrho', ς: 'varsigma',
  '∑': 'sum', '∏': 'prod', '∐': 'coprod', '∫': 'int', '∬': 'iint', '∭': 'iiint', '∮': 'oint',
  '⋃': 'bigcup', '⋂': 'bigcap', '⋁': 'bigvee', '⋀': 'bigwedge', '⨁': 'bigoplus', '⨂': 'bigotimes',
  '±': 'pm', '∓': 'mp', '×': 'times', '÷': 'div', '⋅': 'cdot', '·': 'cdot', '∗': 'ast',
  '≤': 'leq', '≥': 'geq', '≠': 'neq', '≈': 'approx', '≅': 'cong', '≡': 'equiv', '∝': 'propto',
  '∈': 'in', '∉': 'notin', '∋': 'ni', '⊂': 'subset', '⊃': 'supset', '⊆': 'subseteq', '⊇': 'supseteq',
  '∪': 'cup', '∩': 'cap', '∅': 'emptyset', '∀': 'forall', '∃': 'exists', '¬': 'neg', '∧': 'wedge', '∨': 'vee',
  '⊕': 'oplus', '⊗': 'otimes', '⊥': 'perp', '∥': 'parallel', '∣': 'mid', '∞': 'infty', '∂': 'partial', '∇': 'nabla',
  '→': 'to', '←': 'leftarrow', '↔': 'leftrightarrow', '⇒': 'Rightarrow', '⇐': 'Leftarrow', '⇔': 'Leftrightarrow',
  '↦': 'mapsto', '↑': 'uparrow', '↓': 'downarrow', '…': 'ldots', '⋯': 'cdots', '⋮': 'vdots', '⋱': 'ddots',
  'ℵ': 'aleph', 'ℏ': 'hbar', 'ℓ': 'ell', 'ℜ': 'Re', 'ℑ': 'Im', '∠': 'angle',
}));

export function latexSymbolCommand(scalar: string): string | undefined {
  return mathSymbols.get(scalar);
}

export type MathFontCommand = 'mathbf' | 'boldsymbol' | 'mathcal' | 'mathfrak' | 'mathbb' | 'mathsf' | 'mathtt';

const letterlikeSymbols = new Map<string, { base: string; command: MathFontCommand }>([
  ...Array.from('ℂℍℕℙℚℝℤ', (scalar, index) => [scalar, { base: 'CHNPQRZ'[index]!, command: 'mathbb' }] as const),
  ...Array.from('ℬℰℱℋℐℒℳℛ', (scalar, index) => [scalar, { base: 'BEFHILMR'[index]!, command: 'mathcal' }] as const),
]);
const mathEscapes = new Map(Object.entries({
  '\\': '\\backslash{}', '{': '\\{', '}': '\\}', '#': '\\#', '$': '\\$', '%': '\\%', '&': '\\&', '_': '\\_', '^': '\\hat{}', '~': '\\sim ',
}));
const textEscapes = new Map([...mathEscapes, ['\\', '\\textbackslash{}'], ['^', '\\textasciicircum{}'], ['~', '\\textasciitilde{}']]);

export function escapeLatexText(value: string): string {
  return value.replace(/[\\{}#$%&_^~]/g, scalar => textEscapes.get(scalar)!);
}

export function isUnsupportedLatexScalar(scalar: string): boolean {
  return /[\p{Cc}\p{Cs}]/u.test(scalar) && scalar !== '\n' && scalar !== '\r' && scalar !== '\t';
}

const latinFontBases = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz';
const greekFontBases = 'ΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡϴΣΤΥΦΧΨΩ∇αβγδεζηθικλμνξοπρςστυφχψω∂ϵϑϰϕϱϖ';
const digitFontBases = '0123456789';
const mathStyles: readonly (readonly [first: number, bases: string, commands: readonly MathFontCommand[]])[] = [
  [0x1d400, latinFontBases, ['mathbf']],
  [0x1d434, latinFontBases, []],
  [0x1d468, latinFontBases, ['boldsymbol']],
  [0x1d49c, latinFontBases, ['mathcal']],
  [0x1d4d0, latinFontBases, ['boldsymbol', 'mathcal']],
  [0x1d504, latinFontBases, ['mathfrak']],
  [0x1d538, latinFontBases, ['mathbb']],
  [0x1d56c, latinFontBases, ['boldsymbol', 'mathfrak']],
  [0x1d5a0, latinFontBases, ['mathsf']],
  [0x1d5d4, latinFontBases, ['boldsymbol', 'mathsf']],
  [0x1d608, latinFontBases, ['mathsf']],
  [0x1d63c, latinFontBases, ['boldsymbol', 'mathsf']],
  [0x1d670, latinFontBases, ['mathtt']],
  [0x1d6a4, 'ıȷ', []],
  [0x1d6a8, greekFontBases, ['mathbf']],
  [0x1d6e2, greekFontBases, []],
  [0x1d71c, greekFontBases, ['boldsymbol']],
  [0x1d756, greekFontBases, ['boldsymbol', 'mathsf']],
  [0x1d790, greekFontBases, ['boldsymbol', 'mathsf']],
  [0x1d7ca, 'Ϝϝ', ['mathbf']],
  [0x1d7ce, digitFontBases, ['mathbf']],
  [0x1d7d8, digitFontBases, ['mathbb']],
  [0x1d7e2, digitFontBases, ['mathsf']],
  [0x1d7ec, digitFontBases, ['boldsymbol', 'mathsf']],
  [0x1d7f6, digitFontBases, ['mathtt']],
];

export function wrapMathFont(value: string, commands: readonly MathFontCommand[], enclosing: readonly MathFontCommand[] = []): string {
  let shared = Math.min(commands.length, enclosing.length);
  while (shared && !commands.slice(0, shared).every((command, index) => command === enclosing[enclosing.length - shared + index])) shared--;
  return commands.slice(shared).reduceRight((body, command) => `\\${command}{${body}}`, value);
}

function styledMathScalar(scalar: string, code: number, enclosing: readonly MathFontCommand[]): string | undefined {
  const letterlike = letterlikeSymbols.get(scalar);
  if (letterlike) return wrapMathFont(letterlike.base, [letterlike.command], enclosing);
  if (scalar === 'ℎ') return 'h';
  if (code >= 0x27cb && code <= 0x27cd && code !== 0x27cc || code >= 0x27e6 && code <= 0x27ef) {
    return wrapMathFont(scalar, ['mathbf'], enclosing);
  }
  if (code < 0x1d400 || code > 0x1d7ff || !/\p{Assigned}/u.test(scalar)) return undefined;
  const style = mathStyles.find(([first, bases]) => code >= first && code < first + bases.length);
  return style && wrapMathFont(latexText(style[1][code - style[0]]!), style[2], enclosing);
}

function isTextLetter(scalar: string): boolean {
  return /\p{L}/u.test(scalar) && scalar !== '\u0374'
    && (!/\p{Script=Greek}/u.test(scalar) || /[ᵝᵟᵡᶿΩ]/u.test(scalar));
}

export function latexText(value: string, enclosing: readonly MathFontCommand[] = []): string {
  const result: string[] = [];
  let prose = '';
  for (const scalar of value) {
    const code = scalar.codePointAt(0)!;
    const symbol = latexSymbolCommand(scalar);
    const styled = styledMathScalar(scalar, code, enclosing);
    const isPua = isPuaCode(code);
    const projected = isPua ? `\\text{${symbolMarker(code)}}`
      : isUnsupportedLatexScalar(scalar) ? `\\text{[OMML unresolved ${symbolMarker(code).slice(1, -1)}]}`
      : symbol ? `\\${symbol}{}` : styled;
    if (projected === undefined && code > 127 && isTextLetter(scalar)) {
      prose += scalar;
      continue;
    }
    if (prose) {
      result.push(`\\text{${escapeLatexText(prose)}}`);
      prose = '';
    }
    result.push(projected ?? (scalar === '−' ? '-' : mathEscapes.get(scalar) ?? (whiteSpace.test(scalar) ? '\\ ' : scalar)));
  }
  if (prose) result.push(`\\text{${escapeLatexText(prose)}}`);
  return result.join('');
}

function isScriptAtom(text: string): boolean {
  return text.length === 1 && /^[A-Za-z0-9]/.test(text);
}

export function hasDefaultUprightGlyphs(text: string): boolean {
  for (const glyph of text) {
    if (/^[0-9+\-−*/=<>()[\]|.,:;!?…⋯⋮⋱∞ \t\r\n]$/u.test(glyph)) continue;
    const command = mathSymbols.get(glyph);
    if (!command || !infixSymbols.has(command)) return false;
  }
  return text.length > 0;
}

export function scriptBase(text: string): string {
  return isScriptAtom(text) ? text : `{${text}}`;
}

export function rootIndex(text: string): string {
  return `[${scriptBase(text)}]`;
}

export function mathFence(left: string, body: string, right: string): string {
  function separator(delimiter: string): string {
    return delimiter.startsWith('\\') && /\p{L}$/u.test(delimiter) ? ' ' : '';
  }
  return `\\left${left}${separator(left)}${body}\\right${right}${separator(right)}`;
}

const largeOperators = new Set('sum prod coprod int iint iiint oint bigcup bigcap bigvee bigwedge bigoplus bigotimes'.split(' '));
const arrowSynonyms = 'rightarrow longrightarrow longleftarrow longleftrightarrow Longrightarrow Longleftarrow Longleftrightarrow'.split(' ');
const symbolTerminators = new Set([
  ...MATH_FUNCTIONS, ...[...mathSymbols.values()].filter(command => !largeOperators.has(command)), ...arrowSynonyms, 'll', 'gg',
]);
const infixSymbols = new Set('leq geq neq approx cong equiv propto in notin ni subset supset subseteq supseteq cup cap wedge vee oplus otimes perp parallel mid to leftarrow leftrightarrow Rightarrow Leftarrow Leftrightarrow mapsto times cdot pm mp div ast ll gg rightarrow longrightarrow longleftarrow longleftrightarrow Longrightarrow Longleftarrow Longleftrightarrow'.split(' '));
const spacedOperators = new Set([...infixSymbols, 'exists', 'forall']);
const unaryScriptAtoms = new Set('mathrm mathbf mathit mathbb mathcal mathfrak mathtt mathsf boldsymbol text overline underline widehat widetilde hat tilde dot ddot dddot ddddot vec overrightarrow overleftarrow overleftrightarrow underrightarrow underleftarrow underleftrightarrow'.split(' '));
const mathArguments = new Set('frac genfrac sqrt overset underset overline underline overbrace underbrace widehat widetilde hat tilde dot ddot dddot ddddot vec overrightarrow overleftarrow overleftrightarrow underrightarrow underleftarrow underleftrightarrow boxed phantom mathbf mathit mathbb mathcal mathfrak mathtt mathsf boldsymbol'.split(' '));
const opaqueArgumentCommands = new Set(['begin', 'end', 'text', 'operatorname', 'mspace', 'hspace']);
const knownCommands = new Set([...symbolTerminators, ...mathArguments, ...largeOperators, ...'text mathrm operatorname begin end left right middle limits nolimits prime frown leftharpoonup rightharpoonup rightleftarrows leftrightarrows rightleftharpoons leftrightharpoons lvert rvert Vert langle rangle lfloor rfloor lceil rceil lbrack rbrack quad qquad mspace hspace not backslash textbackslash textasciicircum textasciitilde sim'.split(' ')]);
const mathEnvironments = new Set('matrix gathered aligned alignedat array split cases pmatrix bmatrix Bmatrix vmatrix Vmatrix smallmatrix equation equation* eqnarray eqnarray* align align* gather gather* multline multline*'.split(' '));
const forbiddenCommands = new Set(['verb', 'def', 'newcommand', 'catcode', 'csname']);
const safeTextEscapes = new Set(['\\{', '\\}', '\\_', '\\%', '\\&', '\\#', '\\$']);
const marker = /\[(?:(?:OMML|MTEF|AxMath|AXMATH|EQ|unresolved)(?![\p{L}\p{N}_])|未解码)/u;
const whiteSpace = /[\p{White_Space}\u001c-\u001f]/u;
const onlySpace = /^[\p{White_Space}\u001c-\u001f]*$/u;
const asciiLetter = /^[A-Za-z]/;

type Token = { kind: 'group'; text: string; children: Token[] } | { kind: 'command' | 'escape' | 'raw'; text: string };
type Changes = Partial<Record<'merge-text' | 'merge-mathrm' | 'merge-mathbf' | 'merge-boldsymbol' | 'collapse-spacing' | 'replace-infix-terminator' | 'remove-symbol-terminator' | 'remove-single-script-braces' | 'unwrap-script-base', number>>;
type SkipReason = 'text-budget' | 'nesting-budget' | 'token-budget' | 'unbalanced-braces' | 'unsupported-comment'
  | 'unsupported-environment' | 'unfinished-escape' | 'unsupported-lexical-command' | 'unknown-command';

export interface LatexReadability {
  version: typeof LATEX_READABILITY_VERSION;
  inputSha256: string;
  changes: Changes;
  status: 'applied' | 'unchanged' | 'skipped';
  reason?: SkipReason;
}

class LatexLexicalError extends Error {
  constructor(readonly reason: SkipReason) { super(reason); }
}

function previousNonspace(tokens: readonly Token[], index: number): Token | undefined {
  while (--index >= 0) {
    const token = tokens[index]!;
    if (token.kind !== 'raw' || !onlySpace.test(token.text)) return token;
  }
  return undefined;
}

function tokenize(text: string): Token[] {
  let position = 0, count = 0;
  function sequence(depth: number): Token[] {
    if (depth > 128) throw new LatexLexicalError('nesting-budget');
    const result: Token[] = [];
    while (position < text.length) {
      const start = position, scalar = text[position]!;
      if (scalar === '}') {
        if (!depth) throw new LatexLexicalError('unbalanced-braces');
        position++;
        return result;
      }
      if (scalar === '%') throw new LatexLexicalError('unsupported-comment');
      if (scalar === '{') {
        position++;
        const children = sequence(depth + 1);
        const previous = previousNonspace(result, result.length);
        if (previous?.kind === 'command' && (previous.text === 'begin' || previous.text === 'end')
          && !mathEnvironments.has(text.slice(start + 1, position - 1))) throw new LatexLexicalError('unsupported-environment');
        result.push({ kind: 'group', text: text.slice(start, position), children });
      } else if (scalar === '\\') {
        position++;
        if (position === text.length) throw new LatexLexicalError('unfinished-escape');
        if (asciiLetter.test(text[position]!)) {
          while (position < text.length && asciiLetter.test(text[position]!)) position++;
          const name = text.slice(start + 1, position);
          if (forbiddenCommands.has(name)) throw new LatexLexicalError('unsupported-lexical-command');
          if (!knownCommands.has(name)) throw new LatexLexicalError('unknown-command');
          result.push({ kind: 'command', text: name });
        } else {
          position += text.codePointAt(position)! > 0xffff ? 2 : 1;
          result.push({ kind: 'escape', text: text.slice(start, position) });
        }
      } else {
        while (position < text.length && !'{}\\%'.includes(text[position]!)) position++;
        result.push({ kind: 'raw', text: text.slice(start, position) });
      }
      if (++count > 100_000) throw new LatexLexicalError('token-budget');
    }
    if (depth) throw new LatexLexicalError('unbalanced-braces');
    return result;
  }
  return sequence(0);
}

function literalGroup(group: Extract<Token, { kind: 'group' }>, style: string): boolean {
  if (!group.children.length || marker.test(group.text)) return false;
  if (style === 'mathrm' || style === 'mathbf' || style === 'boldsymbol') {
    return group.children.every(token => token.kind === 'raw' && /^[\p{L}\p{N}]+$/u.test(token.text));
  }
  return group.children.every(token => token.kind === 'raw' && !/[$_^&]/.test(token.text)
    || token.kind === 'escape' && safeTextEscapes.has(token.text));
}

function scriptAtom(group: Extract<Token, { kind: 'group' }>): { atom: string; depth: number } | undefined {
  let depth = 1;
  while (group.children.length === 1 && group.children[0]?.kind === 'group') {
    group = group.children[0];
    depth++;
  }
  const atom = group.text.slice(1, -1);
  return isScriptAtom(atom) ? { atom, depth } : undefined;
}

function scripted(tokens: readonly Token[], index: number): boolean {
  for (let at = index; at < tokens.length; at++) {
    const token = tokens[at]!;
    if (token.kind === 'raw' && onlySpace.test(token.text) || token.kind === 'command' && /^(?:no)?limits$/.test(token.text)) continue;
    return token.kind === 'raw' && /^[\p{White_Space}\u001c-\u001f]*[_^']/u.test(token.text);
  }
  return false;
}

function opaqueArgument(tokens: readonly Token[], index: number): boolean {
  let previous = previousNonspace(tokens, index);
  if (previous?.kind === 'raw' && /^[\p{White_Space}\u001c-\u001f]*\*[\p{White_Space}\u001c-\u001f]*$/u.test(previous.text)
    && index >= 2) previous = previousNonspace(tokens, index - 1);
  return previous?.kind === 'command' && opaqueArgumentCommands.has(previous.text);
}

function commandArgumentCount(name: string): number {
  if (name === 'genfrac') return 6;
  if (name === 'frac' || name === 'overset' || name === 'underset') return 2;
  if (mathArguments.has(name) || opaqueArgumentCommands.has(name)) return 1;
  return 0;
}

function isUnwrappableScriptBase(renderedInner: string): boolean {
  let inner: Token[];
  try {
    inner = tokenize(renderedInner);
  } catch {
    return false;
  }
  const nonspace = inner.filter(t => !(t.kind === 'raw' && onlySpace.test(t.text)));
  if (nonspace.length === 1 && nonspace[0]!.kind === 'command') {
    const name = nonspace[0]!.text;
    return symbolTerminators.has(name) || largeOperators.has(name);
  }
  if (nonspace.length === 2 && nonspace[0]!.kind === 'command' && nonspace[1]!.kind === 'group') {
    return unaryScriptAtoms.has(nonspace[0]!.text);
  }
  return false;
}

function renderTokens(tokens: readonly Token[], simplifyScripts: boolean, changes: Changes): string {
  const result: string[] = [];
  const record = (key: keyof Changes, count = 1) => { if (count) changes[key] = (changes[key] ?? 0) + count; };
  let index = 0;
  let pendingArgs = 0;
  while (index < tokens.length) {
    const token = tokens[index]!, next = tokens[index + 1];
    if (token.kind === 'escape' && token.text === '\\ ') {
      let end = index + 1;
      while (end < tokens.length && tokens[end]!.kind === 'escape' && tokens[end]!.text === '\\ ') end++;
      if (end - index >= 4 && !scripted(tokens, end)) {
        result.push('\\quad ');
        record('collapse-spacing', end - index - 1);
        pendingArgs = 0;
        index = end;
        continue;
      }
    }
    if (token.kind === 'command' && next?.kind === 'group') {
      if (token.text === 'text' || token.text === 'mathrm' || token.text === 'mathbf' || token.text === 'boldsymbol') {
        const style = token.text, group = next, [inner, terminator] = group.children;
        let body = group.text.slice(1, -1), end = index + 2;
        if ((style === 'mathrm' || style === 'mathbf' || style === 'boldsymbol')
          && group.children.length === 2 && inner?.kind === 'command' && symbolTerminators.has(inner.text)
          && terminator?.kind === 'group' && !terminator.children.length) {
          body = `\\${inner.text}`;
          record('remove-symbol-terminator');
        } else if (literalGroup(group, style) && !scripted(tokens, end)) {
          for (;;) {
            const further = tokens[end], argument = tokens[end + 1];
            if (further?.kind !== 'command' || further.text !== style || argument?.kind !== 'group'
              || !literalGroup(argument, style) || scripted(tokens, end + 2)) break;
            body += argument.text.slice(1, -1);
            end += 2;
            record(`merge-${style}`);
          }
        } else if (style !== 'text') {
          body = renderTokens(group.children, simplifyScripts, changes);
        }
        result.push(`\\${style}{${body}}`);
        pendingArgs = 0;
        index = end;
        continue;
      }
      if (symbolTerminators.has(token.text) && !next.children.length && !scripted(tokens, index + 2)) {
        const following = tokens[index + 2];
        const plain = following?.kind === 'raw' ? following.text : '';
        const separator = spacedOperators.has(token.text) && asciiLetter.test(plain);
        if (separator || !/^[A-Za-z\u0080-\u{10ffff}]/u.test(plain)) {
          result.push(`\\${token.text}${separator ? ' ' : ''}`);
          record(separator ? 'replace-infix-terminator' : 'remove-symbol-terminator');
          pendingArgs = 0;
          index += 2;
          continue;
        }
      }
    }
    if (token.kind === 'group') {
      const consumedArg = pendingArgs > 0;
      if (consumedArg) pendingArgs--;
      const previous = tokens[index - 1];
      const afterScriptOp = previous?.kind === 'raw' && /[_^][\p{White_Space}\u001c-\u001f]*$/u.test(previous.text);
      const script = simplifyScripts && afterScriptOp ? scriptAtom(token) : undefined;
      if (script) {
        const adjacent = next?.kind === 'raw' && /^(?:[A-Za-z0-9\u0080-\u{10ffff}]|\.[0-9])/u.test(next.text);
        result.push(adjacent ? `{${script.atom}}` : script.atom);
        record('remove-single-script-braces', script.depth - Number(adjacent));
      } else if (opaqueArgument(tokens, index)) {
        result.push(token.text);
      } else {
        const rendered = renderTokens(token.children, simplifyScripts, changes);
        const canUnwrapBase = simplifyScripts && !consumedArg && !afterScriptOp && scripted(tokens, index + 1)
          && isUnwrappableScriptBase(rendered);
        if (canUnwrapBase) {
          result.push(rendered);
          record('unwrap-script-base');
        } else {
          result.push(`{${rendered}}`);
        }
      }
    } else {
      if (token.kind === 'command') {
        pendingArgs = commandArgumentCount(token.text);
      } else if (token.kind === 'raw' && !onlySpace.test(token.text)) {
        const optional = /^[\p{White_Space}\u001c-\u001f]*(?:\*|\[[^\]]*\])[\p{White_Space}\u001c-\u001f]*$/u.test(token.text);
        if (!optional) pendingArgs = 0;
      } else if (token.kind === 'escape') {
        pendingArgs = 0;
      }
      result.push(token.kind === 'command' ? `\\${token.text}` : token.text);
    }
    index++;
  }
  return result.join('');
}

function exceedsScalarBudget(text: string, limit: number): boolean {
  if (text.length <= limit) return false;
  if (text.length > limit * 2) return true;
  let count = 0;
  for (const _scalar of text) if (++count > limit) return true;
  return false;
}

export function normalizeLatex(text: string): { text: string; provenance: LatexReadability } {
  const provenance: LatexReadability = {
    version: LATEX_READABILITY_VERSION, inputSha256: createHash('sha256').update(text).digest('hex'), changes: {}, status: 'skipped',
  };
  try {
    if (exceedsScalarBudget(text, 1_000_000)) throw new LatexLexicalError('text-budget');
    const simplifyScripts = !/\\begin[\p{White_Space}\u001c-\u001f]*\{(?:array|alignedat)\}/u.test(text);
    const output = renderTokens(tokenize(text), simplifyScripts, provenance.changes);
    provenance.status = output === text ? 'unchanged' : 'applied';
    return { text: output, provenance };
  } catch (error) {
    if (!(error instanceof LatexLexicalError)) throw error;
    provenance.reason = error.reason;
    return { text, provenance };
  }
}
