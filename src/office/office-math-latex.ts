import { isPuaCode, UNKNOWN_SYMBOL } from '../font/symbol-maps.js';
import { normalizeLatexWithTables } from './office-math-latex-normalize.js';
import type { LatexReadability } from './office-math-latex-normalize.js';
import { buildKnownCommands, buildSymbolTerminators, isScriptAtom, MATH_FUNCTIONS, tokenize, WHITE_SPACE } from './office-math-latex-tokens.js';

export { MATH_FUNCTIONS } from './office-math-latex-tokens.js';
export type { LatexReadability } from './office-math-latex-normalize.js';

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

const greekMathSymbols: ReadonlySet<string> = new Set(
  Array.from('αβγδεζηθικλμνξπρστυφχψωΓΔΘΛΞΠΣΥΦΧΨΩϵϑϰϕϖϱς'),
);

const asciiMathOperators = new Map<string, string>([
  ['−', '-'], ['＋', '+'], ['－', '-'], ['＝', '='], ['＜', '<'], ['＞', '>'],
]);

const symbolTerminators = buildSymbolTerminators(mathSymbols.values());
const knownCommands = buildKnownCommands(symbolTerminators);

export function formulaTokens(text: string) { return tokenize(text, knownCommands); }

export function latexSymbolCommand(scalar: string): string | undefined {
  return mathSymbols.get(scalar);
}

const NARY = new Map([
  ...Array.from('∑∏∐∫∬∭∮⋃⋂⋁⋀⨁⨂', glyph => [glyph, latexSymbolCommand(glyph)!] as const),
  ['∪', 'bigcup'], ['∩', 'bigcap'], ['∧', 'bigwedge'], ['∨', 'bigvee'],
]);
export function naryCommand(glyph: string) { return NARY.get(glyph); }

export type MathFontCommand = 'mathbf' | 'boldsymbol' | 'mathcal' | 'mathfrak' | 'mathbb' | 'mathsf' | 'mathtt';

export interface LatexTextOptions {
  enclosing?: readonly MathFontCommand[];
  upright?: boolean;
}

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

function isUprightMathLetter(scalar: string): boolean {
  return /^[A-Za-z]$/.test(scalar)
    || greekMathSymbols.has(scalar)
    || /\p{L}/u.test(scalar) && /\p{Script=Greek}/u.test(scalar) && !/[ᵝᵟᵡᶿΩ\u0374]/u.test(scalar);
}

export function latexText(value: string, { enclosing = [], upright = false }: LatexTextOptions = {}): string {
  const result: string[] = [];
  let prose = '';
  let uprightRun = '';
  const flushProse = () => {
    if (!prose) return;
    result.push(`\\text{${escapeLatexText(prose)}}`);
    prose = '';
  };
  const flushUpright = () => {
    if (!uprightRun) return;
    result.push(`\\mathrm{${uprightRun}}`);
    uprightRun = '';
  };
  for (const scalar of value) {
    const code = scalar.codePointAt(0)!;
    const symbol = latexSymbolCommand(scalar);
    const styled = styledMathScalar(scalar, code, enclosing);
    const isPua = isPuaCode(code);
    const projected = isPua || isUnsupportedLatexScalar(scalar) ? `\\text{${UNKNOWN_SYMBOL}}`
      : symbol ? `\\${symbol}{}` : styled;
    if (projected === undefined && code > 127 && isTextLetter(scalar)) {
      flushUpright();
      prose += scalar;
      continue;
    }
    flushProse();
    if (upright && styled === undefined && !isPua && !isUnsupportedLatexScalar(scalar)
      && isUprightMathLetter(scalar)) {
      uprightRun += projected ?? scalar;
      continue;
    }
    flushUpright();
    result.push(projected ?? asciiMathOperators.get(scalar) ?? mathEscapes.get(scalar) ?? (WHITE_SPACE.test(scalar) ? '\\ ' : scalar));
  }
  flushProse();
  flushUpright();
  return result.join('');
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

export function normalizeLatex(text: string): { text: string; provenance: LatexReadability } {
  return normalizeLatexWithTables(text, symbolTerminators, knownCommands);
}
