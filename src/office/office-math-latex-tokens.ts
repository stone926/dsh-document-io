import { MATH_GAP_LABEL } from './office-math-gaps.js';

export const MATH_FUNCTIONS: ReadonlySet<string> = new Set(
  'sin cos tan cot sec csc sinh cosh tanh coth arcsin arccos arctan log ln exp lim limsup liminf max min sup inf det gcd ker dim arg deg hom Pr'.split(' '),
);

export const LARGE_OPERATORS: ReadonlySet<string> = new Set(
  'sum prod coprod int iint iiint oint bigcup bigcap bigvee bigwedge bigoplus bigotimes'.split(' '),
);

const ARROW_SYNONYMS = 'rightarrow longrightarrow longleftarrow longleftrightarrow Longrightarrow Longleftarrow Longleftrightarrow'.split(' ');

export const INFIX_SYMBOLS: ReadonlySet<string> = new Set(
  'leq geq neq approx cong equiv propto in notin ni subset supset subseteq supseteq cup cap wedge vee oplus otimes perp parallel mid to leftarrow leftrightarrow Rightarrow Leftarrow Leftrightarrow mapsto times cdot pm mp div ast ll gg rightarrow longrightarrow longleftarrow longleftrightarrow Longrightarrow Longleftarrow Longleftrightarrow'.split(' '),
);

export const SPACED_OPERATORS: ReadonlySet<string> = new Set([...INFIX_SYMBOLS, 'exists', 'forall']);

export const UNARY_SCRIPT_ATOMS: ReadonlySet<string> = new Set(
  'mathrm mathbf mathit mathbb mathcal mathfrak mathtt mathsf boldsymbol text overline underline widehat widetilde hat tilde dot ddot dddot ddddot vec overrightarrow overleftarrow overleftrightarrow underrightarrow underleftarrow underleftrightarrow'.split(' '),
);

export const MATH_ARGUMENTS: ReadonlySet<string> = new Set(
  'frac genfrac sqrt overset underset overline underline overbrace underbrace widehat widetilde hat tilde dot ddot dddot ddddot vec overrightarrow overleftarrow overleftrightarrow underrightarrow underleftarrow underleftrightarrow boxed phantom mathrm mathbf mathit mathbb mathcal mathfrak mathtt mathsf boldsymbol'.split(' '),
);

export const OPAQUE_ARGUMENT_COMMANDS: ReadonlySet<string> = new Set(['begin', 'end', 'text', 'operatorname', 'mspace', 'hspace']);

export const MATH_ENVIRONMENTS: ReadonlySet<string> = new Set(
  'matrix gathered aligned alignedat array split cases pmatrix bmatrix Bmatrix vmatrix Vmatrix smallmatrix equation equation* eqnarray eqnarray* align align* gather gather* multline multline*'.split(' '),
);

const FORBIDDEN_COMMANDS: ReadonlySet<string> = new Set(['verb', 'def', 'newcommand', 'catcode', 'csname']);

export const SAFE_TEXT_ESCAPES: ReadonlySet<string> = new Set(['\\{', '\\}', '\\_', '\\%', '\\&', '\\#', '\\$']);

export const WHITE_SPACE = /[\p{White_Space}\u001c-\u001f]/u;
export const ONLY_SPACE = /^[\p{White_Space}\u001c-\u001f]*$/u;
export const ASCII_LETTER = /^[A-Za-z]/;
export const WORD_CONT_START = /^[A-Za-z\u0080-\u{10ffff}]/u;

const DIAGNOSTIC_MARKER = /\[(?:(?:OMML|MTEF|AxMath|AXMATH|EQ|unresolved)(?![\p{L}\p{N}_])|U\+[0-9A-F]{4,6}\]|symbol\]|未解码)/u;

export const EXTRA_KNOWN_COMMANDS: readonly string[] =
  'text mathrm operatorname begin end left right middle limits nolimits prime frown leftharpoonup rightharpoonup rightleftarrows leftrightarrows rightleftharpoons leftrightharpoons lvert rvert Vert langle rangle lfloor rfloor lceil rceil lbrack rbrack quad qquad mspace hspace not backslash textbackslash textasciicircum textasciitilde sim'.split(' ');

export type Token =
  | { kind: 'group'; text: string; children: Token[] }
  | { kind: 'command'; text: string }
  | { kind: 'escape'; text: string }
  | { kind: 'raw'; text: string };

export type GroupToken = Extract<Token, { kind: 'group' }>;
export type RawToken = Extract<Token, { kind: 'raw' }>;

export type SkipReason =
  | 'text-budget'
  | 'nesting-budget'
  | 'token-budget'
  | 'unbalanced-braces'
  | 'unsupported-comment'
  | 'unsupported-environment'
  | 'unfinished-escape'
  | 'unsupported-lexical-command'
  | 'unknown-command';

export class LatexLexicalError extends Error {
  constructor(readonly reason: SkipReason) { super(reason); }
}

export function isScriptAtom(text: string): boolean {
  return text.length === 1 && /^[A-Za-z0-9]/.test(text);
}

export function serializeTokens(tokens: readonly Token[]): string {
  return tokens.map(token => token.kind === 'command' ? `\\${token.text}` : token.text).join('');
}

export function makeGroup(children: Token[]): GroupToken {
  return { kind: 'group', text: `{${serializeTokens(children)}}`, children };
}

export function coalesceRaw(tokens: readonly Token[]): Token[] {
  const result: Token[] = [];
  for (const token of tokens) {
    if (token.kind === 'raw') {
      if (!token.text) continue;
      const previous = result.at(-1);
      if (previous?.kind === 'raw') {
        result[result.length - 1] = { kind: 'raw', text: previous.text + token.text };
      } else {
        result.push(token);
      }
    } else {
      result.push(token);
    }
  }
  return result;
}

export function previousNonspace(tokens: readonly Token[], index: number): Token | undefined {
  while (--index >= 0) {
    const token = tokens[index]!;
    if (token.kind !== 'raw' || !ONLY_SPACE.test(token.text)) return token;
  }
  return undefined;
}

export function nextNonspace(tokens: readonly Token[], index: number): Token | undefined {
  for (let at = index; at < tokens.length; at++) {
    const token = tokens[at]!;
    if (token.kind !== 'raw' || !ONLY_SPACE.test(token.text)) return token;
  }
  return undefined;
}

export function isDiagnosticTextGroup(group: GroupToken): boolean {
  return MATH_GAP_LABEL.test(group.text) || DIAGNOSTIC_MARKER.test(group.text);
}

export function literalGroup(group: GroupToken, style: string): boolean {
  if (!group.children.length || isDiagnosticTextGroup(group)) return false;
  if (style === 'mathrm' || style === 'mathbf' || style === 'boldsymbol') {
    return group.children.every(token => token.kind === 'raw' && /^[\p{L}\p{N}]+$/u.test(token.text));
  }
  return group.children.every(token => token.kind === 'raw' && !/[$_^&]/.test(token.text)
    || token.kind === 'escape' && SAFE_TEXT_ESCAPES.has(token.text));
}

export function scriptAtom(group: GroupToken): { atom: string; depth: number } | undefined {
  let depth = 1;
  while (group.children.length === 1 && group.children[0]?.kind === 'group') {
    group = group.children[0];
    depth++;
  }
  const atom = group.text.slice(1, -1);
  return isScriptAtom(atom) ? { atom, depth } : undefined;
}

export function scripted(tokens: readonly Token[], index: number): boolean {
  for (let at = index; at < tokens.length; at++) {
    const token = tokens[at]!;
    if (token.kind === 'raw' && ONLY_SPACE.test(token.text) || token.kind === 'command' && /^(?:no)?limits$/.test(token.text)) continue;
    return token.kind === 'raw' && /^[\p{White_Space}\u001c-\u001f]*[_^']/u.test(token.text);
  }
  return false;
}

export function opaqueArgument(tokens: readonly Token[], index: number): boolean {
  let previous = previousNonspace(tokens, index);
  if (previous?.kind === 'raw' && /^[\p{White_Space}\u001c-\u001f]*\*[\p{White_Space}\u001c-\u001f]*$/u.test(previous.text)
    && index >= 2) previous = previousNonspace(tokens, index - 1);
  return previous?.kind === 'command' && OPAQUE_ARGUMENT_COMMANDS.has(previous.text);
}

export function commandArgumentCount(name: string): number {
  if (name === 'genfrac') return 6;
  if (name === 'frac' || name === 'overset' || name === 'underset') return 2;
  if (MATH_ARGUMENTS.has(name) || OPAQUE_ARGUMENT_COMMANDS.has(name)) return 1;
  return 0;
}

export function buildSymbolTerminators(symbolValues: Iterable<string>): ReadonlySet<string> {
  return new Set([
    ...MATH_FUNCTIONS,
    ...[...symbolValues].filter(command => !LARGE_OPERATORS.has(command)),
    ...ARROW_SYNONYMS,
    'centerdot',
    'll',
    'gg',
  ]);
}

export function buildKnownCommands(symbolTerminators: ReadonlySet<string>): ReadonlySet<string> {
  return new Set([...symbolTerminators, ...MATH_ARGUMENTS, ...LARGE_OPERATORS, ...EXTRA_KNOWN_COMMANDS]);
}

export function exceedsScalarBudget(text: string, limit: number): boolean {
  if (text.length <= limit) return false;
  if (text.length > limit * 2) return true;
  let count = 0;
  for (const _scalar of text) if (++count > limit) return true;
  return false;
}

export function tokenize(text: string, knownCommands: ReadonlySet<string>): Token[] {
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
          && !MATH_ENVIRONMENTS.has(text.slice(start + 1, position - 1))) throw new LatexLexicalError('unsupported-environment');
        result.push({ kind: 'group', text: text.slice(start, position), children });
      } else if (scalar === '\\') {
        position++;
        if (position === text.length) throw new LatexLexicalError('unfinished-escape');
        if (ASCII_LETTER.test(text[position]!)) {
          while (position < text.length && ASCII_LETTER.test(text[position]!)) position++;
          const name = text.slice(start + 1, position);
          if (FORBIDDEN_COMMANDS.has(name)) throw new LatexLexicalError('unsupported-lexical-command');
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
