import { createHash } from 'node:crypto';
import {
  ASCII_LETTER, coalesceRaw, commandArgumentCount, exceedsScalarBudget, INFIX_SYMBOLS, isDiagnosticTextGroup,
  isScriptAtom, LARGE_OPERATORS, LatexLexicalError, literalGroup, makeGroup, MATH_FUNCTIONS, nextNonspace,
  ONLY_SPACE, opaqueArgument, previousNonspace, scriptAtom, scripted, SPACED_OPERATORS,
  tokenize, UNARY_SCRIPT_ATOMS, WORD_CONT_START,
} from './office-math-latex-tokens.js';
import type { GroupToken, RawToken, SkipReason, Token } from './office-math-latex-tokens.js';

export type ChangeKey =
  | 'merge-text'
  | 'merge-mathrm'
  | 'merge-mathbf'
  | 'merge-boldsymbol'
  | 'resolve-function-application'
  | 'unwrap-numeric-text'
  | 'collapse-spacing'
  | 'merge-mspace'
  | 'simplify-matrix-fence'
  | 'simplify-fence'
  | 'replace-infix-terminator'
  | 'remove-symbol-terminator'
  | 'remove-single-script-braces'
  | 'unwrap-script-base';

export type Changes = Partial<Record<ChangeKey, number>>;

export interface LatexReadability {
  inputSha256: string;
  changes: Changes;
  status: 'applied' | 'unchanged' | 'skipped';
  reason?: SkipReason;
}

const PURE_NUMERIC_TEXT = /^(?:[0-9]+(?:\.[0-9]+)*|\.[0-9]+|[0-9]+\.|\.)$/;
const MU_SPACE = /^(\d+(?:\.\d{1,2})?)mu$/;
const TALL_UNICODE_OPERATORS = /[∯∰∲∳]/u;
const STYLE_COMMANDS = new Set(['text', 'mathrm', 'mathbf', 'boldsymbol']);

const MATRIX_FENCE_ENVS = new Map<string, string>([
  ['(:)', 'pmatrix'],
  ['[:]', 'bmatrix'],
  ['\\{:\\}', 'Bmatrix'],
  ['|:|', 'vmatrix'],
  ['\\Vert:\\Vert', 'Vmatrix'],
  ['\\|:\\|', 'Vmatrix'],
]);

const OPEN_DELIMS = new Set(['(', '[', '\\{', '\\langle', '\\lfloor', '\\lceil', '\\lbrack']);
const CLOSE_DELIMS = new Set([')', ']', '\\}', '\\rangle', '\\rfloor', '\\rceil', '\\rbrack']);
const BAR_DELIMS = new Set(['|', '\\Vert', '\\|']);

const TALL_OR_ACCENT_COMMANDS = new Set([
  'frac', 'genfrac', 'dfrac', 'tfrac', 'binom', 'sqrt', 'begin', 'end',
  'overset', 'underset', 'overbrace', 'underbrace', 'boxed', 'middle',
  'left', 'right',
  ...LARGE_OPERATORS,
  'overline', 'underline', 'widehat', 'widetilde', 'hat', 'tilde',
  'dot', 'ddot', 'dddot', 'ddddot', 'vec',
  'overrightarrow', 'overleftarrow', 'overleftrightarrow',
  'underrightarrow', 'underleftarrow', 'underleftrightarrow',
]);

function recordChange(changes: Changes, key: ChangeKey, count = 1): void {
  if (count) changes[key] = (changes[key] ?? 0) + count;
}

function isAfterScriptOp(tokens: readonly Token[]): boolean {
  const previous = tokens.at(-1);
  return previous?.kind === 'raw' && /[_^][\p{White_Space}\u001c-\u001f]*$/u.test(previous.text);
}

function needsSpaceAfterCommand(next: Token | undefined): boolean {
  return next?.kind === 'raw' && WORD_CONT_START.test(next.text);
}

function pushCommandSafe(result: Token[], name: string, next: Token | undefined): void {
  result.push({ kind: 'command', text: name });
  if (needsSpaceAfterCommand(next)) result.push({ kind: 'raw', text: ' ' });
}

// Phase 1: Merge adjacent literal style groups while protecting diagnostic placeholders.
function mergeStyles(tokens: readonly Token[], symbolTerminators: ReadonlySet<string>, changes: Changes): Token[] {
  const result: Token[] = [];
  let index = 0;
  while (index < tokens.length) {
    const token = tokens[index]!, next = tokens[index + 1];
    if (token.kind === 'command' && STYLE_COMMANDS.has(token.text) && next?.kind === 'group') {
      const style = token.text as 'text' | 'mathrm' | 'mathbf' | 'boldsymbol';
      const [inner, terminator] = next.children;
      let end = index + 2;
      if (style !== 'text' && next.children.length === 2
        && inner?.kind === 'command' && symbolTerminators.has(inner.text)
        && terminator?.kind === 'group' && !terminator.children.length) {
        result.push(token, makeGroup([inner]));
        recordChange(changes, 'remove-symbol-terminator');
      } else if (literalGroup(next, style) && !scripted(tokens, end)) {
        const mergedChildren: Token[] = [...next.children];
        for (;;) {
          const further = tokens[end], argument = tokens[end + 1];
          if (further?.kind !== 'command' || further.text !== style || argument?.kind !== 'group'
            || !literalGroup(argument, style) || scripted(tokens, end + 2)) break;
          mergedChildren.push(...argument.children);
          end += 2;
          recordChange(changes, `merge-${style}`);
        }
        result.push(token, makeGroup(coalesceRaw(mergedChildren)));
      } else if (style !== 'text') {
        result.push(token, makeGroup(mergeStyles(next.children, symbolTerminators, changes)));
      } else {
        result.push(token, next);
      }
      index = end;
      continue;
    }
    if (token.kind === 'group' && !opaqueArgument(tokens, index)) {
      result.push(makeGroup(mergeStyles(token.children, symbolTerminators, changes)));
    } else {
      result.push(token);
    }
    index++;
  }
  return coalesceRaw(result);
}

// Phase 2: Resolve U+2061 function application and unwrap pure numeric/decimal \text{...}.
function asciiIdentifierGroup(group: GroupToken): string | undefined {
  if (!group.children.length || !group.children.every(child => child.kind === 'raw')) return undefined;
  const text = group.children.map(child => child.text).join('');
  return /^[A-Za-z]+$/.test(text) ? text : undefined;
}

function normalizeSemanticLiterals(tokens: readonly Token[], changes: Changes): Token[] {
  const result: Token[] = [];
  let index = 0;
  while (index < tokens.length) {
    const token = tokens[index]!, next = tokens[index + 1];
    if (token.kind === 'command' && token.text === 'mathrm' && next?.kind === 'group') {
      const name = asciiIdentifierGroup(next);
      const after = tokens[index + 2];
      if (name && after?.kind === 'raw' && after.text.startsWith('\u2061')) {
        const rest = after.text.slice(1);
        const cleanedRest = rest.replace(/\u2061/g, '');
        const extraApplied = rest.length - cleanedRest.length;
        const following: Token | undefined = cleanedRest ? { kind: 'raw', text: cleanedRest } : tokens[index + 3];
        recordChange(changes, 'resolve-function-application', 1 + extraApplied);
        if (MATH_FUNCTIONS.has(name)) {
          pushCommandSafe(result, name, following);
        } else if (name.length >= 2) {
          result.push({ kind: 'command', text: 'operatorname' }, makeGroup([{ kind: 'raw', text: name }]));
        } else {
          result.push(token, next);
        }
        if (cleanedRest) result.push({ kind: 'raw', text: cleanedRest });
        index += 3;
        continue;
      }
    }
    if (token.kind === 'command' && token.text === 'text' && next?.kind === 'group') {
      if (!isDiagnosticTextGroup(next) && next.children.length > 0 && next.children.every(child => child.kind === 'raw')) {
        const body = next.children.map(child => child.text).join('');
        const previous = previousNonspace(result, result.length);
        const afterDelimiterCommand = previous?.kind === 'command'
          && (previous.text === 'left' || previous.text === 'right' || previous.text === 'middle');
        if (PURE_NUMERIC_TEXT.test(body) && !afterDelimiterCommand) {
          const protectScope = (isAfterScriptOp(result) || scripted(tokens, index + 2)) && !isScriptAtom(body);
          result.push(protectScope ? makeGroup([{ kind: 'raw', text: body }]) : { kind: 'raw', text: body });
          recordChange(changes, 'unwrap-numeric-text');
          index += 2;
          continue;
        }
      }
      result.push(token, next);
      index += 2;
      continue;
    }
    if (token.kind === 'raw' && token.text.includes('\u2061')) {
      const cleaned = token.text.replace(/\u2061/g, '');
      recordChange(changes, 'resolve-function-application', token.text.length - cleaned.length);
      if (cleaned) {
        if (result.at(-1)?.kind === 'command' && WORD_CONT_START.test(cleaned)) result.push({ kind: 'raw', text: ' ' });
        result.push({ kind: 'raw', text: cleaned });
      }
      index++;
      continue;
    }
    if (token.kind === 'group' && !opaqueArgument(tokens, index)) {
      result.push(makeGroup(normalizeSemanticLiterals(token.children, changes)));
    } else {
      result.push(token);
    }
    index++;
  }
  return coalesceRaw(result);
}

// Phase 3: Collapse repeated \  and strictly width-equivalent consecutive \mspace{<n>mu}.
function parseMuMspace(tokens: readonly Token[], index: number): number | undefined {
  const command = tokens[index], argument = tokens[index + 1];
  if (command?.kind !== 'command' || command.text !== 'mspace' || argument?.kind !== 'group') return undefined;
  const match = MU_SPACE.exec(argument.text.slice(1, -1).trim());
  if (!match) return undefined;
  const value = Number(match[1]);
  const scaled = Math.round(value * 100);
  if (!Number.isFinite(value) || scaled <= 0 || scaled > 100_000_000 || Math.abs(value * 100 - scaled) > 1e-6) return undefined;
  return scaled;
}

function normalizeSpacing(tokens: readonly Token[], changes: Changes): Token[] {
  const result: Token[] = [];
  let index = 0;
  while (index < tokens.length) {
    const token = tokens[index]!;
    if (token.kind === 'escape' && token.text === '\\ ') {
      let end = index + 1;
      while (end < tokens.length && tokens[end]!.kind === 'escape' && tokens[end]!.text === '\\ ') end++;
      if (end - index >= 4 && !scripted(tokens, end)) {
        pushCommandSafe(result, 'quad', tokens[end]);
        recordChange(changes, 'collapse-spacing', end - index - 1);
        index = end;
        continue;
      }
    }
    const firstMu = parseMuMspace(tokens, index);
    if (firstMu !== undefined) {
      let totalMu100 = firstMu, count = 1, end = index + 2;
      while (end < tokens.length) {
        let probe = end;
        while (probe < tokens.length && tokens[probe]!.kind === 'raw' && ONLY_SPACE.test(tokens[probe]!.text)) probe++;
        const nextMu = parseMuMspace(tokens, probe);
        if (nextMu === undefined) break;
        totalMu100 += nextMu;
        count++;
        end = probe + 2;
      }
      if (!scripted(tokens, end)) {
        if (totalMu100 === 1800) {
          pushCommandSafe(result, 'quad', tokens[end]);
          recordChange(changes, 'merge-mspace', count);
          index = end;
          continue;
        }
        if (totalMu100 === 3600) {
          pushCommandSafe(result, 'qquad', tokens[end]);
          recordChange(changes, 'merge-mspace', count);
          index = end;
          continue;
        }
        if (count >= 2) {
          const muText = String(totalMu100 / 100);
          result.push({ kind: 'command', text: 'mspace' }, makeGroup([{ kind: 'raw', text: `${muText}mu` }]));
          recordChange(changes, 'merge-mspace', count - 1);
          index = end;
          continue;
        }
      }
      result.push(tokens[index]!, tokens[index + 1]!);
      index += 2;
      continue;
    }
    if (token.kind === 'group' && !opaqueArgument(tokens, index)) {
      result.push(makeGroup(normalizeSpacing(token.children, changes)));
    } else {
      result.push(token);
    }
    index++;
  }
  return coalesceRaw(result);
}

// Phase 4: Paired \left...\right fence and symmetric matrix simplification.
interface ParsedDelimiter {
  delim: string;
  delimToken: Token;
  isCommand: boolean;
  originalTokens: Token[];
  remainder?: RawToken;
  nextIndex: number;
}

interface FenceFrame {
  envDepth: number;
  open: ParsedDelimiter;
  openOriginal: Token[];
  body: Token[];
  beforeToken?: Token;
}

function readDelimiter(tokens: readonly Token[], startIndex: number): ParsedDelimiter | undefined {
  let at = startIndex;
  const originalTokens: Token[] = [];
  while (at < tokens.length && tokens[at]!.kind === 'raw' && ONLY_SPACE.test(tokens[at]!.text)) {
    originalTokens.push(tokens[at]!);
    at++;
  }
  const token = tokens[at];
  if (!token) return undefined;
  if (token.kind === 'command') {
    originalTokens.push(token);
    return { delim: `\\${token.text}`, delimToken: token, isCommand: true, originalTokens, nextIndex: at + 1 };
  }
  if (token.kind === 'escape') {
    if (token.text === '\\\\') return undefined;
    originalTokens.push(token);
    return { delim: token.text, delimToken: token, isCommand: false, originalTokens, nextIndex: at + 1 };
  }
  if (token.kind === 'raw') {
    const match = /^([\p{White_Space}\u001c-\u001f]*)([\s\S])/u.exec(token.text);
    if (!match) return undefined;
    const prefix = match[1]!, char = match[2]!;
    const consumedLen = prefix.length + char.length;
    const rest = token.text.slice(consumedLen);
    originalTokens.push({ kind: 'raw', text: prefix + char });
    return {
      delim: char,
      delimToken: { kind: 'raw', text: char },
      isCommand: false,
      originalTokens,
      ...(rest ? { remainder: { kind: 'raw' as const, text: rest } } : {}),
      nextIndex: at + 1,
    };
  }
  return undefined;
}

function matchSingleMatrix(body: readonly Token[]): Token[] | undefined {
  let start = 0, end = body.length - 1;
  while (start <= end && body[start]!.kind === 'raw' && ONLY_SPACE.test(body[start]!.text)) start++;
  while (end >= start && body[end]!.kind === 'raw' && ONLY_SPACE.test(body[end]!.text)) end--;
  if (end - start < 3) return undefined;
  const first = body[start]!, second = body[start + 1]!;
  if (first.kind !== 'command' || first.text !== 'begin' || second.kind !== 'group' || second.text !== '{matrix}') {
    return undefined;
  }
  let depth = 0;
  for (let at = start; at <= end; at++) {
    const tok = body[at]!, arg = body[at + 1];
    if (tok.kind === 'command' && tok.text === 'begin' && arg?.kind === 'group') {
      depth++;
      at++;
    } else if (tok.kind === 'command' && tok.text === 'end' && arg?.kind === 'group') {
      depth--;
      if (depth === 0) {
        if (at + 1 === end && arg.text === '{matrix}') {
          return body.slice(start, end + 1);
        }
        return undefined;
      }
      at++;
    }
  }
  return undefined;
}

function hasTallOrAccentContent(tokens: readonly Token[]): boolean {
  for (let at = 0; at < tokens.length; at++) {
    const token = tokens[at]!;
    if (token.kind === 'command' && TALL_OR_ACCENT_COMMANDS.has(token.text)) return true;
    if (token.kind === 'raw' && TALL_UNICODE_OPERATORS.test(token.text)) return true;
    if (token.kind === 'group' && !opaqueArgument(tokens, at) && hasTallOrAccentContent(token.children)) return true;
  }
  return false;
}

function hasTopLevelAlignment(tokens: readonly Token[]): boolean {
  for (const token of tokens) {
    if (token.kind === 'raw' && token.text.includes('&')) return true;
    if (token.kind === 'escape' && token.text === '\\\\') return true;
  }
  return false;
}

function containsBarSymbol(tokens: readonly Token[]): boolean {
  for (let at = 0; at < tokens.length; at++) {
    const token = tokens[at]!;
    if (token.kind === 'raw' && token.text.includes('|')) return true;
    if (token.kind === 'escape' && token.text === '\\|') return true;
    if (token.kind === 'command' && (token.text === 'Vert' || token.text === 'lvert' || token.text === 'rvert' || token.text === 'mid')) {
      return true;
    }
    if (token.kind === 'group' && !opaqueArgument(tokens, at) && containsBarSymbol(token.children)) return true;
  }
  return false;
}

function isBarAdjacent(token: Token | undefined, side: 'before' | 'after'): boolean {
  if (!token) return false;
  if (token.kind === 'raw') {
    const trimmed = token.text.trim();
    return side === 'before' ? trimmed.endsWith('|') : trimmed.startsWith('|');
  }
  return false;
}

function barGuardsPass(
  open: ParsedDelimiter,
  body: readonly Token[],
  beforeToken: Token | undefined,
  afterToken: Token | undefined,
): boolean {
  const first = nextNonspace(body, 0);
  const last = previousNonspace(body, body.length);
  if (!first || !last) return false;
  if (first.kind === 'raw' && /^[+\-]/.test(first.text.trimStart())) return false;
  if (first.kind === 'command' && (first.text === 'pm' || first.text === 'mp')) return false;
  if (last.kind === 'raw' && /[+\-=<>]$/.test(last.text.trimEnd())) return false;
  if (last.kind === 'command' && INFIX_SYMBOLS.has(last.text)) return false;
  if (containsBarSymbol(body)) return false;
  if (open.delim === '|' && (isBarAdjacent(beforeToken, 'before') || isBarAdjacent(afterToken, 'after'))) return false;
  return true;
}

function shouldConsumeCommandTrailingSpace(afterTokens: readonly Token[]): boolean {
  const first = afterTokens[0];
  if (first?.kind !== 'raw' || !first.text.startsWith(' ')) return false;
  const rest = first.text.slice(1);
  if (rest) return !WORD_CONT_START.test(rest);
  const second = afterTokens[1];
  return !(second?.kind === 'raw' && WORD_CONT_START.test(second.text));
}

function simplifyFencePair(
  frame: FenceFrame,
  close: ParsedDelimiter,
  afterTokens: readonly Token[],
  changes: Changes,
): { replacement: Token[]; consumeLeadingSpace: boolean } {
  const { open, body } = frame;
  const matrixEnv = MATRIX_FENCE_ENVS.get(`${open.delim}:${close.delim}`);
  if (matrixEnv && !scripted(afterTokens, 0)) {
    const matched = matchSingleMatrix(body);
    if (matched) {
      const envGroup = makeGroup([{ kind: 'raw', text: matrixEnv }]);
      const replacement = [...matched];
      replacement[1] = envGroup;
      replacement[replacement.length - 1] = envGroup;
      recordChange(changes, 'simplify-matrix-fence');
      return { replacement, consumeLeadingSpace: close.isCommand && shouldConsumeCommandTrailingSpace(afterTokens) };
    }
  }

  const eligiblePair = OPEN_DELIMS.has(open.delim) && CLOSE_DELIMS.has(close.delim)
    || BAR_DELIMS.has(open.delim) && open.delim === close.delim;
  if (eligiblePair && !hasTopLevelAlignment(body) && !hasTallOrAccentContent(body)) {
    const afterNonspace = nextNonspace(afterTokens, 0);
    if (!BAR_DELIMS.has(open.delim) || barGuardsPass(open, body, frame.beforeToken, afterNonspace)) {
      const replacement: Token[] = [open.delimToken];
      if (open.isCommand && needsSpaceAfterCommand(body[0])) replacement.push({ kind: 'raw', text: ' ' });
      replacement.push(...body, close.delimToken);
      const consumeLeadingSpace = close.isCommand && shouldConsumeCommandTrailingSpace(afterTokens);
      if (close.isCommand && !consumeLeadingSpace && needsSpaceAfterCommand(afterTokens[0])) {
        replacement.push({ kind: 'raw', text: ' ' });
      }
      recordChange(changes, 'simplify-fence');
      return { replacement, consumeLeadingSpace };
    }
  }

  return {
    replacement: [...frame.openOriginal, ...body, { kind: 'command', text: 'right' }, ...close.originalTokens],
    consumeLeadingSpace: false,
  };
}

function normalizeFences(tokens: readonly Token[], changes: Changes): Token[] {
  const normalizedChildren = tokens.map((token, at) =>
    token.kind === 'group' && !opaqueArgument(tokens, at)
      ? makeGroup(normalizeFences(token.children, changes))
      : token,
  );
  const output: Token[] = [];
  const frames: FenceFrame[] = [];
  let envDepth = 0;

  const target = () => frames.length ? frames.at(-1)!.body : output;
  const flushAtEnvDepth = (depth: number) => {
    while (frames.length && frames.at(-1)!.envDepth === depth) {
      const unclosed = frames.pop()!;
      target().push(...unclosed.openOriginal, ...unclosed.body);
    }
  };

  let index = 0;
  let trimLeadingSpaceOnNextRaw = false;
  while (index < normalizedChildren.length) {
    let token = normalizedChildren[index]!;
    if (trimLeadingSpaceOnNextRaw) {
      trimLeadingSpaceOnNextRaw = false;
      if (token.kind === 'raw' && token.text.startsWith(' ')) {
        const sliced = token.text.slice(1);
        if (!sliced) { index++; continue; }
        token = { kind: 'raw', text: sliced };
      }
    }
    const next = normalizedChildren[index + 1];
    if (token.kind === 'command' && token.text === 'begin' && next?.kind === 'group') {
      target().push(token, next);
      envDepth++;
      index += 2;
      continue;
    }
    if (token.kind === 'command' && token.text === 'end' && next?.kind === 'group') {
      flushAtEnvDepth(envDepth);
      target().push(token, next);
      if (envDepth > 0) envDepth--;
      index += 2;
      continue;
    }
    if ((token.kind === 'raw' && token.text.includes('&')) || (token.kind === 'escape' && token.text === '\\\\')) {
      flushAtEnvDepth(envDepth);
      target().push(token);
      index++;
      continue;
    }
    if (token.kind === 'command' && token.text === 'left') {
      const parsed = readDelimiter(normalizedChildren, index + 1);
      if (parsed) {
        const currentTarget = target();
        const beforeToken = previousNonspace(currentTarget, currentTarget.length);
        frames.push({
          envDepth,
          open: parsed,
          openOriginal: [token, ...parsed.originalTokens],
          body: parsed.remainder ? [parsed.remainder] : [],
          beforeToken,
        });
        index = parsed.nextIndex;
        continue;
      }
    }
    if (token.kind === 'command' && token.text === 'right') {
      const parsed = readDelimiter(normalizedChildren, index + 1);
      if (parsed && frames.length && frames.at(-1)!.envDepth === envDepth) {
        const frame = frames.pop()!;
        const afterTokens: Token[] = parsed.remainder
          ? [parsed.remainder, ...normalizedChildren.slice(parsed.nextIndex)]
          : normalizedChildren.slice(parsed.nextIndex);
        const { replacement, consumeLeadingSpace } = simplifyFencePair(frame, parsed, afterTokens, changes);
        target().push(...replacement);
        if (parsed.remainder) {
          const restText = consumeLeadingSpace && parsed.remainder.text.startsWith(' ')
            ? parsed.remainder.text.slice(1) : parsed.remainder.text;
          if (restText) target().push({ kind: 'raw', text: restText });
        } else if (consumeLeadingSpace) {
          trimLeadingSpaceOnNextRaw = true;
        }
        index = parsed.nextIndex;
        continue;
      }
    }
    target().push(token);
    index++;
  }

  while (frames.length) {
    const unclosed = frames.pop()!;
    target().push(...unclosed.openOriginal, ...unclosed.body);
  }
  return coalesceRaw(output);
}

// Phase 5: Symbol terminators, single-atom script braces, and unwrappable script bases.
function isUnwrappableScriptBase(
  renderedInner: string,
  symbolTerminators: ReadonlySet<string>,
  knownCommands: ReadonlySet<string>,
): boolean {
  let inner: Token[];
  try {
    inner = tokenize(renderedInner, knownCommands);
  } catch {
    return false;
  }
  const nonspace = inner.filter(t => !(t.kind === 'raw' && ONLY_SPACE.test(t.text)));
  if (nonspace.length === 1 && nonspace[0]!.kind === 'command') {
    const name = nonspace[0]!.text;
    return symbolTerminators.has(name) || LARGE_OPERATORS.has(name);
  }
  if (nonspace.length === 2 && nonspace[0]!.kind === 'command' && nonspace[1]!.kind === 'group') {
    return UNARY_SCRIPT_ATOMS.has(nonspace[0]!.text);
  }
  return false;
}

function renderAndSimplifyScripts(
  tokens: readonly Token[],
  simplifyScripts: boolean,
  symbolTerminators: ReadonlySet<string>,
  knownCommands: ReadonlySet<string>,
  changes: Changes,
): string {
  const result: string[] = [];
  let index = 0;
  let pendingArgs = 0;
  while (index < tokens.length) {
    const token = tokens[index]!, next = tokens[index + 1];
    if (token.kind === 'command' && next?.kind === 'group'
      && symbolTerminators.has(token.text) && !next.children.length && !scripted(tokens, index + 2)) {
      const following = tokens[index + 2];
      const plain = following?.kind === 'raw' ? following.text : '';
      const separator = SPACED_OPERATORS.has(token.text) && ASCII_LETTER.test(plain);
      if (separator || !WORD_CONT_START.test(plain)) {
        result.push(`\\${token.text}${separator ? ' ' : ''}`);
        recordChange(changes, separator ? 'replace-infix-terminator' : 'remove-symbol-terminator');
        pendingArgs = 0;
        index += 2;
        continue;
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
        recordChange(changes, 'remove-single-script-braces', script.depth - Number(adjacent));
      } else if (opaqueArgument(tokens, index)) {
        result.push(token.text);
      } else {
        const rendered = renderAndSimplifyScripts(token.children, simplifyScripts, symbolTerminators, knownCommands, changes);
        const canUnwrapBase = simplifyScripts && !consumedArg && !afterScriptOp && scripted(tokens, index + 1)
          && isUnwrappableScriptBase(rendered, symbolTerminators, knownCommands);
        if (canUnwrapBase) {
          result.push(rendered);
          recordChange(changes, 'unwrap-script-base');
        } else {
          result.push(`{${rendered}}`);
        }
      }
    } else {
      if (token.kind === 'command') {
        pendingArgs = commandArgumentCount(token.text);
      } else if (token.kind === 'raw' && !ONLY_SPACE.test(token.text)) {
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

export function normalizeLatexWithTables(
  text: string,
  symbolTerminators: ReadonlySet<string>,
  knownCommands: ReadonlySet<string>,
): { text: string; provenance: LatexReadability } {
  const provenance: LatexReadability = {
    inputSha256: createHash('sha256').update(text).digest('hex'),
    changes: {},
    status: 'skipped',
  };
  try {
    if (exceedsScalarBudget(text, 1_000_000)) throw new LatexLexicalError('text-budget');
    const simplifyScripts = !/\\begin[\p{White_Space}\u001c-\u001f]*\{(?:array|alignedat)\}/u.test(text);
    let tokens = tokenize(text, knownCommands);
    tokens = mergeStyles(tokens, symbolTerminators, provenance.changes);
    tokens = normalizeSemanticLiterals(tokens, provenance.changes);
    tokens = normalizeSpacing(tokens, provenance.changes);
    tokens = normalizeFences(tokens, provenance.changes);
    const output = renderAndSimplifyScripts(tokens, simplifyScripts, symbolTerminators, knownCommands, provenance.changes);
    provenance.status = output === text ? 'unchanged' : 'applied';
    return { text: output, provenance };
  } catch (error) {
    if (!(error instanceof LatexLexicalError)) throw error;
    provenance.reason = error.reason;
    return { text, provenance };
  }
}
