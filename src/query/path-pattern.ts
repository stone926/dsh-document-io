/**
 * Pure lexical path-pattern parsing shared by source expansion, exclusions and
 * tests. Keeping this module free of filesystem access makes the "only
 * complete, valid constructs are syntax; everything else is literal" rule
 * easy to test and reuse.
 */
import * as path from 'node:path';
import { fileURLToPath } from 'node:url';
import { QuerySourceError, type QueryWord } from './syntax-types.js';

/** One decoded character with whether it came from an unquoted fragment. */
export interface MaskedChar {
  readonly ch: string;
  readonly active: boolean;
}

export const MAX_BRACE_ALTERNATIVES = 4096;
export const MAX_BRACE_DEPTH = 16;

const WINDOWS = process.platform === 'win32';

export type SegmentToken =
  | { readonly kind: 'literal'; readonly text: string }
  | { readonly kind: 'star' }
  | { readonly kind: 'question' }
  | { readonly kind: 'class'; readonly regexSource: string };

export interface PathSegment {
  readonly chars: readonly MaskedChar[];
  readonly text: string;
  /** Code-point offset of the segment inside the expanded alternative. */
  readonly start: number;
  /** Exclusive code-point offset of the segment inside the alternative. */
  readonly end: number;
  readonly kind: 'literal' | 'pattern' | 'globstar';
  /** True when the segment literally starts with a dot (dotfile opt-in). */
  readonly allowDot: boolean;
  readonly tokens: readonly SegmentToken[];
}

export function textOf(chars: readonly MaskedChar[]): string {
  let text = '';
  for (const char of chars) text += char.ch;
  return text;
}

function stripTrailingPunctuation(message: string): string {
  return message.replace(/[.\s]+$/u, '');
}

export function detailOf(error: unknown, fallback: string): string {
  return error instanceof Error && error.message ? stripTrailingPunctuation(error.message) : fallback;
}

const URI_SYNTAX_CHARS = ['*', '?', '[', ']', '{', '}', ',', '!', '^', '-', '.'] as const;

/**
 * Convert a `file://` word to a local path while keeping which glob characters
 * were unquoted. Active syntax characters are parked behind private-use
 * sentinels so URL parsing cannot consume `?` as a query delimiter, then
 * restored after `fileURLToPath` decodes the path.
 */
export function fileUriToPathChars(chars: readonly MaskedChar[], word: QueryWord): MaskedChar[] {
  const used = new Set(chars.map(char => char.ch));
  let nextSentinel = 0xE000;
  const toSentinel = new Map<string, string>();
  const fromSentinel = new Map<string, string>();
  for (const syntax of URI_SYNTAX_CHARS) {
    while (used.has(String.fromCodePoint(nextSentinel))) nextSentinel += 1;
    if (nextSentinel > 0xF8FF) {
      throw new QuerySourceError('Invalid file URI: cannot reserve glob syntax placeholders', word.range, 'QUERY_SOURCE_INVALID_URI');
    }
    const sentinel = String.fromCodePoint(nextSentinel);
    used.add(sentinel);
    toSentinel.set(syntax, sentinel);
    fromSentinel.set(sentinel, syntax);
    nextSentinel += 1;
  }
  let uri = '';
  for (const char of chars) uri += char.active && toSentinel.has(char.ch) ? toSentinel.get(char.ch)! : char.ch;
  let local: string;
  try {
    local = fileURLToPath(uri);
  } catch (error) {
    throw new QuerySourceError(
      `Invalid file URI: ${detailOf(error, 'the URI cannot be converted to a local path')}`,
      word.range,
      'QUERY_SOURCE_INVALID_URI',
    );
  }
  const restored: MaskedChar[] = [];
  for (const ch of local) {
    const original = fromSentinel.get(ch);
    restored.push(original === undefined ? { ch, active: false } : { ch: original, active: true });
  }
  return restored;
}

/** Flatten a word into code points, remembering which ones came from unquoted fragments. */
export function flattenWord(word: QueryWord): MaskedChar[] {
  const chars: MaskedChar[] = [];
  if (word.fragments.length === 0) {
    for (const ch of word.text) chars.push({ ch, active: true });
    return chars;
  }
  for (const fragment of word.fragments) {
    for (const ch of fragment.text) chars.push({ ch, active: !fragment.quoted });
  }
  return chars;
}

/**
 * Actionable suffix for a missing path whose whole word was quoted but still
 * contains characters that look like glob syntax. No hint is emitted for an
 * existing literal match.
 */
export function quotedGlobHint(word: QueryWord): string {
  if (word.fragments.length === 0 || !word.fragments.every(fragment => fragment.quoted)) return '';
  if (!/[*?[{]/u.test(word.text)) return '';
  return " Quoted wildcard characters are literal; leave glob characters unquoted and quote only literal fragments, e.g. 'Annual Reports'/*.pdf. To match a literal *, quote it: file'*'.txt.";
}

export function inactive(chars: readonly MaskedChar[]): MaskedChar[] {
  return chars.map(char => ({ ch: char.ch, active: false }));
}

function allActive(chars: readonly MaskedChar[]): boolean {
  return chars.every(char => char.active);
}

function codePoint(char: MaskedChar): number {
  return char.ch.codePointAt(0)!;
}

export function isPathSeparator(ch: string): boolean {
  return ch === '/' || (WINDOWS && ch === '\\');
}

/** End of the path segment beginning at `start` (index of its separator or end). */
function segmentEnd(chars: readonly MaskedChar[], start: number): number {
  let end = start;
  while (end < chars.length && !isPathSeparator(chars[end]!.ch)) end += 1;
  return end;
}

export function escapeRegExp(text: string): string {
  return text.replace(/[\\^$.*+?()[\]{}|]/gu, '\\$&');
}

/** Toggle simple single-code-point case pairs, leaving uncased characters alone. */
export function flipNameCase(name: string): string {
  let flipped = '';
  for (const char of name) {
    const lower = char.toLowerCase();
    const upper = char.toUpperCase();
    if (lower !== upper && [...lower].length === 1 && [...upper].length === 1) {
      flipped += char === lower ? upper : lower;
    } else {
      flipped += char;
    }
  }
  return flipped;
}

export function sameName(left: string, right: string, ignoreCase: boolean): boolean {
  return ignoreCase ? left.toLowerCase() === right.toLowerCase() : left === right;
}

interface CharacterClassSpec {
  readonly negate: boolean;
  readonly close: number;
  readonly regexSource: string;
}

type CharacterClassParse =
  | { readonly kind: 'class'; readonly spec: CharacterClassSpec }
  | { readonly kind: 'invalid'; readonly close: number }
  | { readonly kind: 'unclosed' };

/** End index of a closed bracket expression at `start`, valid or not; undefined when unclosed. */
export function characterClassEnd(chars: readonly MaskedChar[], start: number): number | undefined {
  const parsed = parseCharacterClass(chars, start);
  if (parsed.kind === 'unclosed') return undefined;
  return parsed.kind === 'class' ? parsed.spec.close : parsed.close;
}

function codePointClassRegex(ranges: readonly { from: number; to: number }[], negate: boolean): string {
  const body = ranges.map(range => range.from === range.to
    ? `\\u{${range.from.toString(16)}}`
    : `\\u{${range.from.toString(16)}}-\\u{${range.to.toString(16)}}`).join('');
  return `[${negate ? '^' : ''}${body}]`;
}

/**
 * POSIX-style bracket expression at `start`. A candidate must close with an
 * unquoted `]`; the first `]` after `[` or `[!`/`[^` is a literal member. Any
 * quoted character inside the candidate span makes the whole span literal.
 */
function parseCharacterClass(chars: readonly MaskedChar[], start: number): CharacterClassParse {
  let cursor = start + 1;
  if (cursor < chars.length && chars[cursor]!.active && (chars[cursor]!.ch === '!' || chars[cursor]!.ch === '^')) cursor += 1;
  if (cursor < chars.length && chars[cursor]!.active && chars[cursor]!.ch === ']') cursor += 1;
  let close = -1;
  for (let index = cursor; index < chars.length; index += 1) {
    if (chars[index]!.active && chars[index]!.ch === ']') {
      close = index;
      break;
    }
  }
  if (close < 0) return { kind: 'unclosed' };
  for (let index = start; index <= close; index += 1) {
    if (!chars[index]!.active) return { kind: 'invalid', close };
  }
  let contentStart = start + 1;
  let negate = false;
  if (contentStart < close && (chars[contentStart]!.ch === '!' || chars[contentStart]!.ch === '^')) {
    negate = true;
    contentStart += 1;
  }
  const content = chars.slice(contentStart, close);
  const ranges: { from: number; to: number }[] = [];
  let index = 0;
  while (index < content.length) {
    const current = content[index]!;
    if (current.ch === '-' && (index === 0 || index === content.length - 1)) {
      const cp = codePoint(current);
      ranges.push({ from: cp, to: cp });
      index += 1;
      continue;
    }
    if (index + 2 < content.length && content[index + 1]!.ch === '-') {
      const from = codePoint(current);
      const to = codePoint(content[index + 2]!);
      if (from > to) return { kind: 'invalid', close };
      ranges.push({ from, to });
      index += 3;
      continue;
    }
    const cp = codePoint(current);
    ranges.push({ from: cp, to: cp });
    index += 1;
  }
  return { kind: 'class', spec: { negate, close, regexSource: codePointClassRegex(ranges, negate) } };
}

/**
 * Tokenize one path segment. Only active `*`, `?` and complete valid bracket
 * classes become syntax. Adjacent stars collapse into one; `**` is handled by
 * the caller only when it occupies the whole segment.
 */
export function createPathSegment(chars: readonly MaskedChar[], start = 0, end = start + chars.length): PathSegment {
  const text = textOf(chars);
  const allowDot = chars[0]?.ch === '.';
  if (chars.length === 2 && chars.every(char => char.active && char.ch === '*')) {
    return { chars, text, start, end, kind: 'globstar', allowDot, tokens: [] };
  }
  const tokens: SegmentToken[] = [];
  let literal = '';
  let hasPattern = false;
  const flush = (): void => {
    if (literal) {
      tokens.push({ kind: 'literal', text: literal });
      literal = '';
    }
  };
  let index = 0;
  while (index < chars.length) {
    const char = chars[index]!;
    if (char.active && char.ch === '*') {
      flush();
      hasPattern = true;
      while (index < chars.length && chars[index]!.active && chars[index]!.ch === '*') index += 1;
      tokens.push({ kind: 'star' });
      continue;
    }
    if (char.active && char.ch === '?') {
      flush();
      hasPattern = true;
      tokens.push({ kind: 'question' });
      index += 1;
      continue;
    }
    if (char.active && char.ch === '[') {
      const parsed = parseCharacterClass(chars, index);
      if (parsed.kind === 'class') {
        flush();
        hasPattern = true;
        tokens.push({ kind: 'class', regexSource: parsed.spec.regexSource });
        index = parsed.spec.close + 1;
        continue;
      }
      if (parsed.kind === 'invalid') {
        // A syntactically closed but invalid class is one literal span: its
        // internal `*`, `?` and `{` do not get a second life as pattern syntax.
        literal += textOf(chars.slice(index, parsed.close + 1));
        index = parsed.close + 1;
        continue;
      }
      // An unclosed `[` makes the rest of its path segment literal, including
      // any `*`, `?` or `{` inside the unfinished bracket text.
      const end = segmentEnd(chars, index);
      literal += textOf(chars.slice(index, end));
      index = end;
      continue;
    }
    literal += char.ch;
    index += 1;
  }
  flush();
  if (!hasPattern) {
    return {
      chars, text, start, end, kind: 'literal', allowDot,
      tokens: text ? [{ kind: 'literal', text }] : [],
    };
  }
  return { chars, text, start, end, kind: 'pattern', allowDot, tokens };
}

export function splitSegments(chars: readonly MaskedChar[], _word?: QueryWord): PathSegment[] {
  const text = textOf(chars);
  const root = path.isAbsolute(text) ? path.parse(text).root : '';
  const rootLength = root.length > 0 && text.startsWith(root) ? [...root].length : 0;
  const segments: PathSegment[] = [];
  let cursor = rootLength;
  while (cursor < chars.length) {
    while (cursor < chars.length && isPathSeparator(chars[cursor]!.ch)) cursor += 1;
    if (cursor >= chars.length) break;
    const start = cursor;
    while (cursor < chars.length && !isPathSeparator(chars[cursor]!.ch)) cursor += 1;
    segments.push(createPathSegment(chars.slice(start, cursor), start, cursor));
  }
  return segments;
}

export function segmentRegExp(segment: PathSegment, ignoreCase = false): RegExp {
  let source = '';
  for (const token of segment.tokens) {
    switch (token.kind) {
      case 'literal': source += escapeRegExp(token.text); break;
      case 'star': source += '.*'; break;
      case 'question': source += '.'; break;
      case 'class': source += token.regexSource; break;
    }
  }
  return new RegExp(`^${source}$`, ignoreCase ? 'isu' : 'su');
}

export function segmentMatches(segment: PathSegment, name: string, ignoreCase = false): boolean {
  if (segment.kind === 'globstar') return false;
  if (segment.kind === 'literal') return sameName(segment.text, name, ignoreCase);
  return segmentRegExp(segment, ignoreCase).test(name);
}

export interface BraceExpansion {
  readonly alternatives: MaskedChar[][];
  /** True when at least one valid enumeration or sequence was expanded. */
  readonly expanded: boolean;
}

function findClosingBrace(chars: readonly MaskedChar[], open: number): number | undefined {
  let depth = 0;
  for (let index = open; index < chars.length; index += 1) {
    const char = chars[index]!;
    if (!char.active) continue;
    if (char.ch === '[') {
      const close = characterClassEnd(chars, index);
      if (close !== undefined) {
        index = close;
        continue;
      }
      index = segmentEnd(chars, index) - 1;
      continue;
    }
    if (char.ch === '{') depth += 1;
    else if (char.ch === '}') {
      depth -= 1;
      if (depth === 0) return index;
    }
  }
  return undefined;
}

/** Split the inside of a balanced brace group at its top-level commas. */
function splitBraceAlternatives(chars: readonly MaskedChar[], open: number, close: number): MaskedChar[][] {
  const parts: MaskedChar[][] = [];
  let start = open + 1;
  let depth = 0;
  for (let index = open + 1; index < close; index += 1) {
    const char = chars[index]!;
    if (!char.active) continue;
    if (char.ch === '[') {
      const classClose = characterClassEnd(chars, index);
      if (classClose !== undefined) {
        index = classClose;
        continue;
      }
      index = segmentEnd(chars, index) - 1;
      continue;
    }
    if (char.ch === '{') depth += 1;
    else if (char.ch === '}') depth -= 1;
    else if (char.ch === ',' && depth === 0) {
      parts.push(chars.slice(start, index));
      start = index + 1;
    }
  }
  parts.push(chars.slice(start, close));
  return parts;
}

function numericSequence(startText: string, endText: string, stepText: string | undefined, word: QueryWord): MaskedChar[][] | undefined {
  const start = Number(startText);
  const end = Number(endText);
  if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end)) return undefined;
  let step = 1;
  if (stepText !== undefined) {
    if (stepText.length > 64) return undefined;
    step = Number(stepText.replace(/^\+/, '').replace(/^0+/, ''));
    if (!Number.isSafeInteger(step) || step <= 0) return undefined;
  }
  const distance = Math.abs(end - start);
  if (!Number.isSafeInteger(distance)) return undefined;
  const count = Math.floor(distance / step) + 1;
  if (!Number.isSafeInteger(count)) return undefined;
  if (count > MAX_BRACE_ALTERNATIVES) throw tooManyBraceAlternatives(word);
  const startDigits = startText.replace(/^[+-]/, '');
  const endDigits = endText.replace(/^[+-]/, '');
  const pad = (/^0\d+/u.test(startDigits) || /^0\d+/u.test(endDigits));
  const width = Math.max(startDigits.length, endDigits.length);
  if (width > 64) return undefined;
  const direction = start <= end ? 1 : -1;
  const values: MaskedChar[][] = [];
  for (let index = 0; index < count; index += 1) {
    const value = start + direction * step * index;
    const sign = value < 0 ? '-' : '';
    let digits = String(Math.abs(value));
    if (pad) digits = digits.padStart(width, '0');
    values.push([...sign + digits].map(ch => ({ ch, active: false })));
  }
  return values;
}

function alphabeticSequence(startText: string, endText: string, stepText: string | undefined, word: QueryWord): MaskedChar[][] | undefined {
  if (!/^[A-Za-z]$/u.test(startText) || !/^[A-Za-z]$/u.test(endText)) return undefined;
  const lowerStart = startText >= 'a' && startText <= 'z';
  const lowerEnd = endText >= 'a' && endText <= 'z';
  if (lowerStart !== lowerEnd) return undefined;
  let step = 1;
  if (stepText !== undefined) {
    if (stepText.length > 64) return undefined;
    step = Number(stepText.replace(/^\+/, '').replace(/^0+/, ''));
    if (!Number.isSafeInteger(step) || step <= 0) return undefined;
  }
  const from = startText.codePointAt(0)!;
  const to = endText.codePointAt(0)!;
  const count = Math.floor(Math.abs(to - from) / step) + 1;
  if (count > MAX_BRACE_ALTERNATIVES) throw tooManyBraceAlternatives(word);
  const direction = from <= to ? 1 : -1;
  const values: MaskedChar[][] = [];
  for (let index = 0; index < count; index += 1) {
    const cp = from + direction * step * index;
    values.push([...String.fromCodePoint(cp)].map(ch => ({ ch, active: false })));
  }
  return values;
}

function tooManyBraceAlternatives(word: QueryWord): QuerySourceError {
  return new QuerySourceError(
    `Source expression expands to more than ${MAX_BRACE_ALTERNATIVES} brace alternatives; narrow the expression`,
    word.range,
    'QUERY_TOO_MANY_SOURCES',
  );
}

/**
 * Expand one balanced, unquoted brace group without a top-level comma. Returns
 * undefined when the content is not a valid numeric or same-case ASCII letter
 * sequence; the caller then treats the whole group literally.
 */
function expandSequence(content: readonly MaskedChar[], word: QueryWord): MaskedChar[][] | undefined {
  if (!allActive(content)) return undefined;
  const text = textOf(content);
  if (text.length > 256) return undefined;
  const numeric = /^(-?\d+)\.\.(-?\d+)(?:\.\.(\+?0*[1-9]\d*))?$/u.exec(text);
  if (numeric) return numericSequence(numeric[1]!, numeric[2]!, numeric[3], word);
  const alphabetic = /^([A-Za-z])\.\.([A-Za-z])(?:\.\.(\+?0*[1-9]\d*))?$/u.exec(text);
  if (alphabetic) return alphabeticSequence(alphabetic[1]!, alphabetic[2]!, alphabetic[3], word);
  return undefined;
}

function multiplyAlternatives(left: readonly MaskedChar[][], right: readonly MaskedChar[][], word: QueryWord): MaskedChar[][] {
  if (left.length * right.length > MAX_BRACE_ALTERNATIVES) throw tooManyBraceAlternatives(word);
  const result: MaskedChar[][] = [];
  for (const prefix of left) for (const suffix of right) result.push([...prefix, ...suffix]);
  return result;
}

/**
 * Expand brace enumerations and sequences. An unquoted balanced group with a
 * top-level comma is an enumeration (empty alternatives allowed); without a
 * comma it is a sequence only when the entire content is a valid sequence.
 * Any other brace text is one inactive literal span, so its internal `*`, `?`,
 * `[` and nested `{` cannot trigger secondary syntax.
 */
export function expandBraces(chars: readonly MaskedChar[], word: QueryWord, depth = 0): BraceExpansion {
  let results: MaskedChar[][] = [[]];
  let literal: MaskedChar[] = [];
  let expanded = false;
  let index = 0;
  while (index < chars.length) {
    const char = chars[index]!;
    if (char.active && char.ch === '[') {
      const close = characterClassEnd(chars, index);
      if (close !== undefined) {
        literal.push(...chars.slice(index, close + 1));
        index = close + 1;
        continue;
      }
      const end = segmentEnd(chars, index);
      literal.push(...inactive(chars.slice(index, end)));
      index = end;
      continue;
    }
    if (char.active && char.ch === '{') {
      const close = findClosingBrace(chars, index);
      if (close === undefined) {
        literal.push(...inactive(chars.slice(index)));
        index = chars.length;
        break;
      }
      const alternatives = splitBraceAlternatives(chars, index, close);
      if (alternatives.length > 1) {
        if (depth + 1 > MAX_BRACE_DEPTH) {
          throw new QuerySourceError('Brace nesting is too deep; narrow the expression', word.range, 'QUERY_TOO_MANY_SOURCES');
        }
        expanded = true;
        results = results.map(prefix => [...prefix, ...literal]);
        literal = [];
        let groupAlternatives: MaskedChar[][] = [];
        for (const alternative of alternatives) {
          const sub = expandBraces(alternative, word, depth + 1);
          groupAlternatives.push(...sub.alternatives);
          if (groupAlternatives.length > MAX_BRACE_ALTERNATIVES) throw tooManyBraceAlternatives(word);
        }
        results = multiplyAlternatives(results, groupAlternatives, word);
        index = close + 1;
        continue;
      }
      const content = chars.slice(index + 1, close);
      const sequence = expandSequence(content, word);
      if (sequence) {
        expanded = true;
        results = results.map(prefix => [...prefix, ...literal]);
        literal = [];
        results = multiplyAlternatives(results, sequence, word);
        index = close + 1;
        continue;
      }
      literal.push(...inactive(chars.slice(index, close + 1)));
      index = close + 1;
      continue;
    }
    if (char.active && char.ch === '}') {
      literal.push({ ch: '}', active: false });
      index += 1;
      continue;
    }
    literal.push(char);
    index += 1;
  }
  if (results.length > MAX_BRACE_ALTERNATIVES) throw tooManyBraceAlternatives(word);
  return { alternatives: results.map(prefix => [...prefix, ...literal]), expanded };
}
