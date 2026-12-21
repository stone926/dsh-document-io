import type { Operation } from './find.js';
import {
  cleanLayoutText, foldCaseKey, identityKey, isCjkChar, normalizedKey, searchKey,
  stripLayoutInvisible, unstrippedOffset, utf16OffsetInSource,
} from './search-projection.js';

export const MAX_JOIN_LINES = 16;
type Regex = Extract<Operation, { kind: 'regex' }>;
export interface Span { start: number; end: number }

export function joinPair(left: string, right: string, dropTrailingHyphen: boolean, continued = false) {
  // A generated continuation in a single source block is a lossless
  // split. Spaces on either side of it are already part of the source.
  if (continued && !dropTrailingHyphen) return { separator: '', leftTrimmed: left, rightTrimmed: right };
  let leftTrimmed = left.trimEnd();
  if (dropTrailingHyphen) leftTrimmed = leftTrimmed.slice(0, -1);
  const rightTrimmed = right.trimStart();
  const last = /.$/su.exec(leftTrimmed)?.[0];
  const first = /^./su.exec(rightTrimmed)?.[0];
  const separator = !last || !first || dropTrailingHyphen || isCjkChar(last) && isCjkChar(first) ? '' : ' ';
  return { separator, leftTrimmed, rightTrimmed };
}

function nfkc(value: string) { return value.normalize('NFKC'); }

// Transform subjects only. Compatibility folding the RE2 program would turn
// full-width punctuation into operators. Convert offsets back only on a hit.
function subject(text: string, transform?: (s: string) => string, strip = true) {
  const clean = transform && strip ? cleanLayoutText(text) : text;
  const value = transform ? transform(clean) : clean;
  const offset = (i: number, end: boolean) => {
    const raw = transform && value !== clean && /[^\x00-\x7f]/u.test(clean)
      ? utf16OffsetInSource(clean, i, transform, end) : i;
    return clean.length === text.length ? raw : unstrippedOffset(text, raw);
  };
  return { value, span: (start: number, end: number): Span => ({ start: offset(start, false), end: offset(end, true) }) };
}

export function matchRegex(regex: Regex, text: string): Span | undefined {
  const input = subject(text, regex.raw ? undefined : nfkc);
  const matcher = regex.compiled.matcher(input.value);
  return matcher.find() ? input.span(matcher.start(), matcher.end()) : undefined;
}

export function literalTransform(ignoreCase: boolean, raw: boolean): (text: string) => string {
  if (raw) return ignoreCase ? foldCaseKey : identityKey;
  return ignoreCase ? searchKey : normalizedKey;
}

export function literalMatcher(pattern: string, operation?: { ignoreCase?: boolean; raw?: boolean }) {
  const ignoreCase = operation?.ignoreCase ?? true;
  const raw = operation?.raw ?? false;
  const transform = literalTransform(ignoreCase, raw);
  const key = transform(pattern);
  const strip = !raw && cleanLayoutText(pattern) === pattern;
  return (text: string) => {
    const input = subject(text, transform, strip);
    const start = input.value.indexOf(key);
    return start < 0 ? undefined : input.span(start, start + key.length);
  };
}

// Conservative fast path. LF literals, classes, dot-all and escapes other
// than known single-line atoms are checked by RE2 on the joined subject.
function mayConsumeLF(regex: Regex): boolean {
  return /[\n\[]|\(\?[imU-]*s|\\(?![AbBzwdStr])/u.test(regex.pattern);
}

export function maySpanLines(regex: Regex): boolean {
  return !regex.raw || mayConsumeLF(regex);
}

export interface JoinLine {
  text: string;
  soft?: boolean;
  layoutText?: string;
  continued?: boolean;
}

// A match on a slice is also a match on the larger subject unless it depends
// on an edge assertion or on trimming/rejoining at the slice boundary. A
// negative probe lets the stream skip many overlapping RE2 scans at once.
export function canProbe(regex: Regex): boolean {
  return !/[\^$]|\\[AbBzZ]/u.test(regex.pattern);
}

export function probeJoined(regex: Regex, rows: JoinLine[]): boolean {
  if (!regex.raw && rows.some(({ text }) => !text || text !== text.trim() || text.endsWith('\u00ad'))) return true;
  if (mayConsumeLF(regex) && regex.compiled.matcher(joinedSubject(regex, rows, false).value).find()) return true;
  return !regex.raw && regex.compiled.matcher(joinedSubject(regex, rows, true).value).find();
}

// The caller supplies only contiguous rows inside a single structural block.
// Only matches starting in row 1 count. Later starts get their own window.
export function acrossRegex(regex: Regex, rows: JoinLine[]): Span[] | undefined {
  if (rows.length < 2) return undefined;
  if (mayConsumeLF(regex)) {
    const match = joinedMatch(regex, rows, false);
    if (match) return match;
  }
  if (regex.raw) return undefined;
  const blank = rows.findIndex(row => !(row.layoutText ?? row.text).trim());
  return joinedMatch(regex, blank === -1 ? rows : rows.slice(0, blank), true);
}

// Literal counterpart for plain-text streaming. Joins only adjacent non-blank
// enhanced rows, strips a trailing soft hyphen, and never joins under --raw.
// The result has one span per participating row so callers can expand the same
// hit/context line spans as a single-line match.
export function acrossLiteral(operation: Extract<Operation, { kind: 'literal' }>, rows: JoinLine[]): Span[] | undefined {
  if (operation.raw || rows.length < 2) return undefined;
  const transform = literalTransform(operation.ignoreCase, operation.raw);
  const pattern = transform(operation.pattern);
  if (!pattern) return undefined;
  const strippedPattern = stripLayoutInvisible(operation.pattern);
  const patternHasInvisible = Boolean(strippedPattern.map);
  const noInvisible = patternHasInvisible ? '' : transform(strippedPattern.text);

  let joined = rows[0]!.text;
  if (!joined.trim()) return undefined;
  const ranges: { start: number; end: number; trim: number }[] = [{ start: 0, end: joined.length, trim: 0 }];
  for (let i = 1; i < rows.length; i++) {
    const next = rows[i]!.text;
    const dropHyphen = joined.trimEnd().endsWith('\u00ad');
    const { separator, leftTrimmed, rightTrimmed } = joinPair(joined, next, dropHyphen);
    if (!leftTrimmed || !rightTrimmed) break;
    ranges[ranges.length - 1]!.end = leftTrimmed.length;
    joined = leftTrimmed + separator + rightTrimmed;
    ranges.push({ start: leftTrimmed.length + separator.length, end: joined.length, trim: next.length - rightTrimmed.length });
  }
  if (ranges.length < 2) return undefined;
  const firstEnd = ranges[0]!.end;
  const secondStart = ranges[1]!.start;
  if (firstEnd <= 0) return undefined;

  const spansFor = (start: number, end: number): Span[] | undefined => {
    if (start >= firstEnd || end <= secondStart) return undefined;
    const spans: Span[] = [];
    for (const range of ranges) {
      if (range.start >= end) break;
      if (range.end <= start) continue;
      spans.push({
        start: Math.max(start, range.start) - range.start + range.trim,
        end: Math.min(end, range.end) - range.start + range.trim,
      });
    }
    return spans.length ? spans : undefined;
  };

  const tryMatch = (text: string, key: string, map?: readonly number[]): Span[] | undefined => {
    const folded = transform(text);
    const firstKey = map ? transform(stripLayoutInvisible(joined.slice(0, firstEnd)).text).length
      : transform(joined.slice(0, firstEnd)).length;
    const limit = Math.min(folded.length, firstKey);
    let from = 0;
    while (from < limit) {
      const idx = folded.indexOf(key, from);
      if (idx < 0 || idx >= limit) return undefined;
      const rawStart = utf16OffsetInSource(text, idx, transform);
      const rawEnd = Math.max(rawStart + 1, utf16OffsetInSource(text, idx + key.length, transform));
      const start = map ? map[Math.min(rawStart, map.length - 1)]! : rawStart;
      const end = map ? map[Math.min(rawEnd, map.length - 1)]! : rawEnd;
      const spans = spansFor(start, end);
      if (spans) return spans;
      from = idx + 1;
    }
    return undefined;
  };

  let hit = tryMatch(joined, pattern);
  if (!hit && !patternHasInvisible && noInvisible) {
    const stripped = stripLayoutInvisible(joined);
    if (stripped.map) hit = tryMatch(stripped.text, noInvisible, stripped.map);
  }
  return hit;
}

function joinedSubject(regex: Regex, rows: JoinLine[], layout: boolean) {
  const parts = rows.map((row, index) => {
    const text = layout ? row.layoutText ?? row.text : row.text;
    const left = index && layout && !row.continued ? text.trimStart() : text;
    const trim = text.length - left.length;
    let body = left;
    let separator = '';
    if (index + 1 < rows.length) {
      if (layout) {
        const next = rows[index + 1]!;
        const pair = joinPair(left, next.layoutText ?? next.text, row.soft ?? left.trimEnd().endsWith('\u00ad'), next.continued);
        body = pair.leftTrimmed;
        separator = pair.separator;
      } else separator = '\n';
    }
    const input = subject(body, regex.raw ? undefined : nfkc);
    return { input, trim, separator };
  });
  return { parts, value: parts.map(({ input, separator }) => input.value + separator).join('') };
}

function joinedMatch(regex: Regex, rows: JoinLine[], layout: boolean): Span[] | undefined {
  if (rows.length < 2) return undefined;
  const { parts, value } = joinedSubject(regex, rows, layout);
  const firstEnd = parts[0]!.input.value.length;
  const matcher = regex.compiled.matcher(value);
  while (matcher.find()) {
    const start = matcher.start(), end = matcher.end();
    if (start > firstEnd || (layout && start === firstEnd)) break;
    if (end <= firstEnd || (layout && end <= firstEnd + parts[0]!.separator.length)) continue;
    const result: Span[] = [];
    let offset = 0;
    for (const { input, trim, separator } of parts) {
      const length = input.value.length;
      const span = input.span(Math.max(0, start - offset), Math.max(0, Math.min(length, end - offset)));
      result.push({ start: span.start + trim, end: span.end + trim });
      if (end <= offset + length) break;
      offset += length + separator.length;
    }
    return result;
  }
  return undefined;
}
