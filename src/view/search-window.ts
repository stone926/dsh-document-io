import type { Operation } from './find.js';
import { cleanLayoutText, isCjkChar, searchKey, unstrippedOffset, utf16OffsetInSource } from './search-projection.js';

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
  const input = subject(text, regex.normalize ? nfkc : undefined);
  const matcher = regex.compiled.matcher(input.value);
  return matcher.find() ? input.span(matcher.start(), matcher.end()) : undefined;
}

export function literalMatcher(pattern: string) {
  const key = searchKey(pattern);
  const strip = cleanLayoutText(pattern) === pattern;
  return (text: string) => {
    const input = subject(text, searchKey, strip);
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
  return regex.normalize || mayConsumeLF(regex);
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
  if (regex.normalize && rows.some(({ text }) => !text || text !== text.trim() || text.endsWith('\u00ad'))) return true;
  if (mayConsumeLF(regex) && regex.compiled.matcher(joinedSubject(regex, rows, false).value).find()) return true;
  return regex.normalize && regex.compiled.matcher(joinedSubject(regex, rows, true).value).find();
}

// The caller supplies only contiguous rows inside a single structural block.
// Only matches starting in row 1 count. Later starts get their own window.
export function acrossRegex(regex: Regex, rows: JoinLine[]): Span[] | undefined {
  if (rows.length < 2) return undefined;
  if (mayConsumeLF(regex)) {
    const match = joinedMatch(regex, rows, false);
    if (match) return match;
  }
  if (!regex.normalize) return undefined;
  const blank = rows.findIndex(row => !(row.layoutText ?? row.text).trim());
  return joinedMatch(regex, blank === -1 ? rows : rows.slice(0, blank), true);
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
    const input = subject(body, regex.normalize ? nfkc : undefined);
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
