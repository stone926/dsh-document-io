import type { DocioNavigationValue } from '../read-window-types.js';
import type { FrozenReading } from '../reading-navigation.js';
import { codePointLength } from './escape.js';
import { matchExcerpt } from './excerpt.js';
import {
  planNavigation, SCAN_CHUNK_LINES, type NavigationHit, type NavigationOptions, type NavigationScan,
} from './navigation.js';

export interface SearchOptions extends NavigationOptions {
  pattern: string;
}

const CJK = new RegExp(['Han', 'Hiragana', 'Katakana', 'Hangul', 'Bopomofo']
  .map(script => `\\p{Script_Extensions=${script}}`).join('|'), 'u');
const CASED = /\p{Cased}/gu;
const CHEROKEE = /\p{Script=Cherokee}/u;
const ASCII = /^[\x00-\x7f]*$/u;
const SNIPPET_CHARACTERS = 160;
const GRAPHEMES = new Intl.Segmenter('und', { granularity: 'grapheme' });

function searchKey(text: string): string {
  const normalized = text.normalize('NFKC');
  if (ASCII.test(normalized)) {
    return normalized.toLowerCase();
  }
  return normalized.replace(CASED, char => char === '\u0131' ? char : CHEROKEE.test(char)
    ? char.toUpperCase()
    : char.toLowerCase().toUpperCase().toLowerCase());
}

function acrossBreak(current: string, next: string, pattern: string): number {
  const left = current.trimEnd();
  const right = next.trimStart();
  if (!left || !right) return -1;
  const last = /.$/su.exec(left)![0];
  const first = /^./su.exec(right)![0];
  const adjacent = CJK.test(last) && CJK.test(first);

  if (adjacent && ((last + first).normalize('NFKC') !== last + first || /\p{Mark}/u.test(first))) {
    const joined = (left + right).normalize('NFKC');
    let prefix = 0;
    while (prefix < left.length && left[prefix] === joined[prefix]) prefix++;
    let suffix = 0;
    while (suffix < right.length && suffix < joined.length - prefix
      && right[right.length - suffix - 1] === joined[joined.length - suffix - 1]) suffix++;
    const start = joined.indexOf(pattern, Math.max(0, prefix - pattern.length + 1));
    return start >= 0 && start < joined.length - suffix ? Math.min(start, prefix) : -1;
  }

  const separator = adjacent ? '' : ' ';
  const before = left.slice(-pattern.length);
  const join = before + separator + right.slice(0, pattern.length);
  const least = Math.max(0, before.length + separator.length - pattern.length + 1);
  const start = join.indexOf(pattern, least);
  return start >= 0 && start < before.length ? left.length - before.length + start : -1;
}

function sourceOffset(text: string, foldedOffset: number): number {
  let consumed = 0;
  let points = 0;
  for (const { segment } of GRAPHEMES.segment(text)) {
    consumed += searchKey(segment).length;
    if (consumed > foldedOffset) {
      break;
    }
    points += codePointLength(segment);
  }
  return points;
}

function matchingLine(number: number, text: string, foldedStart: number, foldedLength: number): NavigationHit {
  const position = sourceOffset(text, foldedStart);
  const length = Math.max(1, sourceOffset(text, foldedStart + foldedLength) - position);
  const excerpt = (characters: number) => matchExcerpt(text, position, length, characters);
  return {
    number,
    text: excerpt(SNIPPET_CHARACTERS),
    shorter: fits => {
      for (let characters = SNIPPET_CHARACTERS >> 1; characters >= 1; characters >>= 1) {
        const candidate = excerpt(characters);
        if (fits(candidate)) {
          return candidate;
        }
      }
      return undefined;
    },
  };
}

function* searchLines(lines: readonly string[], pattern: string, offset: number): NavigationScan {
  const foldedPattern = searchKey(pattern);
  let current = searchKey(lines[offset - 1] ?? '');
  for (let number = offset; number <= lines.length; number += 1) {
    if (number > offset && (number - offset) % SCAN_CHUNK_LINES === 0) yield undefined;
    const source = lines[number - 1]!;
    const next = searchKey(lines[number] ?? '');
    const local = current.indexOf(foldedPattern);
    const found = local >= 0 ? local : acrossBreak(current, next, foldedPattern);
    if (found >= 0) {
      yield matchingLine(number, source, found, foldedPattern.length);
    }
    current = next;
  }
}

export function planSearch(frozen: FrozenReading, options: SearchOptions): Promise<DocioNavigationValue> {
  const { pattern, offset } = options;
  return planNavigation(frozen, {
    kind: 'docio-search',
    pattern,
    hits: searchLines(frozen.lines, pattern, offset),
  }, options);
}
