import type { ReadingLine } from '../read-window-types.js';
import { codePointLength } from './escape.js';

const GRAPHEMES = new Intl.Segmenter('und', { granularity: 'grapheme' });
const ESCAPED_TOKENS = /\\u(?:[0-9a-f]{4}|\{[0-9a-f]{5,6}\})|./gu;

function truncationNote(shown: number, total: number): string {
  return `… (line truncated: ${shown} of ${total} chars)`;
}

function graphemeOffsets(text: string): { segments: string[]; offsets: number[] } {
  const segments: string[] = [];
  const offsets = [0];
  for (const { segment } of GRAPHEMES.segment(text)) {
    segments.push(segment);
    offsets.push(offsets.at(-1)! + codePointLength(segment));
  }
  return { segments, offsets };
}

export function leadingExcerpt(text: string, characters: number): string {
  if (text.length <= characters) {
    return text;
  }
  const { segments, offsets } = graphemeOffsets(text);
  const total = offsets.at(-1)!;
  if (total <= characters) {
    return text;
  }
  let kept = 0;
  while (offsets[kept + 1]! <= characters) {
    kept += 1;
  }
  return segments.slice(0, kept).join('') + truncationNote(offsets[kept]!, total);
}

export function matchExcerpt(
  text: string,
  position: number,
  length: number,
  characters: number,
  force = false,
): string {
  if (text.length <= characters) {
    return text;
  }
  const { segments, offsets } = graphemeOffsets(text);
  const total = offsets.at(-1)!;
  if (total <= characters) {
    return text;
  }
  const lead = Math.floor(Math.max(0, characters - length) / 2);
  const wanted = Math.max(0, Math.min(position - lead, total - characters));
  let anchor = 0;
  while (anchor < segments.length - 1 && offsets[anchor + 1]! <= position) {
    anchor += 1;
  }
  let first = 0;
  while (first < anchor && offsets[first]! < wanted) {
    first += 1;
  }
  let last = Math.max(first, anchor) + 1;
  while (last < segments.length && offsets[last + 1]! - offsets[first]! <= characters) {
    last += 1;
  }
  const from = offsets[first]!;
  const to = offsets[last]!;
  const excerpt = `${from ? '…' : ''}${segments.slice(first, last).join('')}${to < total ? '…' : ''}`
    + ` (excerpt: chars ${from + 1}-${to} of ${total})`;
  if (!force && codePointLength(excerpt) >= total) {
    return text;
  }
  return excerpt;
}

export function fitReadingExcerpt(line: ReadingLine, bytes: number): ReadingLine | undefined {
  const total = codePointLength(line.text);
  const framing = Buffer.byteLength(`${line.number}: \n`);
  if (framing + Buffer.byteLength(truncationNote(0, total)) > bytes) {
    return undefined;
  }

  let shown = 0;
  let width = framing;
  let end = 0;
  for (const match of line.text.matchAll(ESCAPED_TOKENS)) {
    const token = match[0];
    const nextShown = shown + codePointLength(token);
    const nextWidth = width + Buffer.byteLength(token);
    if (nextWidth + Buffer.byteLength(truncationNote(nextShown, total)) > bytes) {
      break;
    }
    shown = nextShown;
    width = nextWidth;
    end += token.length;
  }
  return { number: line.number, text: line.text.slice(0, end) + truncationNote(shown, total) };
}
