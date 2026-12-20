import { CONTINUATION_PREFIX as CONTINUED } from '../inline-markup.js';
import type { TableReadingAtom } from '../grid-types.js';
import type { RubyLineSpan } from '../resource-types.js';

type PictureMark = { occurrence: number; start: number };
export type PicturePosition = [occurrence: number, line: number, start: number];

export interface EbookReadingPiece {
  text: string;
  marker?: true;
  pictures?: PictureMark[];
  ruby?: { base: string; reading: string };
}

export interface EbookCellPiece extends EbookReadingPiece {
  table?: string;
  boundary?: 'open' | 'close';
}

export function ebookMarker(text: string, pictures?: PictureMark[]): EbookReadingPiece {
  return { text, marker: true, ...(pictures?.length ? { pictures } : {}) };
}

export function ebookVisualMarker(text: string, occurrence: number) {
  return ebookMarker(text, [{ occurrence, start: 0 }]);
}

function move(pictures: PictureMark[], shift: number) {
  return pictures.map(({ occurrence, start }) => ({ occurrence, start: start + shift }));
}

export function wrapMarker(before: string, pieces: EbookReadingPiece[], after: string) {
  const pictures: PictureMark[] = [];
  let text = before;
  for (const piece of pieces) {
    if (piece.pictures) pictures.push(...move(piece.pictures, text.length));
    text += piece.text;
  }
  return ebookMarker(text + after, pictures);
}

const RESERVED_START = new RegExp(
  '^(?:\\s*\\[(?:page|slide|sheet|workbook|formula|table|image|crop|floating image|glyph image|inline image|figure|media|audio|video|textbox|labels|drawing'
  + '|comment|footnote|endnote|notes?|\\/note|small|code|\\/code|sidebar|\\/sidebar|continued|noteref|Nested table)\\b'
  + '|\\s*#{1,6}\\s|\\s*>)',
  'iu',
);
const INLINE_RESERVED = /\[(?=(?:note:|\/note\]|small:|figure |labels\]|crop\]|image (?:unavailable|\d)|glyph image \d|inline image \d|media \d|(?:audio|video) |table tables\/\d|formula(?:[: ]|$)|noteref\b|Nested table \d|code\]|\/code\]|sidebar\]|\/sidebar\]))/giu;
export function escapeEbookInline(text: string) {
  return text.replace(INLINE_RESERVED, '\\[').replace(/<(\/?(?:em|i)>)/giu, '\\<$1');
}
export const EBOOK_ATOMIC_LINE_LIMIT = 16_384;
export const EBOOK_READING_LINE_LIMIT = EBOOK_ATOMIC_LINE_LIMIT + CONTINUED.length + 1;

function normalizedLines(parts: readonly EbookCellPiece[]): EbookCellPiece[][] {
  const lines: EbookCellPiece[][] = [[]];
  for (const piece of parts) {
    if (piece.marker || piece.ruby) {
      lines.at(-1)!.push(piece);
      continue;
    }
    for (const [index, fragment] of piece.text.split('\n').entries()) {
      if (index) lines.push([]);
      if (!fragment) continue;
      const line = lines.at(-1)!;
      const previous = line.at(-1);
      const text = fragment.replace(/\s+/gu, ' ');
      if (previous && !previous.marker && !previous.ruby) previous.text += previous.text.endsWith(' ') && text.startsWith(' ')
        ? text.slice(1) : text;
      else line.push({ text });
    }
  }
  return lines.map(line => {
    const first = line[0], last = line.at(-1);
    if (first && !first.marker && !first.ruby) first.text = first.text.trimStart();
    if (last && !last.marker && !last.ruby) last.text = last.text.trimEnd();
    return line.filter(piece => piece.text);
  });
}

function joinLines(lines: EbookCellPiece[][]): EbookCellPiece[] {
  return lines.flatMap((line, index) => index ? [{ text: '\n' }, ...line] : line);
}

export function ebookParagraph(parts: readonly EbookReadingPiece[], indent: string = ''): EbookReadingPiece[] {
  const trimmed = normalizedLines(parts);
  const first = trimmed.findIndex(line => line.length);
  if (first < 0) return [];
  let last = trimmed.length - 1;
  while (!trimmed[last]!.length) last--;
  return [{ text: indent }, ...joinLines(trimmed.slice(first, last + 1))];
}

export function ebookNestedMarker(ref: string) {
  return '[table tables/' + (Number(ref.slice('#/tables/'.length)) + 1) + ']';
}

export function ebookTableCell(parts: readonly EbookCellPiece[], positions: PicturePosition[]) {
  const pieces = joinLines(normalizedLines(parts));
  const readingAtoms: TableReadingAtom[] = [];
  const nested = pieces.some(piece => piece.table);
  const contentParts: ({ text: string } | { table: string })[] = [];
  let offset = 0, depth = 0;
  let group: TableReadingAtom | undefined;
  for (const piece of pieces) {
    const start = offset;
    offset += piece.text.length;
    if (piece.boundary === 'open') {
      if (depth++ === 0) group = { start, end: offset };
    } else if (piece.boundary === 'close') {
      if (--depth === 0 && group) {
        group.end = offset;
        readingAtoms.push(group);
        group = undefined;
      }
    } else if (piece.marker) {
      const atom = group ?? { start, end: offset };
      for (const mark of piece.pictures ?? []) {
        (atom.pictures ??= []).push(mark.occurrence);
        positions.push([mark.occurrence, 0, start + mark.start]);
      }
      if (!group) readingAtoms.push(atom);
    }
    if (nested) {
      const previous = contentParts.at(-1);
      if (piece.table) contentParts.push({ table: piece.table });
      else if (previous && 'text' in previous) previous.text += piece.text;
      else contentParts.push({ text: piece.text });
    }
  }
  return {
    text: pieces.map(piece => piece.text).join(''),
    ...(readingAtoms.length ? { readingAtoms } : {}),
    ...(nested ? { contentParts } : {}),
  };
}

interface WrappedEbookLine extends EbookReadingPiece {
  rubySpans?: RubyLineSpan[];
}

export function wrapEbookPieces(parts: readonly EbookReadingPiece[], width: number, continuation: string): WrappedEbookLine[] {
  const lines: WrappedEbookLine[] = [];
  let line = '', continued = false, startsWithMarker = false, hasVisible = false;
  let pictures: PictureMark[] = [];
  let rubySpans: RubyLineSpan[] = [];
  const finish = (nextContinued: boolean) => {
    const escapedStart = Boolean(continuation && !startsWithMarker && RESERVED_START.test(line));
    const escaped = escapedStart ? `\\${line}` : line;
    const prefix = continued ? continuation : '';
    const shift = prefix.length + (escapedStart ? 1 : 0);
    const shiftedRuby = rubySpans.length
      ? rubySpans.map(span => ({ ...span, start: span.start + shift, end: span.end + shift }))
      : undefined;
    lines.push({
      text: `${prefix}${escaped}`,
      ...(pictures.length ? { pictures: move(pictures, shift) } : {}),
      ...(shiftedRuby ? { rubySpans: shiftedRuby } : {}),
    });
    pictures = [];
    rubySpans = [];
    line = '';
    continued = nextContinued;
    startsWithMarker = false;
    hasVisible = false;
  };
  const append = (text: string, marker: boolean) => {
    if (!hasVisible && text.trim()) {
      hasVisible = true;
      startsWithMarker = marker;
    }
    line += text;
  };
  const limit = () => Math.max(2, width - (continued ? continuation.length : 0));
  for (const part of parts) {
    if (part.marker || part.ruby) {
      if (line && line.length + part.text.length > limit()) finish(true);
      const start = line.length;
      append(part.text, Boolean(part.marker));
      if (part.ruby) {
        rubySpans.push({ start, end: line.length, base: part.ruby.base, reading: part.ruby.reading });
      }
      if (part.pictures) pictures.push(...move(part.pictures, start));
      continue;
    }
    const safePart = continuation ? escapeEbookInline(part.text) : part.text;
    for (const [index, text] of safePart.split('\n').entries()) {
      if (index) finish(false);
      for (let start = 0; start < text.length;) {
        if (line.length >= limit()) finish(true);
        let end = Math.min(text.length, start + limit() - line.length);
        if (end < text.length && /[\ud800-\udbff]/u.test(text[end - 1]!)) end--;
        if (end === start) {
          finish(true);
          continue;
        }
        append(text.slice(start, end), false);
        start = end;
      }
    }
  }
  finish(false);
  return lines;
}

export function wrapEbookReading(parts: readonly EbookReadingPiece[], width: number, continuation = CONTINUED): string[] {
  return wrapEbookPieces(parts, width, continuation).map(piece => piece.text);
}

export { CONTINUED as EBOOK_CONTINUATION_MARKER };
