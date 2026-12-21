import { CAPTION_SUFFIX } from '../office/object-caption.js';
import { CELL_FLOW_LABEL, INLINE_TAG_SOURCE, RED_LINE, TEXT_COLOR_SOURCE } from '../inline-markup.js';
import { furniturePrefix } from '../pptx/pptx-furniture.js';
import type { SearchField } from './find.js';
import type { RubyLineSpan } from '../resource-types.js';
import { isPresentation, isWord, isWorkbook } from '../document-formats.js';
import { codePointLength } from '../presentation/escape.js';

const CJK = new RegExp(['Han', 'Hiragana', 'Katakana', 'Hangul', 'Bopomofo']
  .map(script => `\\p{Script_Extensions=${script}}`).join('|'), 'u');
const CASED = /\p{Cased}/gu;
const CHEROKEE = /\p{Script=Cherokee}/u;
const ASCII = /^[\x00-\x7f]*$/u;
const GRAPHEMES = new Intl.Segmenter('und', { granularity: 'grapheme' });

const LAYOUT_INVISIBLE = /[\u00AD\u200B\u2060\uFEFF]/u;
const ALL_INVISIBLE = new RegExp(LAYOUT_INVISIBLE.source, 'gu');

// Streaming text can contain a single very long line. Recover the few offsets
// needed for a hit without allocating an index entry for every UTF-16 unit.
export function cleanLayoutText(text: string) {
  return LAYOUT_INVISIBLE.test(text) ? text.replace(ALL_INVISIBLE, '') : text;
}

export function unstrippedOffset(text: string, offset: number): number {
  for (const match of text.matchAll(ALL_INVISIBLE)) {
    if (match.index > offset) break;
    offset++;
  }
  return offset;
}

export type SearchMatchKind = 'exact' | 'layout-controls' | 'dehyphenated' | 'ruby-base' | 'ruby-reading' | 'cell-newline' | 'math-symbol';

export interface MappedText {
  cell?: string;
  field?: SearchField;
  clipped?: boolean;
  text: string;
  map?: number[];
  displayStart?: number;
  displayEnd?: number;
  kind: SearchMatchKind;
}

export interface LineProjection {
  joinable: boolean;
  variants: MappedText[];
  joinText?: string;
  joinMap?: number[];
  joinKind?: SearchMatchKind;
  endsWithSoftHyphen?: boolean;
}

// Case folding independent of compatibility normalization, for --raw -i.
export function foldCaseKey(text: string): string {
  if (ASCII.test(text)) {
    return text.toLowerCase();
  }
  return text.replace(CASED, char => char === '\u0131' ? char : CHEROKEE.test(char)
    ? char.toUpperCase()
    : char.toLowerCase().toUpperCase().toLowerCase());
}

// Compatibility normalization without case folding, for enhanced case-sensitive literal search.
export function normalizedKey(text: string): string {
  return text.normalize('NFKC');
}

export function searchKey(text: string): string {
  return foldCaseKey(normalizedKey(text));
}

export function identityKey(text: string): string {
  return text;
}

export function isCjkChar(char: string): boolean {
  return CJK.test(char);
}

export function stripLayoutInvisible(text: string): { text: string; map?: number[] } {
  if (!LAYOUT_INVISIBLE.test(text)) {
    return { text };
  }
  let out = '';
  const map: number[] = [];
  for (let i = 0; i < text.length; ) {
    const code = text.codePointAt(i)!;
    const width = code > 0xffff ? 2 : 1;
    const ch = text.slice(i, i + width);
    if (!LAYOUT_INVISIBLE.test(ch)) {
      for (let k = 0; k < width; k += 1) {
        map.push(i + k);
      }
      out += ch;
    }
    i += width;
  }
  map.push(text.length);
  return { text: out, map };
}

function parseJsonStringAt(line: string, start: number): { value: string; end: number } | undefined {
  if (line[start] !== '"') return undefined;
  let i = start + 1;
  while (i < line.length) {
    const ch = line[i]!;
    if (ch === '\\') {
      i += 2;
      continue;
    }
    if (ch === '"') {
      const slice = line.slice(start, i + 1);
      try {
        const value = JSON.parse(slice);
        if (typeof value === 'string') return { value, end: i + 1 };
      } catch {
      }
      return { value: line.slice(start + 1, i), end: i + 1 };
    }
    i += 1;
  }
  return undefined;
}

const DRAWING_PREFIX = /^\[Drawing text \d+\b[^\]]*\]\s*/u;
const WORKBOOK_CELL_START = /^[A-Z]+[1-9]\d*(?::[A-Z]+[1-9]\d*)?(?:=|\[)/u;
const RECORD_CELL_START = /^r[1-9]\d*c[1-9]\d*(?::r[1-9]\d*c[1-9]\d*)?(?:\[th(?::[a-z]+)?\])?=/u;

function pushCellString(segments: MappedText[], value: string, displayStart: number, displayEnd: number,
  info?: Pick<MappedText, 'cell' | 'field' | 'clipped'>): void {
  if (!value) return;
  segments.push({ ...info, text: value, displayStart, displayEnd, kind: 'exact' });
  if (/[\r\n]/u.test(value)) {
    const spaced = value.replace(/(?:\r\n?|\n)+/gu, ' ');
    segments.push({ ...info, text: spaced, displayStart, displayEnd, kind: 'cell-newline' });
  }
}

function pipeCellSegments(line: string): MappedText[] | undefined {
  const boundaries: number[] = [];
  let escaped = false;
  for (let at = 0; at < line.length; at++) {
    if (!escaped && line[at] === '|') boundaries.push(at);
    escaped = !escaped && line[at] === '\\';
  }
  if (boundaries.length < 2 || line.slice(0, boundaries[0]).trim() || line.slice(boundaries.at(-1)! + 1).trim()) return undefined;
  const segments: MappedText[] = [];
  for (let i = 1; i < boundaries.length; i++) {
    const start = boundaries[i - 1]! + 1, end = boundaries[i]!;
    const cell = line.slice(start, end).trim().replace(/^\[(?:colspan|rowspan)=[^\]]+\]\s*/u, '');
    const text = stripInlineMarkup(cell).text.replace(/\\([|\\])/gu, '$1').replaceAll('<br>', '\n')
      .replace(/&(lt|gt|amp);/gu, match => match === '&lt;' ? '<' : match === '&gt;' ? '>' : '&');
    pushCellString(segments, text, start, end);
  }
  return segments;
}

function extractRecordSegments(line: string, workbook: boolean): MappedText[] | undefined {
  if (workbook) {
    const drawing = DRAWING_PREFIX.exec(line);
    if (drawing) {
      const rest = drawing[0].length;
      const parsed = parseJsonStringAt(line, rest);
      if (parsed) {
        const segments: MappedText[] = [];
        pushCellString(segments, parsed.value, rest, parsed.end);
        return segments;
      }
      const tail = line.slice(rest);
      return tail ? [{ text: tail, displayStart: rest, displayEnd: line.length, kind: 'exact' }] : [];
    }
    if (line.startsWith('"')) {
      const parsed = parseJsonStringAt(line, 0);
      if (parsed) {
        const segments: MappedText[] = [];
        pushCellString(segments, parsed.value, 0, parsed.end);
        return segments;
      }
    }
  }
  const starter = workbook ? WORKBOOK_CELL_START : RECORD_CELL_START;
  if (!starter.test(line)) return undefined;
  const segments: MappedText[] = [];
  let i = 0;
  while (i < line.length) {
    while (i < line.length && line[i] === ' ') i += 1;
    if (i >= line.length) break;
    const match = starter.exec(line.slice(i));
    if (!match) {
      i += 1;
      continue;
    }
    const afterRef = i + match[0].length;
    const cell = workbook ? match[0].slice(0, -1).split(':')[0] : undefined;
    if (line[afterRef - 1] === '=') {
      i = afterRef;
      if (line[i] === '"') {
        const parsed = parseJsonStringAt(line, i);
        if (parsed) {
          pushCellString(segments, workbook ? parsed.value : stripInlineMarkup(parsed.value).text, i, parsed.end, { cell, field: 'value', clipped: line[parsed.end] === '…' });
          i = parsed.end;
          if (line[i] === '…') i += 1;
        }
      } else {
        const valStart = i;
        while (i < line.length && line[i] !== ' ' && line[i] !== '{' && line[i] !== '[') i += 1;
        if (i > valStart) {
          segments.push({ cell, field: 'value', text: line.slice(valStart, i), displayStart: valStart, displayEnd: i, kind: 'exact' });
        }
      }
    } else {
      i = afterRef - 1;
    }
    while (i < line.length && line[i] !== ' ') {
      if (line[i] === '{') {
        const fStart = i;
        if (line[i + 1] === '"') {
          const parsed = parseJsonStringAt(line, i + 1);
          if (parsed && line[parsed.end] === '}') {
            pushCellString(segments, parsed.value, fStart, parsed.end + 1, { cell, field: 'formula' });
            i = parsed.end + 1;
            continue;
          }
        }
        const close = line.indexOf('}', i + 1);
        if (close < 0) break;
        const rawFormula = line.slice(i + 1, close);
        if (rawFormula && rawFormula !== '=…') {
          segments.push({ cell, field: 'formula', text: rawFormula, displayStart: fStart, displayEnd: close + 1, kind: 'exact' });
        }
        i = close + 1;
        continue;
      }
      if (line[i] === '[') {
        const bStart = i;
        const media = captionInMarker(line, i);
        if (media) {
          pushCellString(segments, media.value, i, media.end, { cell, field: 'value', clipped: media.value.endsWith('…') });
          i = media.end;
          continue;
        }
        const head = /^\[(comments?|link|saved|array|data-table|\+\d+ chars)\b\s*/u.exec(line.slice(i));
        if (!head) {
          const close = line.indexOf(']', i + 1);
          i = close < 0 ? line.length : close + 1;
          continue;
        }
        const kind = head[1]!;
        const inner = i + head[0].length;
        if ((kind === 'comment' || kind === 'comments' || kind === 'link') && line[inner] === '"') {
          const parsed = parseJsonStringAt(line, inner);
          if (parsed) {
            let end = parsed.end;
            if (line[end] === '…') end += 1;
            if (line[end] === ']') end += 1;
            pushCellString(segments, parsed.value, bStart, end, { cell, field: kind === 'link' ? 'link' : 'comment', clipped: line[parsed.end] === '…' });
            i = end;
            continue;
          }
        }
        const close = line.indexOf(']', inner);
        i = close < 0 ? line.length : close + 1;
        continue;
      }
      if (line[i] === '…') {
        i += 1;
        continue;
      }
      break;
    }
  }
  return segments;
}

const INLINE_TAG = new RegExp('^(?:' + INLINE_TAG_SOURCE + '|</?(?:span|b)>)', 'iu');
const LINE_PREFIX_MARKER = /^(?:\[continued\] |\[notes\] )/iu;
const TEXT_COLOR = new RegExp('^' + TEXT_COLOR_SOURCE + ' ', 'iu');
const INLINE_WRAPPER_OPEN = /^\[(?:note|small|textbox|footnote \d+|endnote \d+|comment \d+(?: by [^\]\n:]+?)?(?: \([^\]\n:]+\))?):\s*/iu;
const TITLE_NOTE = /^\[(?:footnote|endnote|comments?)\b(?:\\.|[^\]\\\n])*\]/iu;
const MEDIA_WITH_CAPTION = new RegExp(
  String.raw`^\[(?:image|inline image|floating image|glyph image|figure|3D model preview|equation preview|audio|video|formula)\b[^\]\n"]*?(${CAPTION_SUFFIX})\]`, 'iu');

function captionInMarker(line: string, at: number) {
  const media = MEDIA_WITH_CAPTION.exec(line.slice(at));
  if (!media) return;
  const suffix = media[1]!;
  const end = at + media[0].length;
  const open = end - 1 - suffix.length + suffix.indexOf('"');
  const caption = parseJsonStringAt(line, open);
  if (caption && caption.end === end - 1) return { value: caption.value, open, end };
}

const STANDALONE_INLINE_MARKER = new RegExp(
  '^\\[(?:image|inline image|floating image|glyph image|figure|3D model preview|equation preview|equation unavailable|equation source|equation object'
  + '|embedded|media|audio|video|noteref|list number unresolved|blank|labels|crop|Nested table|field|hidden|revision|table|chart|diagram|drawing|brace layout|column|row|right'
  + '|continued|notes|positioned equation|covered shape|animation|textbox continuation|comments? \\d+(?:–\\d+)?|(?:footnote|endnote|comment) · stories/)\\b[^\\]]*\\]',
  'iu',
);

export function stripInlineMarkup(line: string, furniture?: unknown, title = false, style?: 'pdf' | 'word' | 'slide'): { text: string; map?: number[]; stripped: boolean } {
  if (!/[<[\\]/u.test(line)) {
    return { text: line, stripped: false };
  }
  let out = '';
  const map: number[] = [];
  let i = 0;
  let stripped = false;
  let wrapperDepth = 0;
  const marker = furniturePrefix(furniture);
  const leading = marker && line.startsWith(marker) ? marker : style === 'pdf' && line.startsWith(RED_LINE) ? RED_LINE : CELL_FLOW_LABEL.exec(line)?.[0] ?? LINE_PREFIX_MARKER.exec(line)?.[0];
  if (leading) {
    i = leading.length;
    stripped = true;
  }

  const pushChar = (ch: string, sourceIndex: number) => {
    for (let k = 0; k < ch.length; k += 1) map.push(sourceIndex + k);
    out += ch;
  };

  while (i < line.length) {
    const ch = line[i]!;
    if (ch === '\\' && i + 1 < line.length) {
      const next = line[i + 1]!;
      if (next === '[' || next === ']' || next === '<' || next === '>' || (i === 0 && (next === '#' || next === '>'))) {
        pushChar(next, i + 1);
        i += 2;
        stripped = true;
        continue;
      }
    }
    if (ch === '<') {
      const slice = line.slice(i);
      const tag = INLINE_TAG.exec(slice);
      if (tag) {
        i += tag[0].length;
        stripped = true;
        continue;
      }
    }
    if (ch === '[') {
      const slice = line.slice(i);
      const color = (style === 'word' || style === 'slide' && !i) && TEXT_COLOR.exec(slice);
      if (color) {
        i += color[0].length;
        stripped = true;
        continue;
      }
      const caption = captionInMarker(line, i);
      if (caption) {
        if (!title) {
          let offset = caption.open + 1;
          for (let k = 0; k < caption.value.length; k++) {
            pushChar(caption.value[k]!, offset);
            offset += line[offset] !== '\\' ? 1 : line[offset + 1] === 'u' ? 6 : 2;
          }
        }
        i = caption.end;
        stripped = true;
        continue;
      }
      const note = title && TITLE_NOTE.exec(slice);
      if (note) {
        i += note[0].length;
        stripped = true;
        continue;
      }
      const open = INLINE_WRAPPER_OPEN.exec(slice);
      if (open) {
        i += open[0].length;
        wrapperDepth += 1;
        stripped = true;
        continue;
      }
      const marker = (style === 'slide' && !i && /^\[repeated figures? \d[^\]\n]*\]/iu.exec(slice)) || STANDALONE_INLINE_MARKER.exec(slice);
      if (marker) {
        const after = i + marker[0].length;
        if (out.length > 0 && !/\s$/u.test(out) && after < line.length && !/^\s/u.test(line[after]!)) {
          map.push(i);
          out += ' ';
        }
        i = after;
        stripped = true;
        continue;
      }
    }
    if (ch === ']' && wrapperDepth > 0) {
      wrapperDepth -= 1;
      i += 1;
      stripped = true;
      continue;
    }
    const code = line.codePointAt(i)!;
    const width = code > 0xffff ? 2 : 1;
    pushChar(line.slice(i, i + width), i);
    i += width;
  }
  if (!stripped) return { text: line, stripped: false };
  map.push(line.length);
  return { text: out, map, stripped: true };
}

function projectRubyVariant(
  line: string,
  spans: readonly RubyLineSpan[],
  field: 'base' | 'reading',
): MappedText {
  let out = '';
  const map: number[] = [];
  let cursor = 0;
  for (const span of spans) {
    if (span.start < cursor || span.end > line.length) continue;
    for (let i = cursor; i < span.start; i += 1) {
      map.push(i);
      out += line[i]!;
    }
    const replacement = span[field];
    for (let k = 0; k < replacement.length; k += 1) {
      map.push(span.start);
    }
    out += replacement;
    cursor = span.end;
  }
  for (let i = cursor; i < line.length; i += 1) {
    map.push(i);
    out += line[i]!;
  }
  map.push(line.length);
  const cleaned = stripInlineMarkup(out);
  if (!cleaned.stripped || !cleaned.map) {
    return { text: out, map, kind: field === 'base' ? 'ruby-base' : 'ruby-reading' };
  }
  const composed = cleaned.map.map(idx => map[Math.min(idx, map.length - 1)]!);
  return { text: cleaned.text, map: composed, kind: field === 'base' ? 'ruby-base' : 'ruby-reading' };
}

function dehyphenateLine(line: string, offsets: readonly number[]): MappedText {
  const skip = new Set(offsets);
  let out = '';
  const map: number[] = [];
  for (let i = 0; i < line.length; i += 1) {
    if (skip.has(i)) continue;
    map.push(i);
    out += line[i]!;
  }
  map.push(line.length);
  return { text: out, map, kind: 'dehyphenated' };
}

export function projectLineForSearch(
  line: string,
  format: string,
  rubySpans?: readonly RubyLineSpan[],
  softHyphens?: readonly number[],
  furniture?: unknown,
): LineProjection {
  if (!line.trim() || /^\|(?:\s*:?-+:?\s*\|)+$/u.test(line)) {
    return { joinable: false, variants: [] };
  }
  const workbook = isWorkbook(format);
  const records = extractRecordSegments(line, workbook);
  if (records !== undefined) {
    return { joinable: false, variants: records };
  }
  if (workbook) {
    return { joinable: false, variants: [{ text: line, kind: 'exact' }] };
  }

  if (/^\s*\|.*\|\s*$/u.test(line)) {
    const cells = pipeCellSegments(line);
    if (cells) return { joinable: false, variants: cells };
  }
  const cleaned = stripInlineMarkup(line, furniture, false, isWord(format) ? 'word' : isPresentation(format) ? 'slide' : format === 'pdf' ? 'pdf' : undefined);
  const primary: MappedText = cleaned.stripped
    ? { text: cleaned.text, map: cleaned.map, kind: 'exact' }
    : { text: line, kind: 'exact' };
  const variants: MappedText[] = [primary];

  if (rubySpans?.length) {
    variants.push(projectRubyVariant(line, rubySpans, 'base'));
    variants.push(projectRubyVariant(line, rubySpans, 'reading'));
  }

  let endsWithSoftHyphen = primary.text.trimEnd().endsWith('\u00ad');
  if (softHyphens?.length) {
    const displayMap = primary.map;
    const offsets = displayMap ? softHyphens.map(offset => displayMap.indexOf(offset)).filter(offset => offset >= 0) : softHyphens;
    if (offsets.length) {
      endsWithSoftHyphen ||= offsets.includes(primary.text.trimEnd().length - 1);
      const dehyphenated = dehyphenateLine(primary.text, offsets);
      if (displayMap && dehyphenated.map) dehyphenated.map = dehyphenated.map.map(offset => displayMap[offset]!);
      variants.push(dehyphenated);
    }
  }

  const primaryJoin = rubySpans?.length ? variants[1]! : primary;
  return {
    joinable: primaryJoin.text.trim().length > 0,
    variants,
    joinText: primaryJoin.text,
    joinMap: primaryJoin.map,
    joinKind: primaryJoin.kind,
    endsWithSoftHyphen,
  };
}

export function utf16OffsetInSource(text: string, foldedOffset: number, transform = searchKey, roundUp = false): number {
  let consumed = 0;
  let utf16 = 0;
  for (const { segment } of GRAPHEMES.segment(text)) {
    if (consumed === foldedOffset) break;
    consumed += transform(segment).length;
    if (consumed > foldedOffset) return utf16 + (roundUp ? segment.length : 0);
    utf16 += segment.length;
  }
  return utf16;
}

export function displaySpanForMatch(
  variant: MappedText,
  displayText: string,
  foldedStart: number,
  foldedLength: number,
  transform: (text: string) => string = searchKey,
): { position: number; length: number } {
  if (variant.displayStart !== undefined && variant.displayEnd !== undefined) {
    const startPoints = codePointLength(displayText.slice(0, variant.displayStart));
    const spanPoints = Math.max(1, codePointLength(displayText.slice(variant.displayStart, variant.displayEnd)));
    return { position: startPoints, length: spanPoints };
  }
  const rawStart = utf16OffsetInSource(variant.text, foldedStart, transform);
  const rawEnd = Math.max(rawStart + 1, utf16OffsetInSource(variant.text, foldedStart + foldedLength, transform));
  const map = variant.map;
  const dispStart = map ? map[Math.min(rawStart, map.length - 1)]! : rawStart;
  const dispEnd = map ? map[Math.min(rawEnd, map.length - 1)]! : Math.min(displayText.length, rawEnd);
  const position = codePointLength(displayText.slice(0, dispStart));
  const length = Math.max(1, codePointLength(displayText.slice(dispStart, Math.max(dispStart, dispEnd))));
  return { position, length };
}
