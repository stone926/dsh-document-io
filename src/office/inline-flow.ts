import { CONTINUATION_PREFIX, INLINE_TAG_SOURCE } from '../inline-markup.js';
import { formulaBreaks } from './formula-wrapping.js';

const inlineTags = new RegExp(INLINE_TAG_SOURCE + String.raw`|</span>|&(?:amp|lt|gt);|\[(?:(?:floating |inline )?image|figure|formula|glyph image|note|link)\b[^\]\n]{1,512}\]`, 'gu');

const marked = /<(mark|span|u|s|sup|sub|em|strong)(?: [^<>\n]{1,60})?>[^<\n]+<\/\1>/gu;
const asciiWord = /[\da-z]/iu;

// Keep words and short parenthesised units together when they fit. The
// space at a break belongs to the original text and stays on that line.
export function wordBoundary(text: string, start: number, end: number, clauses = false) {
  if (end >= text.length || end <= start + 1) return end;
  if (clauses) {
    const sample = text.slice(start, end);
    const clause = Math.max(sample.lastIndexOf(' · '), sample.lastIndexOf(' + '));
    if (clause > sample.length / 2 && sample.length - clause > 3) return start + clause + 3;
  }
  const open = text.slice(Math.max(start, end - 30), end).lastIndexOf('(');
  if (open >= 0) {
    const offset = Math.max(start, end - 30) + open;
    const unit = text.slice(offset, offset + 32).match(/^\([^()\n]{1,30}\)/u)?.[0];
    if (unit && offset + unit.length > end && text[offset - 1] === ' ' && offset > (start + end) / 2) return offset;
  }
  if (asciiWord.test(text[end - 1]!) && asciiWord.test(text[end]!)) {
    const space = start + text.slice(start, end).lastIndexOf(' ');
    if (space > start + (end - start) / 2) return space + 1;
  }
  return end;
}

// Return a forward-only boundary for the same generated markers in prose
// and in structured fields such as animation targets.
export function inlineTagBreaks(text: string, width: number) {
  const tags = text.matchAll(inlineTags);
  let tag = tags.next().value;
  return (start: number, end: number) => {
    while (tag && tag.index! + tag[0].length <= end) tag = tags.next().value;
    if (!tag || tag.index! < start || tag.index! >= end || tag[0].length > width) return end;
    return tag.index! > start ? tag.index! : start + tag[0].length;
  };
}

// Keep the saved characters, including spaces: a continuation is joined
// without inserting another space. Short highlighted phrases stay intact.
export function* inlineFlow(text: string, width: number, initial = '', kind?: 'labels'): Generator<string> {
  if (initial.length + text.length <= width) { yield initial + text; return; }
  const continuation = width > CONTINUATION_PREFIX.length + 2 ? CONTINUATION_PREFIX : '';
  const room = width - continuation.length;
  const formula = text.includes('$') ? formulaBreaks(text, room) : undefined;
  const marks = text.matchAll(marked), tagBreak = inlineTagBreaks(text, width);
  let mark = marks.next().value;
  for (let start = 0; start < text.length;) {
    let prefix = start ? continuation : initial;
    let end = Math.min(text.length, start + width - prefix.length);
    if (formula) end = formula(start, end);
    if (!formula && end - start >= 2 && end < text.length &&
        (/[（【《〈「『“‘(]/u.test(text[end - 1]!) || /[，。；：？！、）】》〉」』”’]/u.test(text[end]!))) end--;
    if (!formula) end = kind === 'labels' ? labelBreak(text, start, end) : wordBoundary(text, start, end);
    while (mark && mark.index! + mark[0].length <= end) mark = marks.next().value;
    if (mark && mark.index! > start && mark.index! < end && mark[0].length <= room) end = mark.index!;
    end = tagBreak(start, end);
    if (prefix.length + end - start > width) prefix = '';
    if (end < text.length && /[\uDC00-\uDFFF]/u.test(text[end]!)) end--;
    if (end <= start) {
      if (initial && !start) { yield initial.trimEnd(); initial = ''; continue; }
      end = start + (text.codePointAt(start)! > 0xffff ? 2 : 1);
    }
    yield prefix + text.slice(start, end);
    start = end;
  }
}

function labelBreak(text: string, start: number, end: number) {
  if (end >= text.length || end <= start + 1) return end;
  const part = text.slice(start, end);
  const separator = Math.max(part.lastIndexOf(' · '), part.lastIndexOf(' │ '));
  if (separator >= 0 && separator + 3 >= part.length / 3) return start + separator + 3;
  const space = part.lastIndexOf(' ');
  if (space > 0 && part.slice(0, space).trim().replace(/^\[labels\]$/u, '') && !/\s/u.test(text[end]!)) return start + space + 1;
  return wordBoundary(text, start, end);
}

export function previewLabelLines(labels: readonly string[], width: number) {
  return labels.flatMap((row, index) => [...inlineFlow((index ? '  ' : '[labels] ') + row, width, '', 'labels')]);
}
