import type { PdfiumCharacter } from './pdfium-engine.js';

export type InlineSourceRanges = [number, number][];
const han = /\p{Script=Han}/u;
const prose = /^[\p{Script=Han}\p{Script=Latin}\p{Nd}\p{Ps}\p{Pe}\p{Pi}\p{Pf}、。，：；！？．,.:;!?·•_\- ]+$/u;
const fullWidthStop = /^[、。，：；！？．]$/u;

export function chineseInlineOrder(line: string, characters: readonly PdfiumCharacter[]): InlineSourceRanges | undefined {
  if (characters.length < 3 || characters.length > 4096 || !han.test(line) || !prose.test(line)) return;
  const glyphs: { start: number; end: number; left: number; right: number }[] = [];
  const skippedSpaces = new Set<number>();
  const objectEnds = new Map<number, number>();
  let offset = 0, baseline: number | undefined, size = 0, previous = -Infinity, displaced = false;
  for (const char of characters) {
    const start = offset;
    offset += char.text.length;
    if (char.generated && char.text === ' ') {
      skippedSpaces.add(start);
      continue;
    }
    if (offset <= start) return;
    const box = char.bbox;
    if (char.generated || char.unicodeMapError || !box || !char.textObjectIndex || char.horizontalBaseline === undefined
      || !Number.isFinite(char.horizontalBaseline) || char.fontSize <= 0 || box[2] <= box[0]) return;
    baseline ??= char.horizontalBaseline;
    if (!size) size = char.fontSize;
    if (Math.abs(char.horizontalBaseline - baseline) > size * .1 || Math.abs(char.fontSize - size) > size * .12) return;
    if ((objectEnds.get(char.textObjectIndex) ?? -Infinity) > box[0]) return;
    objectEnds.set(char.textObjectIndex, box[0]);
    if (previous - box[0] > size * .5) displaced = true;
    previous = box[0];
    glyphs.push({ start, end: offset, left: box[0], right: box[2] });
  }
  if (!displaced || glyphs.length < 3 || objectEnds.size < 2 || offset !== line.length) return;
  glyphs.sort((a, b) => a.left - b.left);
  const spans: InlineSourceRanges = [];
  let before: typeof glyphs[number] | undefined;
  for (const glyph of glyphs) {
    let start = glyph.start;
    if (before) {
      const gap = glyph.left - before.right;
      if (gap < -size * .08) return;
      // A full-width stop may paint only a small part of its em. Bound the
      // advance as well so its white space cannot bridge a column gutter.
      if (gap > size * .9 && (glyph.left - before.left > size * 1.1
        || !fullWidthStop.test(line.slice(before.start, before.end)))) return;
      if (before.end < start) {
        let allSkipped = true;
        for (let pos = before.end; pos < start; pos++) {
          if (!skippedSpaces.has(pos)) { allSkipped = false; break; }
        }
        if (allSkipped) start = before.end;
      }
    }
    const last = spans.at(-1);
    if (last?.[1] === start) last[1] = glyph.end;
    else spans.push([start, glyph.end]);
    before = glyph;
  }
  return spans;
}
