import type { PdfiumCharacter } from './pdfium-engine.js';
import type { InlineSourceRanges } from './pdf-native-inline-order.js';
import { decodePdfPuaFragment } from './pdf-native-pua.js';
import type { PdfOffsetRange } from './pdf-native-source.js';
import { hasPua } from './symbol-maps.js';
import { normalizeNonHyphenPdfSoftHyphens, normalizeUnicodeCjkText } from './unicode-text.js';

export function normalizePdfProjectedLine(text: string): { text: string; rules: string[] } {
  const cjk = normalizeUnicodeCjkText(text);
  const soft = normalizeNonHyphenPdfSoftHyphens(cjk.text);
  const rules: string[] = [];
  if (cjk.changed) rules.push('unicode-cjk-normalize');
  if (soft.changed) rules.push('contextual-soft-hyphen');
  return { text: soft.text, rules };
}

export function pdfSourceLineOffsets(source: string): number[] {
  return [0, ...Array.from(source.matchAll(/\r\n?|\n/g), match => match.index + match[0].length)];
}

export function projectedPdfGlyphs(characters: readonly PdfiumCharacter[] | undefined, sourceOffset: number,
  input: string, output: string, decoded: ReadonlyMap<number, string>, fragment?: PdfOffsetRange,
  order?: InlineSourceRanges): readonly PdfiumCharacter[] | undefined {
  if (!characters) return;
  if (!fragment && !order && input === output && !hasPua(input)
    && characters.map(glyph => glyph.text).join('') === input) return characters;
  const byOffset = new Map<number, PdfiumCharacter>();
  let offset = 0;
  for (const character of characters) {
    byOffset.set(offset, character);
    offset += character.text.length;
  }
  const ranges = order ?? (fragment ? [fragment] : [[0, offset]]);
  const glyphs: PdfiumCharacter[] = [];
  for (const [start, end] of ranges) {
    for (let index = start; index < end;) {
      const glyph = byOffset.get(index);
      if (!glyph?.text.length || index + glyph.text.length > end) return;
      const value = order ? glyph.text : decodePdfPuaFragment(glyph.text, sourceOffset + index, decoded);
      const bound = glyph.unverifiedFontId && glyph.sourcePua;
      const verified = bound && 'candidates' in bound && bound.candidates.some(candidate => candidate.text === value);
      glyphs.push(value === glyph.text ? glyph
        : { ...glyph, text: value, generated: glyph.generated || hasPua(glyph.text) && value.includes('[U+'),
          ...(verified && { unverifiedFontId: undefined }) });
      index += glyph.text.length;
    }
  }
  if (glyphs.map(glyph => glyph.text).join('') !== input) return;
  if (input === output) return glyphs;
  // The reading normalizers substitute individual Unicode scalars. The
  // geometry remains attached even if a substitute has a new UTF-16 width.
  const scalars = Array.from(output);
  let cursor = 0;
  const projected = glyphs.map(glyph => {
    const end = cursor + Array.from(glyph.text).length;
    const value = scalars.slice(cursor, end).join('');
    cursor = end;
    return value === glyph.text ? glyph : { ...glyph, text: value };
  });
  if (cursor === scalars.length) return projected;
}
