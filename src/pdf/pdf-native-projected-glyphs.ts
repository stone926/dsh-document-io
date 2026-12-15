import type { PdfiumCharacter } from './pdfium-engine.js';
import type { InlineSourceRanges } from './pdf-native-inline-order.js';
import { decodePdfPuaFragment } from './pdf-native-pua.js';
import { sourceScalars, type PdfOffsetRange } from './pdf-native-source.js';
import { hasPua, isPua } from '../font/symbol-maps.js';

export function pdfSourceLineOffsets(source: string): number[] {
  return [0, ...Array.from(source.matchAll(/\r\n?|\n/g), match => match.index + match[0].length)];
}

function hasUnresolvedScalar(text: string, start: number, replacements: ReadonlyMap<number, string>): boolean {
  for (const { character, offset } of sourceScalars(text)) {
    if (isPua(character) && !replacements.has(start + offset)) return true;
  }
  return false;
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
      const value = decodePdfPuaFragment(glyph.text, sourceOffset + index, decoded);
      glyphs.push(value === glyph.text ? glyph
        : { ...glyph, text: value, generated: glyph.generated || glyph.glyphFinding?.reason === 'unresolved-font-code'
          || hasUnresolvedScalar(glyph.text, sourceOffset + index, decoded) });
      index += glyph.text.length;
    }
  }
  if (glyphs.map(glyph => glyph.text).join('') !== input) return;
  if (input === output) return glyphs;
}
