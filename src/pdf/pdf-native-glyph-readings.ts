import { UNKNOWN_SYMBOL } from '../font/symbol-maps.js';
import type { PdfGlyphSource } from './pdf-native-declaration-reading.js';
import { sourceScalars } from './pdf-native-source.js';
import type { PdfiumCharacter } from './pdfium-engine.js';

export type PdfGlyphFindingDetail =
  { reason: 'unresolved-font-code'; backendText: string; glyphName?: string } |
  { reason: 'tounicode-encoding-disagreement'; declaredText: string; encodingText: string; glyphName: string } |
  { reason: 'tounicode-unverified-glyph'; declaredText: string; glyphName: string } |
  { reason: 'tounicode-invalid-target'; declaredText: string };

export type PdfGlyphFinding = PdfGlyphFindingDetail & { source: PdfGlyphSource };

export type PdfGlyphReading = PdfGlyphFinding & { sourceLine: number; sourceOffsetUtf16: number };

// Only group runs whose markers and source evidence agree one for one.
// In particular a literal marker in source text must never become a glyph.
export function compactPdfGlyphRuns(line: string, readings: readonly PdfGlyphReading[] | undefined, minimum: number) {
  if (!minimum || !readings || readings.length < minimum) return line;
  const glyphs = readings.filter(glyph => glyph.reason === 'unresolved-font-code');
  if (glyphs.length < minimum) return line;
  const markers: number[] = [];
  for (let at = line.indexOf(UNKNOWN_SYMBOL); at >= 0; at = line.indexOf(UNKNOWN_SYMBOL, at + UNKNOWN_SYMBOL.length)) markers.push(at);
  if (markers.length !== glyphs.length) return line;
  const parts: string[] = [];
  let cursor = 0;
  for (let start = 0; start < markers.length;) {
    let end = start + 1;
    for (; end < markers.length; end++) {
      const previous = glyphs[end - 1]!, next = glyphs[end]!;
      const a = previous.source, b = next.source;
      if (previous.sourceLine !== next.sourceLine || previous.reason !== 'unresolved-font-code'
        || previous.sourceOffsetUtf16 + previous.backendText.length !== next.sourceOffsetUtf16
        || a.fontId !== b.fontId || a.streamId !== b.streamId || a.invocation !== b.invocation || a.offset !== b.offset
        || markers[end - 1]! + UNKNOWN_SYMBOL.length !== markers[end]) break;
    }
    if (end - start >= minimum && end > start + 1) {
      parts.push(line.slice(cursor, markers[start]), '[' + (end - start) + ' unknown symbols]');
      cursor = markers[end - 1]! + UNKNOWN_SYMBOL.length;
    }
    start = end;
  }
  return cursor ? parts.join('') + line.slice(cursor) : line;
}

export function pdfGlyphReadings(text: string, characters: readonly PdfiumCharacter[] | undefined): PdfGlyphReading[] {
  const byOffset = new Map<number, PdfGlyphFinding>();
  let offset = 0;
  for (const character of characters ?? []) {
    if (character.glyphFinding) byOffset.set(offset, character.glyphFinding);
    offset += character.text.length;
  }
  if (!byOffset.size) return [];
  const readings: PdfGlyphReading[] = [];
  for (const { offset, line } of sourceScalars(text)) {
    const finding = byOffset.get(offset);
    if (finding) readings.push({ ...finding, sourceLine: line, sourceOffsetUtf16: offset });
  }
  return readings;
}
