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

export function pdfUnknownGlyphMarker(sourceCode: string): string {
  return `[unresolved font code 0x${sourceCode}]`;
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
