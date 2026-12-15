import type { FontPuaCandidate, FontPuaConflict, FontPuaRule } from '../font/font-pua-policy.js';
import type { PdfGlyphSource } from './pdf-native-declaration-reading.js';
import type { PdfCffGlyphEvidence, PdfCidGlyphSource } from './pdf-native-embedded-font.js';
import { withoutPdfFontSubset, type PdfiumFontEvidence } from './pdfium-engine-font.js';
import { decodeSymbol, symbolFontTable, type SymbolFontTable } from '../font/symbol-maps.js';
import type { RecoveryAssessment } from '../recovery-policy.js';

type PdfPuaProof = {
  sourceFont: string; baseFont: string; embedded: boolean; basis: string;
  embeddedFontName?: string; embeddedFontSha256?: string;
  fontProgramId?: string; programOffset?: number; canonicalFont?: string;
  mapVersion?: string; mapSha256?: string; encodingReduction?: string; component?: true;
} & Partial<PdfCidGlyphSource & Pick<PdfCffGlyphEvidence, 'cffGlyphId' | 'cffEncoding'>>;

export type PdfPuaCandidate = FontPuaCandidate<PdfPuaProof>;
export type PdfBoundPuaFailure = 'embedded-font-notdef' | 'unverified-embedded-font-glyph' | 'unverified-simple-font-encoding';
export type PdfPuaGlyphHypotheses = { reason: PdfBoundPuaFailure; glyphName?: string } |
  { candidates: readonly PdfPuaCandidate[]; countOmittedAlternatives?: (selectedText: string) => number };
export type PdfSourcePua = PdfPuaGlyphHypotheses & { sourceText: string; source?: PdfGlyphSource };

export type PdfSelectedPuaProof = PdfPuaProof & {
  rule: FontPuaRule; decoded: string; source?: PdfGlyphSource; glyphId?: number; glyphName?: string; mappedByte?: number; conflict?: FontPuaConflict;
  recovery?: RecoveryAssessment;
};

export function pdfLockedFontTable(font: PdfiumFontEvidence | undefined): SymbolFontTable | undefined {
  if (!font) return;
  const name = withoutPdfFontSubset(font.sourceFont), table = symbolFontTable(name);
  if (!table || / regular$/i.test(name) || name !== withoutPdfFontSubset(font.baseFont)) return;
  if (font.embedded && (font.embeddedFontFormat === 'cff' || symbolFontTable(withoutPdfFontSubset(font.embeddedFontName)) !== table
    || !/^[a-f0-9]{64}$/.test(font.embeddedFontSha256))) return;
  return table;
}

export function pdfLockedPuaCandidate(font: PdfiumFontEvidence, table: SymbolFontTable, code: number,
  rule: 'source-symbol-byte' | 'declared-font-map', sourceProof?: Partial<PdfPuaProof>): PdfPuaCandidate | undefined {
  const [text, details] = decodeSymbol(table.name, code.toString(16));
  if (!text || typeof details.mappedByte !== 'number' || typeof details.encodingReduction !== 'string') return;
  return { rule, text, admission: rule === 'source-symbol-byte' ? 'normative-decoding' : 'conventional-mapping', mappedByte: details.mappedByte,
    ...(typeof details.glyphName === 'string' && { glyphName: details.glyphName }),
    ...(sourceProof?.glyphId !== undefined && { glyphId: sourceProof.glyphId }), evidence: {
      ...font, canonicalFont: table.name, mapVersion: table.evidence.mapVersion!, mapSha256: table.evidence.mapSha256!,
      basis: table.evidence.source!, encodingReduction: details.encodingReduction,
      ...(details.component === true && { component: true }), ...sourceProof,
    } };
}
