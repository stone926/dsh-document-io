import type { PdfiumPage } from './pdfium-engine.js';
import { FONT_PUA_ALGORITHM } from './font-pua.js';
import type { PdfEmbeddedPuaEvidence } from './pdf-native-embedded-font.js';
import { PDFIUM_MAX_EMBEDDED_FONT_BYTES } from './pdfium-engine-font.js';
import { sourceScalars } from './pdf-native-source.js';
import { decodeSymbol, hasPua, isPua, symbolFontMapIdentities, symbolFontTable, symbolMarker } from './symbol-maps.js';

export const PDF_PUA_POLICY_VERSION = 'pdf-font-pua-v3';
const MAX_AUDIT_CHARACTERS = 100_000;
const SCOPE = 'source glyph and embedded font or declared font and locked table';
const withoutSubset = (name: string): string => name.replace(/^[A-Z]{6}\+/, '');

export function pdfPuaPolicy() {
  return { version: PDF_PUA_POLICY_VERSION, admission: 'exact page character reconstruction and source text object',
    embeddedResolver: FONT_PUA_ALGORITHM,
    mappingScope: SCOPE, unresolved: 'visible-codepoint-marker; raw-source-preserved', maxEmbeddedFontBytes: PDFIUM_MAX_EMBEDDED_FONT_BYTES,
    maxAuditCharacters: MAX_AUDIT_CHARACTERS, maps: symbolFontMapIdentities() };
}

interface PuaPosition { sourceOffsetUtf16: number; sourceLine: number; sourceCodepoint: string }
interface LockedPuaEvidence {
  decoded: string; sourceFont: string; baseFont: string; canonicalFont: string;
  embedded: boolean; embeddedFontName?: string; embeddedFontSha256?: string;
  mappedByte: number; mapVersion: string; mapSha256: string; basis: string; encodingReduction: string;
  glyphName?: string; component?: true;
}
interface MappingContext { pageTextObjectId: number; mappingScope: typeof SCOPE }
type MappingEvidence = MappingContext & (LockedPuaEvidence | (PdfEmbeddedPuaEvidence & { embedded: true }));
export type PuaMapping = PuaPosition & MappingEvidence;
export const PDF_PUA_MARKER_REASONS = ['character-text-does-not-exactly-match-native-text', 'no-admitted-declared-font-mapping',
  'conflicting-embedded-glyph-evidence', 'conflicting-embedded-and-locked-font-evidence', 'embedded-font-notdef',
  'conflicting-simple-font-encoding', 'unverified-simple-font-encoding', 'conflicting-embedded-symbol-byte'] as const;
type PdfPuaMarkerReason = (typeof PDF_PUA_MARKER_REASONS)[number];
export interface PuaMarker extends PuaPosition { marker: string; reason: PdfPuaMarkerReason }
export interface PdfPuaAudit {
  policy: typeof PDF_PUA_POLICY_VERSION; mappingScope: typeof SCOPE; rawPrivateUseCharacters: number;
  decodedPrivateUseCharacters: number; unresolvedPrivateUseCharacters: number;
  mappings: PuaMapping[]; unmapped: PuaMarker[]; unmappedMarkers: PuaMarker[];
  reason?: 'pua-audit-budget' | 'character-text-does-not-exactly-match-native-text';
}

export function decodePdfPuaFragment(text: string, sourceOffset: number, decoded: ReadonlyMap<number, string>): string {
  if (!hasPua(text)) return text;
  const output: string[] = [];
  for (const { character, offset } of sourceScalars(text)) {
    output.push(isPua(character) ? decoded.get(sourceOffset + offset) ?? symbolMarker(character.codePointAt(0)!) : character);
  }
  return output.join('');
}

function mappingEvidence(character: PdfiumPage['characters'][number], point: number): MappingEvidence | { reason: PdfPuaMarkerReason } | undefined {
  const { textObjectIndex, generated, sourcePua } = character;
  if (generated || textObjectIndex === undefined || !Number.isSafeInteger(textObjectIndex) || textObjectIndex <= 0) return;
  const locked = lockedMappingEvidence(character, point, textObjectIndex);
  if (sourcePua && sourcePua.sourceText === String.fromCodePoint(point)) {
    const { sourceText, glyphSymbolByte, ...proof } = sourcePua;
    if ('reason' in proof) return proof;
    if (locked && glyphSymbolByte !== undefined && glyphSymbolByte !== locked.mappedByte) return { reason: 'conflicting-embedded-symbol-byte' };
    if (!('decoded' in proof)) return locked;
    if (locked && locked.decoded !== proof.decoded) return { reason: 'conflicting-embedded-and-locked-font-evidence' };
    return { ...proof, embedded: true, pageTextObjectId: textObjectIndex, mappingScope: SCOPE };
  }
  if (locked && character.simpleLockedFontCheck) return { reason: 'unverified-simple-font-encoding' };
  return locked;
}

function lockedMappingEvidence(character: PdfiumPage['characters'][number], point: number,
  textObjectIndex: number): (MappingContext & LockedPuaEvidence) | undefined {
  const { font, unicodeMapError } = character;
  if (!font || unicodeMapError) return;
  const fontName = withoutSubset(font.sourceFont);
  const table = symbolFontTable(fontName);
  if (!table || / regular$/i.test(fontName) || fontName !== withoutSubset(font.baseFont)) return;
  if (font.embedded && (symbolFontTable(withoutSubset(font.embeddedFontName)) !== table || !/^[a-f0-9]{64}$/.test(font.embeddedFontSha256))) return;
  const [decoded, proof] = decodeSymbol(table.name, point.toString(16));
  if (!decoded || typeof proof.mappedByte !== 'number' || typeof proof.encodingReduction !== 'string') return;
  return { decoded, sourceFont: font.sourceFont, baseFont: font.baseFont, pageTextObjectId: textObjectIndex,
    canonicalFont: table.name, embedded: font.embedded,
    ...(font.embedded ? { embeddedFontName: font.embeddedFontName, embeddedFontSha256: font.embeddedFontSha256 } : {}),
    mappedByte: proof.mappedByte, mapVersion: table.evidence.mapVersion!, mapSha256: table.evidence.mapSha256!,
    basis: table.evidence.source!, encodingReduction: proof.encodingReduction,
    ...(typeof proof.glyphName === 'string' ? { glyphName: proof.glyphName, component: true as const } : {}), mappingScope: SCOPE };
}

export function decodePdfPua(text: string, characters: PdfiumPage['characters'] | undefined): { text: string; audit: PdfPuaAudit } {
  const markers: PuaMarker[] = [];
  const audit: PdfPuaAudit = { policy: PDF_PUA_POLICY_VERSION, rawPrivateUseCharacters: 0, decodedPrivateUseCharacters: 0,
    unresolvedPrivateUseCharacters: 0, mappings: [], unmapped: markers, unmappedMarkers: markers, mappingScope: SCOPE };
  if (!hasPua(text)) return { text, audit };
  for (const character of text) if (isPua(character)) audit.rawPrivateUseCharacters++;
  audit.unresolvedPrivateUseCharacters = audit.rawPrivateUseCharacters;
  if (audit.rawPrivateUseCharacters > MAX_AUDIT_CHARACTERS) {
    audit.reason = 'pua-audit-budget';
    return { text: Array.from(text, character => isPua(character) ? symbolMarker(character.codePointAt(0)!) : character).join(''), audit };
  }
  const missingCharacters = characters ? undefined : 'character-text-does-not-exactly-match-native-text';
  if (missingCharacters) audit.reason = missingCharacters;
  const glyphs = new Map<number, PdfiumPage['characters'][number]>();
  let cursor = 0;
  for (const record of characters ?? []) {
    for (const character of record.text) {
      if (isPua(character)) glyphs.set(cursor, record);
      cursor += character.length;
    }
  }
  const output: string[] = [];
  let start = 0;
  for (const { character, offset, line } of sourceScalars(text)) {
    if (!isPua(character)) continue;
    const point = character.codePointAt(0)!;
    const marker = symbolMarker(point);
    const location = { sourceOffsetUtf16: offset, sourceLine: line, sourceCodepoint: marker.slice(1, -1) };
    const glyph = glyphs.get(offset);
    const outcome = glyph && mappingEvidence(glyph, point);
    const evidence = outcome && 'decoded' in outcome ? outcome : undefined;
    if (evidence) audit.mappings.push({ ...location, ...evidence });
    else markers.push({ ...location, marker, reason: missingCharacters ?? (outcome && 'reason' in outcome ? outcome.reason : 'no-admitted-declared-font-mapping') });
    output.push(text.slice(start, offset), evidence?.decoded ?? marker);
    start = offset + character.length;
  }
  output.push(text.slice(start));
  audit.decodedPrivateUseCharacters = audit.mappings.length;
  audit.unresolvedPrivateUseCharacters -= audit.mappings.length;
  return { text: output.join(''), audit };
}
