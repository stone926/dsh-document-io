import type { PdfiumPage } from './pdfium-engine.js';
import { FONT_PUA_ALGORITHM } from './font-pua.js';
import { FONT_PUA_RULES, selectFontPuaCandidate } from './font-pua-policy.js';
import { pdfLockedFontTable, pdfLockedPuaCandidate, type PdfSelectedPuaProof } from './pdf-native-pua-evidence.js';
import { PDFIUM_MAX_EMBEDDED_FONT_BYTES } from './pdfium-engine-font.js';
import { sourceScalars } from './pdf-native-source.js';
import { hasPua, isPua, symbolFontMapIdentities, symbolMarker } from './symbol-maps.js';

export const PDF_PUA_POLICY_VERSION = 'pdf-font-pua-v4';
const MAX_AUDIT_CHARACTERS = 100_000;
const SCOPE = 'source glyph and embedded font or declared font and locked table';

export function pdfPuaPolicy() {
  return { version: PDF_PUA_POLICY_VERSION, admission: 'exact page character reconstruction and source text object',
    embeddedResolver: FONT_PUA_ALGORITHM, candidateOrder: FONT_PUA_RULES,
    mappingScope: SCOPE, unresolved: 'visible-codepoint-marker; raw-source-preserved', maxEmbeddedFontBytes: PDFIUM_MAX_EMBEDDED_FONT_BYTES,
    maxAuditCharacters: MAX_AUDIT_CHARACTERS, maps: symbolFontMapIdentities() };
}

interface PuaPosition { sourceOffsetUtf16: number; sourceLine: number; sourceCodepoint: string }
interface MappingContext { pageTextObjectId: number; mappingScope: typeof SCOPE }
type MappingEvidence = MappingContext & PdfSelectedPuaProof;
export type PuaMapping = PuaPosition & MappingEvidence;
export const PDF_PUA_MARKER_REASONS = ['character-text-does-not-exactly-match-native-text', 'no-admitted-declared-font-mapping',
  'embedded-font-notdef', 'unverified-simple-font-encoding', 'unverified-embedded-font-glyph'] as const;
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
  const { textObjectIndex, generated, sourcePua, font, unicodeMapError } = character;
  if (generated || character.text !== String.fromCodePoint(point) || textObjectIndex === undefined
    || !Number.isSafeInteger(textObjectIndex) || textObjectIndex <= 0) return;
  const bound = sourcePua?.sourceText === character.text ? sourcePua : undefined;
  if (bound && 'reason' in bound) return { reason: bound.reason };
  if ((character.cffGlyphCheck || font?.embedded && font.embeddedFontFormat === 'cff') && !bound?.candidates.length) {
    return { reason: 'unverified-embedded-font-glyph' };
  }
  const table = pdfLockedFontTable(font);
  const label = font && table && !unicodeMapError ? pdfLockedPuaCandidate(font, table, point, 'declared-font-map') : undefined;
  if (label && character.simpleLockedFontCheck && !bound?.candidates.length) return { reason: 'unverified-simple-font-encoding' };
  const result = selectFontPuaCandidate([...(bound?.candidates ?? []), ...(label ? [label] : [])], bound?.countOmittedAlternatives);
  if (!result) return;
  const { selected: { text, evidence, preference, ...description }, conflict } = result;
  const source = description.rule === 'declared-font-map' ? undefined : bound?.source;
  return { ...evidence, ...description, ...(source && { source }), decoded: text,
    ...(conflict && { conflict }), pageTextObjectId: textObjectIndex, mappingScope: SCOPE };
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
