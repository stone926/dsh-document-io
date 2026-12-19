import type { PdfiumPage } from './pdfium-engine.js';
import { decideFontPuaCandidate, FONT_PUA_RULES, type FontPuaCandidateDescription } from '../font/font-pua-policy.js';
import { pdfLockedFontTable, pdfLockedPuaCandidate, type PdfSelectedPuaProof } from './pdf-native-pua-evidence.js';
import { PDFIUM_MAX_EMBEDDED_FONT_BYTES } from './pdfium-engine-font.js';
import { sourceScalars } from './pdf-native-source.js';
import { hasPua, isPua, symbolFontMapIdentities, symbolMarker } from '../font/symbol-maps.js';
import { currentRecoveryMode, type RecoveryMode } from '../recovery-policy.js';
import type { PdfGlyphSource } from './pdf-native-declaration-reading.js';
import { pdfUnknownGlyphMarker, type PdfGlyphReading } from './pdf-native-glyph-readings.js';

const MAX_AUDIT_CHARACTERS = 100_000;
const SCOPE = 'source glyph and embedded font or declared font and locked table';

export function pdfPuaPolicy(mode: RecoveryMode = currentRecoveryMode()) {
  return { admission: 'exact page character reconstruction and source text object',
    recoveryMode: mode, candidateRules: FONT_PUA_RULES,
    mappingScope: SCOPE, unresolved: 'visible-codepoint-marker; raw-source-preserved', maxEmbeddedFontBytes: PDFIUM_MAX_EMBEDDED_FONT_BYTES,
    maxAuditCharacters: MAX_AUDIT_CHARACTERS, maps: symbolFontMapIdentities() };
}

interface PuaPosition { sourceOffsetUtf16: number; sourceLine: number; sourceCodepoint: string }
interface MappingContext { pageTextObjectId: number; mappingScope: typeof SCOPE }
type MappingEvidence = MappingContext & PdfSelectedPuaProof;
export type PuaMapping = PuaPosition & MappingEvidence;
export const PDF_PUA_MARKER_REASONS = ['character-text-does-not-exactly-match-native-text', 'no-admitted-declared-font-mapping',
  'embedded-font-notdef', 'unverified-simple-font-encoding', 'unverified-embedded-font-glyph', 'no-admitted-glyph-candidate'] as const;
type PdfPuaMarkerReason = (typeof PDF_PUA_MARKER_REASONS)[number];
export interface PuaMarker extends PuaPosition {
  marker: string;
  reason: PdfPuaMarkerReason;
  source?: PdfGlyphSource;
  glyphNames?: string[];
  candidates?: FontPuaCandidateDescription[];
  omittedCandidates?: number;
}
export interface PdfPuaAudit {
  mappingScope: typeof SCOPE; rawPrivateUseCharacters: number;
  decodedPrivateUseCharacters: number; unresolvedPrivateUseCharacters: number;
  mappings: PuaMapping[]; unmapped: PuaMarker[]; unmappedMarkers: PuaMarker[];
  protectedOffsets?: number[];
  reason?: 'pua-audit-budget' | 'character-text-does-not-exactly-match-native-text';
}

export function decodePdfPuaFragment(text: string, sourceOffset: number, decoded: ReadonlyMap<number, string>): string {
  if (!decoded.size && !hasPua(text)) return text;
  const output: string[] = [];
  for (const { character, offset } of sourceScalars(text)) {
    output.push(decoded.get(sourceOffset + offset) ?? (isPua(character) ? symbolMarker(character.codePointAt(0)!) : character));
  }
  return output.join('');
}

export function pdfReadingReplacements(text: string, audit: Pick<PdfPuaAudit, 'mappings' | 'protectedOffsets'>,
  glyphs: readonly PdfGlyphReading[] = [], controls?: ReadonlyMap<number, string>): Map<number, string> {
  const decoded = new Map(controls);
  for (const mapping of audit.mappings) decoded.set(mapping.sourceOffsetUtf16, mapping.decoded);
  for (const offset of audit.protectedOffsets ?? []) decoded.set(offset, String.fromCodePoint(text.codePointAt(offset)!));
  for (const glyph of glyphs) {
    if (glyph.reason === 'unresolved-font-code') decoded.set(glyph.sourceOffsetUtf16, pdfUnknownGlyphMarker(glyph.source.sourceCode));
  }
  return decoded;
}

type UnresolvedMapping = Pick<PuaMarker, 'reason' | 'source' | 'glyphNames' | 'candidates' | 'omittedCandidates'>;

function mappingEvidence(character: PdfiumPage['characters'][number], point: number): MappingEvidence | UnresolvedMapping | undefined {
  const { textObjectIndex, generated, sourcePua, font, unicodeMapError } = character;
  if (generated || character.text !== String.fromCodePoint(point) || textObjectIndex === undefined
    || !Number.isSafeInteger(textObjectIndex) || textObjectIndex <= 0) return;
  const bound = sourcePua?.sourceText === character.text ? sourcePua : undefined;
  if (bound && 'reason' in bound) return { reason: bound.reason, source: bound.source,
    ...(bound.glyphName && { glyphNames: [bound.glyphName] }) };
  if ((character.cffGlyphCheck || font?.embedded && font.embeddedFontFormat === 'cff') && !bound?.candidates.length) {
    return { reason: 'unverified-embedded-font-glyph' };
  }
  const table = pdfLockedFontTable(font);
  const label = font && table && !font.embedded && !bound?.candidates.length && !unicodeMapError
    ? pdfLockedPuaCandidate(font, table, point, 'declared-font-map') : undefined;
  if (label && character.simpleLockedFontCheck && !bound?.candidates.length) return { reason: 'unverified-simple-font-encoding' };
  const result = decideFontPuaCandidate([...(bound?.candidates ?? []), ...(label ? [label] : [])], bound?.countOmittedAlternatives);
  if (result.selected === undefined) {
    if (!bound?.candidates.length && !result.candidates?.length) return;
    const glyphNames = [...new Set((bound?.candidates ?? []).flatMap(candidate => candidate.glyphName ?? []))].slice(0, 8);
    return {
      reason: 'no-admitted-glyph-candidate',
      ...(bound?.source && { source: bound.source }),
      ...(glyphNames.length && { glyphNames }),
      ...(result.candidates?.length && { candidates: result.candidates }),
      ...(result.omittedCandidates && { omittedCandidates: result.omittedCandidates }),
    };
  }
  const { selected: { text, evidence, preference, admission, support, blocked, blocksStrict, ...description }, conflict, recovery } = result;
  const source = description.rule === 'declared-font-map' ? undefined : bound?.source;
  return { ...evidence, ...description, ...(source && { source }), decoded: text, recovery,
    ...(conflict && { conflict }), pageTextObjectId: textObjectIndex, mappingScope: SCOPE };
}

export function decodePdfPua(text: string, characters: PdfiumPage['characters'] | undefined): { text: string; audit: PdfPuaAudit } {
  const markers: PuaMarker[] = [];
  const audit: PdfPuaAudit = { rawPrivateUseCharacters: 0, decodedPrivateUseCharacters: 0,
    unresolvedPrivateUseCharacters: 0, mappings: [], unmapped: markers, unmappedMarkers: markers, mappingScope: SCOPE };
  if (!hasPua(text)) return { text, audit };
  for (const character of text) if (isPua(character)) audit.rawPrivateUseCharacters++;
  const missingCharacters = characters ? undefined : 'character-text-does-not-exactly-match-native-text';
  const budgetExceeded = audit.rawPrivateUseCharacters > MAX_AUDIT_CHARACTERS;
  if (budgetExceeded) audit.reason = 'pua-audit-budget';
  else if (missingCharacters) audit.reason = missingCharacters;
  const glyphs = new Map<number, PdfiumPage['characters'][number]>();
  const protectedOffsets: number[] = [];
  let cursor = 0;
  for (const record of characters ?? []) {
    for (const character of record.text) {
      if (isPua(character)) {
        if (record.actualText) protectedOffsets.push(cursor);
        else if (!budgetExceeded) glyphs.set(cursor, record);
      }
      cursor += character.length;
    }
  }
  if (protectedOffsets.length) audit.protectedOffsets = protectedOffsets;
  const output: string[] = [];
  let start = 0;
  let protectedIndex = 0;
  for (const { character, offset, line } of sourceScalars(text)) {
    if (!isPua(character)) continue;
    if (offset === protectedOffsets[protectedIndex]) { protectedIndex++; continue; }
    const point = character.codePointAt(0)!;
    const marker = symbolMarker(point);
    const location = { sourceOffsetUtf16: offset, sourceLine: line, sourceCodepoint: marker.slice(1, -1) };
    const glyph = glyphs.get(offset);
    const outcome = glyph && mappingEvidence(glyph, point);
    const evidence = outcome && 'decoded' in outcome ? outcome : undefined;
    if (evidence) audit.mappings.push({ ...location, ...evidence });
    else if (!budgetExceeded) markers.push({ ...location, marker, ...(outcome && 'reason' in outcome ? outcome
      : { reason: missingCharacters ?? 'no-admitted-declared-font-mapping' }) });
    output.push(text.slice(start, offset), evidence?.decoded ?? marker);
    start = offset + character.length;
  }
  output.push(text.slice(start));
  audit.decodedPrivateUseCharacters = audit.mappings.length;
  audit.unresolvedPrivateUseCharacters = audit.rawPrivateUseCharacters - audit.mappings.length - protectedOffsets.length;
  return { text: output.join(''), audit };
}
