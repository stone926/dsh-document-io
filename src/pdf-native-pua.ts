import type { PdfiumPage } from './pdfium-engine.js';
import { PDFIUM_MAX_EMBEDDED_FONT_BYTES } from './pdfium-engine-font.js';
import { sourceScalars } from './pdf-native-source.js';
import { decodeSymbol, hasPua, isPua, symbolFontMapIdentities, symbolFontTable, symbolMarker } from './symbol-maps.js';

const POLICY_VERSION = 'pdf-font-pua-v2';
const MAX_AUDIT_CHARACTERS = 100_000;
const SCOPE = 'font declaration + locked table; visual not independently verified';
const withoutSubset = (name: string): string => name.replace(/^[A-Z]{6}\+/, '');

export function pdfPuaPolicy() {
  return { version: POLICY_VERSION, admission: 'exact whole-page character-text reconstruction + exact declared font alias + source text object',
    mappingScope: SCOPE, unresolved: 'visible-codepoint-marker; raw-source-preserved', maxEmbeddedFontBytes: PDFIUM_MAX_EMBEDDED_FONT_BYTES,
    maxAuditCharacters: MAX_AUDIT_CHARACTERS, maps: symbolFontMapIdentities() };
}

interface PuaPosition { sourceOffsetUtf16: number; sourceLine: number; sourceCodepoint: string }
export interface PuaMapping extends PuaPosition {
  decoded: string; sourceFont: string; baseFont: string; pageTextObjectId: number; canonicalFont: string;
  embedded: boolean; embeddedFontName?: string; embeddedFontSha256?: string;
  mappedByte: number; mapVersion: string; mapSha256: string; basis: string; encodingReduction: string;
  glyphName?: string; component?: true; mappingScope: typeof SCOPE;
}
export interface PuaMarker extends PuaPosition { marker: string; reason: string }
export interface PdfPuaAudit {
  policy: typeof POLICY_VERSION; mappingScope: typeof SCOPE; rawPrivateUseCharacters: number;
  decodedPrivateUseCharacters: number; unresolvedPrivateUseCharacters: number;
  mappings: PuaMapping[]; unmapped: PuaMarker[]; unmappedMarkers: PuaMarker[]; reason?: string;
}

export function decodePdfPuaFragment(text: string, sourceOffset: number, decoded: ReadonlyMap<number, string>): string {
  if (!hasPua(text)) return text;
  const output: string[] = [];
  for (const { character, offset } of sourceScalars(text)) {
    output.push(isPua(character) ? decoded.get(sourceOffset + offset) ?? symbolMarker(character.codePointAt(0)!) : character);
  }
  return output.join('');
}

function mappingEvidence(character: PdfiumPage['characters'][number], point: number): Omit<PuaMapping, keyof PuaPosition> | undefined {
  const { font, textObjectIndex, generated, unicodeMapError } = character;
  if (!font || generated || unicodeMapError || textObjectIndex === undefined || !Number.isSafeInteger(textObjectIndex) || textObjectIndex <= 0) return;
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
  const audit: PdfPuaAudit = { policy: POLICY_VERSION, rawPrivateUseCharacters: 0, decodedPrivateUseCharacters: 0,
    unresolvedPrivateUseCharacters: 0, mappings: [], unmapped: markers, unmappedMarkers: markers, mappingScope: SCOPE };
  if (!hasPua(text)) return { text, audit };
  for (const character of text) if (isPua(character)) audit.rawPrivateUseCharacters++;
  audit.unresolvedPrivateUseCharacters = audit.rawPrivateUseCharacters;
  if (audit.rawPrivateUseCharacters > MAX_AUDIT_CHARACTERS) {
    audit.reason = 'pua-audit-budget';
    return { text: Array.from(text, character => isPua(character) ? symbolMarker(character.codePointAt(0)!) : character).join(''), audit };
  }
  if (!characters) audit.reason = 'character-text-does-not-exactly-match-native-text';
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
    const evidence = glyph && mappingEvidence(glyph, point);
    if (evidence) audit.mappings.push({ ...location, ...evidence });
    else markers.push({ ...location, marker, reason: audit.reason ?? 'no-admitted-declared-font-mapping' });
    output.push(text.slice(start, offset), evidence?.decoded ?? marker);
    start = offset + character.length;
  }
  output.push(text.slice(start));
  audit.decodedPrivateUseCharacters = audit.mappings.length;
  audit.unresolvedPrivateUseCharacters -= audit.mappings.length;
  return { text: output.join(''), audit };
}
