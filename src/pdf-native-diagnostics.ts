import { describeFontPuaConflict } from './font-pua-diagnostics.js';
import type { PdfLayoutAudit } from './pdf-native-layout.js';
import type { PdfPuaAudit, PuaMapping } from './pdf-native-pua.js';
import { isPdfWhitespace } from './pdf-native-source.js';
import type { PdfGlyphReading } from './pdf-native-glyph-readings.js';

const GLYPH_CONTROL = /[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/u;
const DIRECTION_CONTROL = /[\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069]/u;
const NONCHARACTER = /[\ufffe\uffff]/u;
const SURROGATE = /[\ud800-\udfff]/u;
const UNSAFE = new RegExp([GLYPH_CONTROL, DIRECTION_CONTROL, NONCHARACTER, SURROGATE].map(pattern => pattern.source).join('|'), 'u');
const ESCAPED = new RegExp(UNSAFE, 'gu');

export const hasInvalidUtf16 = (text: string) => SURROGATE.test(text);
export const hasUnescapedPdfControls = (text: string) => UNSAFE.test(text);

export function escapePdfControls(text: string): string {
  return text.replace(ESCAPED, character => `\\u${character.charCodeAt(0).toString(16).padStart(4, '0')}`);
}

export interface PdfCharacterCounts {
  characters: number; nonWhitespaceCharacters: number; replacementCharacters: number; privateUseCharacters: number;
  controlCharacters: number; directionControls: number; noncharacters: number; unicodeMappingErrors: number;
  decodedPrivateUseCharacters: number; unresolvedPrivateUseCharacters: number;
}
export interface PdfDiagnosticAlert { code: string; message: string; count?: number; severity?: 'info'; params?: Record<string, string | number> }
export type PdfSemanticQuality = 'known-loss' | 'not-verified';

export interface PdfDeclarationIssues {
  unboundActualText: number; unboundTextShows: number; budgetExceeded?: true;
  sourceInspectionUnavailable?: true; structureInspectionUnavailable?: true;
}

export const PDF_PUA_CONFLICT_CODE = 'SYMBOL_PUA_CONFLICT';

type PuaConflictMapping = Pick<PuaMapping, 'conflict' | 'sourceCodepoint' | 'recovery'>;

export function pdfPuaConflictAlert(mappings: readonly PuaConflictMapping[]): PdfDiagnosticAlert | undefined {
  let first: PuaConflictMapping | undefined, count = 0;
  for (const mapping of mappings) {
    if (!mapping.conflict || mapping.recovery?.derivation === 'heuristic') continue;
    first ??= mapping;
    count++;
  }
  if (!first?.conflict) return;
  const params = describeFontPuaConflict(first.conflict);
  return { code: PDF_PUA_CONFLICT_CODE, count, message: `Font mappings disagree for ${first.sourceCodepoint}. Reading uses ${params.selected}. Other candidates include ${params.alternatives}.`,
    params };
}

export function pdfPageDiagnostics(text: string, page: number, pua: PdfPuaAudit, layout: PdfLayoutAudit, unicodeMappingErrors: number,
  declarationIssues?: PdfDeclarationIssues, declaredEmpty = false, decodedControlOffsets?: ReadonlySet<number>,
  glyphReadings: readonly PdfGlyphReading[] = []) {
  const counts: PdfCharacterCounts = { characters: 0, nonWhitespaceCharacters: 0, replacementCharacters: 0,
    privateUseCharacters: pua.rawPrivateUseCharacters, controlCharacters: 0, directionControls: 0, noncharacters: 0,
    unicodeMappingErrors, decodedPrivateUseCharacters: pua.decodedPrivateUseCharacters, unresolvedPrivateUseCharacters: pua.unresolvedPrivateUseCharacters };
  const unresolvedGlyphOffsets = new Set(glyphReadings.flatMap(glyph => glyph.reason === 'unresolved-font-code' ? [glyph.sourceOffsetUtf16] : []));
  let offset = 0;
  for (const character of text) {
    const start = offset;
    offset += character.length;
    counts.characters++;
    if (!isPdfWhitespace(character)) counts.nonWhitespaceCharacters++;
    if (unresolvedGlyphOffsets.has(start)) continue;
    if (character === '\ufffd') counts.replacementCharacters++;
    else if (GLYPH_CONTROL.test(character)) {
      if (!decodedControlOffsets?.has(start)) counts.controlCharacters++;
    }
    else if (DIRECTION_CONTROL.test(character)) counts.directionControls++;
    else if (NONCHARACTER.test(character)) counts.noncharacters++;
    else if (SURROGATE.test(character)) counts.unicodeMappingErrors++;
  }
  const alerts: PdfDiagnosticAlert[] = [];
  if (!counts.nonWhitespaceCharacters && !declaredEmpty) alerts.push({ code: 'PDF_NO_NATIVE_TEXT',
    message: 'The native text layer is empty. Inspect the page image for visual content.' });
  const losses: [number, string, string][] = [
    [counts.replacementCharacters, 'PDF_REPLACEMENT_CHARACTERS', 'Replacement characters are present in the page reading. Verify the page image.'],
    [counts.unresolvedPrivateUseCharacters, 'SYMBOL_PUA_UNMAPPED', 'Private-use characters without admitted font mappings appear as code-point markers. Verify the page image.'],
    [counts.controlCharacters, 'PDF_CONTROL_CHARACTERS', 'Control characters in the page reading appear as \\uXXXX escapes. Inspect the page image and available source declarations.'],
    [counts.noncharacters, 'PDF_NONCHARACTERS', 'Unicode noncharacters in the page reading appear as \\uXXXX escapes. Verify the page image.'],
    [counts.unicodeMappingErrors, 'PDF_UNICODE_MAPPING_ERRORS', 'The native text backend encountered invalid or missing Unicode mappings. Verify the page image.'],
  ];
  for (const [count, code, message] of losses) if (count) alerts.push({ count, code, message });
  if (glyphReadings.length) alerts.push({ code: 'PDF_FONT_ENCODING_UNVERIFIED', count: glyphReadings.length,
    message: 'Some text positions have unresolved font codes or questionable Unicode declarations. Verify the page image and source map.' });
  const semanticQuality: PdfSemanticQuality = alerts.length ? 'known-loss' : 'not-verified';
  if (counts.directionControls) alerts.push({ code: 'PDF_DIRECTION_CONTROLS', severity: 'info', count: counts.directionControls,
    message: 'Direction controls in the page reading appear as \\uXXXX escapes.' });
  if (pua.mappings.some(mapping => mapping.recovery?.derivation !== 'heuristic')) alerts.push({ code: 'SYMBOL_PUA_DECODED', severity: 'info',
    message: 'Private-use characters were decoded using source font evidence. The raw text and mapping evidence are retained.' });
  const conflict = pdfPuaConflictAlert(pua.mappings);
  if (conflict) alerts.push(conflict);
  if (declarationIssues) alerts.push({ code: 'PDF_DECLARATION_COVERAGE', severity: 'info',
    message: declarationIssues.sourceInspectionUnavailable
      ? 'Source declaration inspection was unavailable for this page. The reading uses the native extraction.'
      : 'Some text declarations could not be independently located. The page diagnostics give the extent of declaration coverage.' });
  return { page, semanticQuality, counts, alerts, pua, layout, ...(declarationIssues && { declarationIssues }),
    ...(glyphReadings.length && { glyphReadings }) };
}
