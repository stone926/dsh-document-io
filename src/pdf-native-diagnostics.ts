import { describeFontPuaConflict } from './font-pua-diagnostics.js';
import type { PdfLayoutAudit } from './pdf-native-layout.js';
import type { PdfPuaAudit, PuaMapping } from './pdf-native-pua.js';
import { isPdfWhitespace } from './pdf-native-source.js';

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

export function pdfPuaConflictAlert(mappings: readonly Pick<PuaMapping, 'conflict' | 'sourceCodepoint'>[]): PdfDiagnosticAlert | undefined {
  let first: Pick<PuaMapping, 'conflict' | 'sourceCodepoint'> | undefined, count = 0;
  for (const mapping of mappings) {
    if (!mapping.conflict) continue;
    first ??= mapping;
    count++;
  }
  if (!first?.conflict) return;
  const params = describeFontPuaConflict(first.conflict);
  return { code: PDF_PUA_CONFLICT_CODE, count, message: `Font mappings disagree for ${first.sourceCodepoint}. Reading uses ${params.selected}. Other candidates include ${params.alternatives}.`,
    params };
}

export function pdfPageDiagnostics(text: string, page: number, pua: PdfPuaAudit, layout: PdfLayoutAudit, unicodeMappingErrors: number,
  declarationIssues?: PdfDeclarationIssues, declaredEmpty = false, decodedControlOffsets?: ReadonlySet<number>) {
  const counts: PdfCharacterCounts = { characters: 0, nonWhitespaceCharacters: 0, replacementCharacters: 0,
    privateUseCharacters: pua.rawPrivateUseCharacters, controlCharacters: 0, directionControls: 0, noncharacters: 0,
    unicodeMappingErrors, decodedPrivateUseCharacters: pua.decodedPrivateUseCharacters, unresolvedPrivateUseCharacters: pua.unresolvedPrivateUseCharacters };
  let offset = 0;
  for (const character of text) {
    const start = offset;
    offset += character.length;
    counts.characters++;
    if (!isPdfWhitespace(character)) counts.nonWhitespaceCharacters++;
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
  const semanticQuality: PdfSemanticQuality = alerts.length ? 'known-loss' : 'not-verified';
  if (counts.directionControls) alerts.push({ code: 'PDF_DIRECTION_CONTROLS', severity: 'info', count: counts.directionControls,
    message: 'Direction controls in the page reading appear as \\uXXXX escapes.' });
  if (counts.decodedPrivateUseCharacters) alerts.push({ code: 'SYMBOL_PUA_DECODED', severity: 'info',
    message: 'Private-use characters were decoded using source font evidence. The raw text and mapping evidence are retained.' });
  const conflict = pdfPuaConflictAlert(pua.mappings);
  if (conflict) alerts.push(conflict);
  if (declarationIssues) alerts.push({ code: 'PDF_DECLARATION_COVERAGE', severity: 'info',
    message: declarationIssues.sourceInspectionUnavailable
      ? 'Source declaration inspection was unavailable for this page. The reading uses the native extraction.'
      : 'Some text declarations could not be independently located. The page diagnostics give the extent of declaration coverage.' });
  return { page, semanticQuality, counts, alerts, pua, layout, ...(declarationIssues && { declarationIssues }) };
}
