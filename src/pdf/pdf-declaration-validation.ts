import { DocumentError } from '../errors.js';
import { PDFIUM_WRAP_HYPHEN, pdfDeclarationLines, pdfSourceLines, type PdfOffsetRange } from './pdf-native-source.js';
import { alignedUnderDot, sameMarkScope, type MarkEvidence } from './pdf-native-emphasis.js';
import { equivalentSymbol, type SymbolAlternative } from './pdf-native-alternate-symbol.js';
import type { ToUnicodeSource } from './pdf-native-declaration-reading.js';
import { braceText, type BraceEvidence } from './pdf-native-math-brace.js';
import { markText, type TrueTypeMark } from './pdf-native-truetype-marks.js';
import { winAnsiCharacter } from './pdf-native-truetype.js';
import { type1MathGlyphText } from './pdf-native-type1-encoding.js';
import { cffGlyphAdmission, cffGlyphText, type PdfCffGlyphEvidence } from './pdf-native-embedded-font.js';
import { currentRecoveryMode, type RecoveryMode } from '../recovery-policy.js';

const record = (value: unknown): value is Record<string, unknown> =>
  typeof value === 'object' && value !== null && !Array.isArray(value);
const natural = (value: unknown): value is number => typeof value === 'number' && Number.isSafeInteger(value) && value >= 0;
const range = (value: unknown): value is PdfOffsetRange =>
  Array.isArray(value) && value.length === 2 && natural(value[0]) && natural(value[1]) && value[0] <= value[1];
const objectPath = (value: unknown) => Array.isArray(value) && value.length > 0 && value.every(index => natural(index) && index > 0);
const identifier = (value: unknown): value is string => typeof value === 'string' && value.length > 0;

function requireEvidence(condition: unknown): asserts condition {
  if (!condition) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'PDF logical text declaration evidence is inconsistent.');
}

function boundary(text: string, offset: number) {
  return offset <= text.length && !(offset > 0 && /[\ud800-\udbff]/u.test(text[offset - 1]!)
    && offset < text.length && /[\udc00-\udfff]/u.test(text[offset]!));
}

export function validCffGlyphEvidence(evidence: Record<string, unknown>, text: unknown): boolean {
  return typeof text === 'string' && cffGlyphText(evidence.glyphName) === text
    && typeof evidence.fontProgramId === 'string' && /^[1-9]\d* \d+ R$/.test(evidence.fontProgramId)
    && typeof evidence.embeddedFontSha256 === 'string' && /^[0-9a-f]{64}$/.test(evidence.embeddedFontSha256)
    && natural(evidence.cffGlyphId) && evidence.cffGlyphId > 0 && evidence.cffGlyphId < 65535
    && typeof evidence.cffEncoding === 'string' && ['differences', 'pdf-base', 'cff-builtin'].includes(evidence.cffEncoding);
}

function validateSource(kind: unknown, source: unknown, text: string) {
  requireEvidence(record(source) && identifier(source.pageId));
  if (kind === 'ActualText') {
    requireEvidence(record(source.location) && range(source.showRange) && Array.isArray(source.objectPaths)
      && source.objectPaths.length > 0 && source.objectPaths.every(objectPath));
    requireEvidence(source.type === 'marked-content'
      ? identifier(source.location.streamId) && identifier(source.location.invocation) && natural(source.location.offset)
      : source.type === 'structure-tree' && identifier(source.location.structureId));
    const paint = source.paintRange;
    if (paint !== undefined) requireEvidence(record(paint) && identifier(paint.invocation)
      && natural(paint.start) && natural(paint.end) && paint.start < paint.end);
    if (source.mcids !== undefined) requireEvidence(Array.isArray(source.mcids) && source.mcids.every((item: unknown) =>
      record(item) && natural(item.id) && identifier(item.streamId) && identifier(item.invocation)));
  } else {
    requireEvidence(validPdfGlyphSource(source));
    if (kind === 'Type1Encoding') {
      requireEvidence(source.codeCount === 1 && source.sourceCode.length === 2 && natural(source.programOffset)
        && identifier(source.fontProgramId) && type1MathGlyphText(source.glyphName) === text);
    } else if (kind === 'CffEncoding') {
      requireEvidence(source.codeCount === 1 && source.sourceCode.length === 2 && validCffGlyphEvidence(source, text));
    } else if (kind === 'TrueTypeBrace') {
      requireEvidence(source.codeCount === 1 && source.sourceCode.length === 4 && natural(source.showIndex)
        && identifier(source.fontProgramId) && /^[1-9]\d* \d+ R$/u.test(source.fontProgramId)
        && identifier(source.embeddedFontSha256) && /^[0-9a-f]{64}$/u.test(source.embeddedFontSha256)
        && identifier(source.cmapId) && typeof source.declared === 'string');
      if (source.alternate !== undefined) validateSource('ActualText', source.alternate, source.declared);
      requireEvidence(braceText(source as unknown as BraceEvidence) === text);
    } else if (kind === 'TrueTypeMark') {
      requireEvidence(source.codeCount === 1 && source.sourceCode.length === 2
        && identifier(source.fontProgramId) && /^[1-9]\d* \d+ R$/u.test(source.fontProgramId)
        && identifier(source.embeddedFontSha256) && /^[0-9a-f]{64}$/u.test(source.embeddedFontSha256)
        && natural(source.glyphId) && source.glyphId > 0 && source.glyphId < 65535
        && (source.declared === undefined || typeof source.declared === 'string')
        && markText(source as unknown as TrueTypeMark) === text);
    } else if (kind === 'EmphasisMark') {
      const box = (b: unknown) => Array.isArray(b) && b.length === 4 && b.every(Number.isFinite);
      const nominal = winAnsiCharacter(Number.parseInt(source.sourceCode, 16));
      requireEvidence(!text && source.codeCount === 1 && source.sourceCode.length === 2 && nominal && /^[a-z0-9]$/iu.test(nominal)
        && source.shape === 'filled-circle' && validCffGlyphEvidence(source, nominal) && source.cffEncoding === 'pdf-base'
        && natural(source.showIndex) && identifier(source.cmapId) && natural(source.anchor) && box(source.anchorBox) && box(source.markBox)
        && Number.isFinite(source.em) && Number.isFinite(source.baselineGap));
      if (source.alternate !== undefined) {
        const alternate = source.alternate;
        requireEvidence(record(alternate) && typeof alternate.text === 'string' && alternate.text.length >= 2
          && alternate.text.length <= 64 && alternate.text === nominal.repeat(alternate.text.length));
        validateSource('ActualText', alternate.source, alternate.text);
      }
    } else if (kind === 'TrueTypeEncoding') {
      requireEvidence(identifier(source.cmapId) && source.encoding === 'WinAnsiEncoding'
        && source.issue === 'codespace-width-mismatch' && source.codespaceBytes === 2 && source.codeCount === text.length
        && source.sourceCode.length === 2 * text.length && typeof source.embedded === 'boolean');
      for (let i = 0; i < text.length; i++) {
        const byte = Number.parseInt(source.sourceCode.slice(2 * i, 2 * i + 2), 16);
        requireEvidence(winAnsiCharacter(byte) === text[i]);
      }
      if (source.embedded) {
        requireEvidence(identifier(source.fontProgramId) && /^[1-9]\d* \d+ R$/.test(source.fontProgramId)
          && identifier(source.embeddedFontSha256) && /^[0-9a-f]{64}$/.test(source.embeddedFontSha256)
          && Array.isArray(source.glyphIds) && source.glyphIds.length === text.length
          && source.glyphIds.every(id => natural(id) && id > 0 && id < 65535));
      } else requireEvidence(source.fontProgramId === undefined && source.embeddedFontSha256 === undefined && source.glyphIds === undefined);
    } else {
      requireEvidence(kind === 'ToUnicode' && identifier(source.cmapId));
      if (source.symbol !== undefined) {
        const s = source.symbol;
        requireEvidence(record(s) && natural(s.showIndex) && natural(s.glyphId) && identifier(s.baseFont) && identifier(s.text)
          && identifier(s.fontProgramId) && /^[1-9]\d* \d+ R$/u.test(s.fontProgramId)
          && identifier(s.embeddedFontSha256) && /^[0-9a-f]{64}$/u.test(s.embeddedFontSha256));
        validateSource('ActualText', s.source, s.text);
        requireEvidence(equivalentSymbol(source as unknown as ToUnicodeSource, s as unknown as SymbolAlternative) === text);
      }
    }
  }
}

export function validPdfGlyphSource(source: unknown): source is Record<string, unknown> & { sourceCode: string; codeCount: number } {
  return record(source) && identifier(source.pageId) && objectPath(source.objectPath) && identifier(source.streamId)
    && identifier(source.invocation) && natural(source.offset) && natural(source.stringIndex)
    && ['Tj', 'TJ', "'", '"'].includes(String(source.operator)) && identifier(source.fontId)
    && range(source.operandRange) && source.operandRange[0] < source.operandRange[1] && range(source.byteRange)
    && (source.operandStreamId === undefined || identifier(source.operandStreamId))
    && typeof source.sourceCode === 'string' && /^(?:[\da-f]{2})+$/i.test(source.sourceCode)
    && source.byteRange[1] - source.byteRange[0] === source.sourceCode.length / 2 && natural(source.codeCount)
    && source.codeCount > 0 && source.codeCount <= source.sourceCode.length / 2;
}

export function validatePdfDeclarationCoverage(issues: unknown, alerts: unknown[]) {
  const coverage = alerts.filter(alert => record(alert) && alert.code === 'PDF_DECLARATION_COVERAGE');
  if (issues === undefined) {
    requireEvidence(!coverage.length);
    return;
  }
  requireEvidence(record(issues) && natural(issues.unboundActualText) && natural(issues.unboundTextShows));
  const flags = [issues.budgetExceeded, issues.sourceInspectionUnavailable, issues.structureInspectionUnavailable];
  requireEvidence(flags.every(flag => flag === true || flag === undefined)
    && (issues.unboundActualText > 0 || issues.unboundTextShows > 0 || flags.includes(true))
    && coverage.length === 1 && record(coverage[0]) && coverage[0].severity === 'info');
}

function restoreWrapHyphens(text: string, wrapHyphenOffsets: unknown): { restored: string; offsets: number[] } {
  if (wrapHyphenOffsets === undefined) return { restored: text, offsets: [] };
  requireEvidence(Array.isArray(wrapHyphenOffsets) && wrapHyphenOffsets.length > 0);
  const offsets: number[] = [];
  let cursor = 0;
  let restored = '';
  for (let index = 0; index < wrapHyphenOffsets.length; index++) {
    const offset = wrapHyphenOffsets[index];
    requireEvidence(natural(offset) && offset < text.length && (index === 0 || offset > offsets[index - 1]!)
      && text[offset] === '-');
    offsets.push(offset);
    restored += text.slice(cursor, offset) + PDFIUM_WRAP_HYPHEN;
    cursor = offset + 1;
  }
  restored += text.slice(cursor);
  return { restored, offsets };
}

export function validPdfFontRecovery(value: unknown, mode: RecoveryMode): boolean {
  return record(value) && value.mode === mode && value.sourceLayer === 'original'
    && value.decision === 'accept' && (value.evidenceStatus === 'supported' || value.evidenceStatus === 'verified')
    && (value.derivation === 'normative-decoding' || value.derivation === 'conventional-mapping' || value.derivation === 'nominal-glyph-equivalence'
      || value.derivation === 'heuristic' && mode === 'heuristic');
}

export function validPdfCffRecovery(value: unknown, evidence: Record<string, unknown>, mode: RecoveryMode): boolean {
  return validPdfFontRecovery(value, mode) && record(value)
    && value.derivation === (cffGlyphAdmission(evidence as PdfCffGlyphEvidence) ?? 'heuristic');
}

export function validatePdfDeclarations(text: string, nativeText: unknown, declarations: unknown, wrapHyphenOffsets?: unknown,
  mode = currentRecoveryMode()) {
  const { restored, offsets } = restoreWrapHyphens(text, wrapHyphenOffsets);
  if (declarations === undefined) {
    requireEvidence(offsets.length ? nativeText === restored : nativeText === undefined);
    return;
  }
  requireEvidence(Array.isArray(declarations) && declarations.length > 0 && (nativeText === undefined || typeof nativeText === 'string'));
  const native = nativeText ?? text;
  let previousNative = 0, previousLogical = 0, wrapIndex = 0;
  const spans: { logicalRange: PdfOffsetRange }[] = [];
  for (const declaration of declarations) {
    requireEvidence(record(declaration) && range(declaration.nativeRange) && range(declaration.logicalRange));
    const [a, b] = declaration.nativeRange, [c, d] = declaration.logicalRange;
    while (wrapIndex < offsets.length && offsets[wrapIndex]! < c) wrapIndex++;
    requireEvidence(wrapIndex >= offsets.length || offsets[wrapIndex]! >= d);
    requireEvidence(previousNative <= a && previousLogical <= c && boundary(native, a) && boundary(native, b)
      && boundary(text, c) && boundary(text, d) && typeof declaration.text === 'string' && d - c === declaration.text.length
      && text.startsWith(declaration.text, c) && native.slice(previousNative, a) === restored.slice(previousLogical, c));
    validateSource(declaration.kind, declaration.source, declaration.text);
    if (declaration.kind === 'ToUnicode' && (declaration.source as ToUnicodeSource).symbol) {
      requireEvidence(native.slice(a, b) === declaration.text);
    }
    if (declaration.kind === 'EmphasisMark') {
      const mark = declaration.source as MarkEvidence;
      const nominal = mark.alternate?.text ?? cffGlyphText(mark.glyphName);
      requireEvidence((!mark.alternate || sameMarkScope(mark, mark.alternate.source))
        && mark.anchor < a && boundary(native, mark.anchor)
        && alignedUnderDot(String.fromCodePoint(native.codePointAt(mark.anchor)!), mark)
        && native.slice(a, b).trim() === nominal && /^[ ]?[a-z0-9]+(?: |\r?\n|\r)?$/iu.test(native.slice(a, b)));
    }
    if (declaration.kind === 'TrueTypeMark' || declaration.kind === 'TrueTypeBrace') {
      const proof = declaration.source as TrueTypeMark | BraceEvidence;
      requireEvidence([...native.slice(a, b)].length === 1 && (proof.declared === undefined || proof.declared === native.slice(a, b)));
    }
    if (declaration.kind === 'TrueTypeEncoding') {
      const { source, recovery } = declaration;
      requireEvidence(record(source) && record(recovery) && validPdfFontRecovery(recovery, mode)
        && (source.wrapHyphen === true
          ? declaration.text === '-' && source.sourceCode === '2D' && native.slice(a, b) === PDFIUM_WRAP_HYPHEN
          : source.wrapHyphen === undefined && native.slice(a, b) === declaration.text)
        && recovery.derivation === (source.embedded ? 'normative-decoding' : 'heuristic')
        && recovery.evidenceStatus === (source.embedded ? 'verified' : 'supported'));
    }
    if (declaration.kind === 'CffEncoding') requireEvidence(record(declaration.source) && validPdfCffRecovery(declaration.recovery, declaration.source, mode));
    if (declaration.kind === 'Type1Encoding' || declaration.kind === 'CffEncoding') requireEvidence([...native.slice(a, b)].length === 1);
    previousNative = b;
    previousLogical = d;
    spans.push({ logicalRange: declaration.logicalRange });
  }
  requireEvidence(native.slice(previousNative) === restored.slice(previousLogical));
  return pdfDeclarationLines(text, pdfSourceLines(text), spans);
}
