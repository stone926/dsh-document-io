import { DocumentError } from './errors.js';
import { pdfDeclarationLines, pdfSourceLines, type PdfOffsetRange } from './pdf-native-source.js';
import { type1MathGlyphText } from './pdf-native-type1-encoding.js';
import { cffGlyphAdmission, cffGlyphText, type PdfCffGlyphEvidence } from './pdf-native-embedded-font.js';
import { currentRecoveryMode, RECOVERY_POLICY_VERSION, type RecoveryMode } from './recovery-policy.js';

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
    } else requireEvidence(kind === 'ToUnicode' && identifier(source.cmapId));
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
    restored += text.slice(cursor, offset) + '￾';
    cursor = offset + 1;
  }
  restored += text.slice(cursor);
  return { restored, offsets };
}

export function validPdfFontRecovery(value: unknown, mode: RecoveryMode): boolean {
  return record(value) && value.mode === mode && value.policyVersion === RECOVERY_POLICY_VERSION && value.sourceLayer === 'original'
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
    if (declaration.kind === 'CffEncoding') requireEvidence(record(declaration.source) && validPdfCffRecovery(declaration.recovery, declaration.source, mode));
    if (declaration.kind === 'Type1Encoding' || declaration.kind === 'CffEncoding') requireEvidence([...native.slice(a, b)].length === 1);
    previousNative = b;
    previousLogical = d;
    spans.push({ logicalRange: declaration.logicalRange });
  }
  requireEvidence(native.slice(previousNative) === restored.slice(previousLogical));
  return pdfDeclarationLines(text, pdfSourceLines(text), spans);
}
