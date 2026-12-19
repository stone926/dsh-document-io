import { normalizeLatex } from '../office/office-math-latex.js';
import type { RecoveryAssessment } from '../recovery-policy.js';
import { EquationError, equationHash, equationRange } from './word-equation-stream.js';
import type { DecodedEquation, EquationDiagnostic, EquationRange } from './word-equation-stream.js';
import { MtefReader, type Node } from './word-mtef-reader.js';
import { corroborateLegacySymbol, type MathPreview } from './word-mtef-preview.js';
import { renderMtef } from './word-mtef-render.js';

function emptyV3Tail(bytes: Buffer): boolean {
  if (bytes.length > 64) return false;
  for (let offset = 0; offset < bytes.length;) {
    const tag = bytes[offset++];
    if (tag === 0x00 || tag === 0x11) continue;
    if (tag !== 0x01 || bytes[offset++] !== 0x00) return false;
  }
  return true;
}

function isEquationEditorDwordSlack(
  version: number,
  product: number,
  dataLength: number,
  tail: EquationRange,
  nodes: readonly Node[],
  reader: MtefReader,
): boolean {
  return version === 3
    && product === 1
    && reader.failureStart === undefined
    && reader.diagnostics.length === 0
    && nodes.length === 1
    && (nodes[0]?.tag === 'line' || nodes[0]?.tag === 'pile')
    && dataLength % 4 === 0
    && tail.byteLength >= 1
    && tail.byteLength <= 3;
}

export function parseMtef(data: Buffer, sourceLayer?: RecoveryAssessment['sourceLayer'], preview?: MathPreview): DecodedEquation {
  if (data.length > 1_000_000) throw new EquationError('MTEF_BUDGET_EXCEEDED', 'MTEF exceeds the 1 MB object budget');
  const reader = new MtefReader(data, sourceLayer);
  const header = reader.take(5), version = header[0]!;
  reader.version = version;
  if (version !== 3 && version !== 5) throw new EquationError('MTEF_VERSION_UNSUPPORTED', `MTEF version ${version} has no decoder`);
  const application = version === 5 ? reader.zstring() : 'Equation Editor', options = version === 5 ? reader.u8() : 0;
  const nodes = reader.sequence();
  if (reader.failureStart !== undefined) reader.ranges.push(equationRange(data, reader.failureStart));
  if (options & ~1) {
    const bits = '0x' + (options & ~1).toString(16);
    reader.warn('MTEF_HEADER_OPTIONS', 'Unknown equation option bits ' + bits, reader.pos);
    nodes.push({ tag: 'unknown', text: 'MTEF equation option bits ' + bits });
  }
  if (preview && reader.pos === data.length) corroborateLegacySymbol(reader, nodes, preview);
  let text = renderMtef(nodes, reader);
  // Equation Editor can save just FULL, END and the byte completing the DWORD.
  // Require this exact record sequence. The blank preview is checked separately.
  const emptyFullSize = version === 3 && header[2] === 1 && !nodes.length && !reader.diagnostics.length
    && reader.pos === 7 && data.length === 8 && data[5] === 10 && data[6] === 0;
  let zeroTail: EquationRange | null = null;
  let dwordSlackTail: EquationRange | null = null;
  let trailingEmptyRecords = false;
  let trailingDiagnostic: EquationDiagnostic | undefined;
  if (reader.failureStart === undefined && reader.pos < data.length) {
    const tail = equationRange(data, reader.pos);
    const bytes = data.subarray(reader.pos);
    if (!bytes.some(Boolean)) {
      zeroTail = tail;
    } else if (emptyFullSize || text.trim() && isEquationEditorDwordSlack(version, header[2]!, data.length, tail, nodes, reader)) {
      dwordSlackTail = tail;
    } else {
      trailingEmptyRecords = version === 3 && header[2] === 1 && emptyV3Tail(bytes);
      reader.ranges.push(tail);
      reader.warn('MTEF_TRAILING_DATA', `${tail.byteLength} trailing bytes remain uninterpreted`, reader.pos,
        { ...tail, ...(trailingEmptyRecords && { trailingEmptyRecords: true }) });
      trailingDiagnostic = reader.diagnostics.at(-1);
    }
  }
  const trailingMarker = trailingDiagnostic ? renderMtef([{ tag: 'unknown', text: 'MTEF trailing data' }], reader) : '';
  const decodedBodyWithTail = trailingDiagnostic && version === 3 && header[2] === 1 && nodes.length === 1
    && (nodes[0]?.tag === 'line' || nodes[0]?.tag === 'pile') && text.trim() && reader.diagnostics.length === 1;
  text += trailingMarker;
  const sourceFullyParsed = reader.failureStart === undefined && data.length === reader.pos;
  let mathematicalContent = reader.diagnostics.length ? 'partial' : 'decoded';
  if (!text.trim()) {
    const empty = (sourceFullyParsed || emptyFullSize) && !reader.diagnostics.length;
    mathematicalContent = empty ? 'empty-source' : 'partial';
    reader.warn('MTEF_EMPTY_OUTPUT', empty ? 'Equation source contains no mathematical content' : 'Equation contains no decoded mathematical content',
      reader.pos, { reason: empty ? 'empty-source' : 'no-decoded-content', sourceFullyParsed, parsedRecordCount: Object.values(reader.records).reduce((a, b) => a + b, 0) });
    text = '\\text{[MTEF empty equation]}';
  }
  const readable = normalizeLatex(text), partial = reader.diagnostics.length > 0;
  if (trailingDiagnostic && decodedBodyWithTail && readable.text.endsWith(trailingMarker)) {
    trailingDiagnostic.equationBodyTextEnd = readable.text.length - trailingMarker.length;
  }
  return { text: readable.text, diagnostics: reader.diagnostics, sourceCoverage: partial ? 'partial' : 'accounted',
    provenance: { backend: 'mtef-static-latex', mtefVersion: version, platform: header[1], product: header[2],
      readability: { ...readable.provenance, sourceFunctions: reader.sourceFunctions, sourceSpacing: reader.sourceSpacing },
      productVersion: `${header[3]}.${header[4]}`, application,
      inline: version === 5 ? Boolean(options & 1) : null, bytes: data.length, sha256: equationHash(data), consumedBytes: reader.pos,
      ...(reader.editingInput && { editingInput: reader.editingInput }),
      records: reader.records, mathematicalContent, sourceFullyParsed, uninterpretedRanges: reader.ranges, ignoredZeroTailRange: zeroTail,
      ...(dwordSlackTail && { ignoredDwordSlackRange: dwordSlackTail }),
      ...(trailingEmptyRecords && reader.diagnostics.length === 1 && { equationContentAccounted: true }),
      fallbackRequired: partial, layoutNotes: ['Font appearance, colors, point sizes and nudges remain source layout evidence.', ...reader.layoutNotes],
      fonts: reader.fonts, styles: reader.styles, encodings: reader.encodings, characterMappings: reader.characterMappings } };
}

export function decodeEquationNative(stream: Buffer, sourceLayer?: RecoveryAssessment['sourceLayer'], preview?: MathPreview): DecodedEquation {
  if (stream.length > 1_000_028) throw new EquationError('MTEF_BUDGET_EXCEEDED', 'Equation Native stream exceeds its interpretation budget');
  if (stream.length < 28) throw new EquationError('MTEF_INVALID_DATA', 'Equation Native header is truncated');
  const offset = stream.readUInt16LE(0), size = stream.readUInt32LE(8);
  if (offset < 28 || offset > stream.length || size > stream.length - offset) throw new EquationError('MTEF_INVALID_DATA', 'Equation Native header range exceeds the stored stream');
  let result: DecodedEquation;
  try { result = parseMtef(stream.subarray(offset, offset + size), sourceLayer, preview); }
  catch (error) {
    if (error instanceof EquationError) error.streamOffset = offset + error.offset;
    throw error;
  }
  Object.assign(result.provenance, { stream: 'Equation Native', streamOffset: offset, streamBytes: stream.length, declaredMtefBytes: size, streamSha256: equationHash(stream) });
  for (const entry of [...result.diagnostics, ...result.provenance.uninterpretedRanges]) entry.streamOffset = offset + entry.offset;
  const tail = result.provenance.ignoredZeroTailRange;
  if (tail) tail.streamOffset = offset + tail.offset;
  const slack = result.provenance.ignoredDwordSlackRange;
  if (slack) slack.streamOffset = offset + slack.offset;
  return result;
}
