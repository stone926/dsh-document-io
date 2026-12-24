import { openCfb, type CfbFile } from '../cfb/cfb-file.js';
import { DocumentError } from '../errors.js';
import { mathGap, withoutAccountedTail } from '../office/office-math-gaps.js';
import type { RecoveryAssessment } from '../recovery-policy.js';
import { parseAxmathContents } from './word-axmath.js';
import { EquationError, equationHash, type EquationFacts } from './word-equation-stream.js';
import { decodeEquationNative } from './word-mtef.js';

export interface EmbeddedResult {
  result: EquationFacts; isEquation: boolean; formula: string; incomplete: boolean;
  issue: { code: string; message: string; details: EquationFacts } | null;
}

export function compObjProgId(data: Buffer): string | undefined {
  if (data.length < 32 || data.readUInt32LE() !== 0xfffe0001) return;
  let offset = 28;
  function string(): Buffer | undefined {
    if (offset + 4 > data.length) return;
    const length = data.readUInt32LE(offset); offset += 4;
    if (length > 4096 || length > data.length - offset) return;
    const bytes = data.subarray(offset, offset + length); offset += length;
    if (length && (bytes[length - 1] !== 0 || bytes.indexOf(0) !== length - 1)) return;
    return bytes.subarray(0, Math.max(0, length - 1));
  }
  if (!string() || offset + 4 > data.length) return;
  if (data.readUInt32LE(offset) === 0xffffffff) offset += 8;
  else if (!string()) return;
  const prog = string();
  if (prog?.length && !prog.some(b => b > 127)) return prog.toString('ascii');
}

export const EMBEDDED_OBJECT_LIMIT = 8 * 1024 * 1024;
const KNOWN_OLE_CLSID_PROG_IDS = new Map<string, string>([
  ['41BA6D21-A02E-11CE-8FD9-0020AFD1F20C', 'ChemDraw.Document'],
]);

function resolvedEmbeddedLabel(progId: unknown, typeEvidence: EquationFacts | undefined): string {
  const declared = typeof progId === 'string' ? progId.trim() : '';
  if (declared && declared.toLowerCase() !== 'unknown') return declared;
  const compObj = typeof typeEvidence?.compObjProgId === 'string' ? typeEvidence.compObjProgId.trim() : '';
  if (compObj) return compObj;
  const clsid = typeof typeEvidence?.rootClsid === 'string' ? typeEvidence.rootClsid.toUpperCase() : '';
  const known = KNOWN_OLE_CLSID_PROG_IDS.get(clsid);
  if (known) return known;
  return declared || 'unknown type';
}
export function readEmbeddedObject(progId: unknown, target: unknown, size: number | undefined, payload: Buffer | undefined, sha256?: string,
  sourceLayer?: RecoveryAssessment['sourceLayer']): EmbeddedResult {
  const name = typeof progId === 'string' ? progId.toLowerCase() : '';
  let axmath = name === 'equation.axmath';
  let equation = axmath || name === 'equation.3' || name === 'equation.dsmt4' || name === 'equation.ksee3';
  let typeEvidence: EquationFacts | undefined, file: CfbFile | undefined;
  try {
    if (size === undefined) throw new EquationError(equation ? 'MTEF_SOURCE_UNAVAILABLE' : 'EMBEDDED_OBJECT_SOURCE_UNAVAILABLE', 'The embedded object has no local package payload');
    if (payload) {
      try { file = openCfb(payload, { maxInputBytes: EMBEDDED_OBJECT_LIMIT, maxEntries: 50000 }); }
      catch (error) {
        if (!(error instanceof DocumentError)) throw error;
        if (equation) throw new EquationError(axmath ? 'AXMATH_DECODE_FAILED' : 'MTEF_DECODE_FAILED', error.message);
        typeEvidence = { probeStatus: 'cfb-metadata-unavailable', errorType: error.name };
      }
    }
    if (!equation) {
      if (file) {
        const hasEquationNative = !!file.stream('Equation Native');
        typeEvidence = { probeStatus: 'cfb-metadata', hasEquationNative, rootClsid: file.rootClsid };
        const comp = file.stream('\x01CompObj');
        const id = comp && comp.size <= 16384 && compObjProgId(comp.read(0, comp.size));
        if (id) typeEvidence.compObjProgId = id;
        axmath = !hasEquationNative && !name && !!id && id.toLowerCase() === 'equation.axmath';
        equation = hasEquationNative || axmath;
      } else typeEvidence ??= { probeStatus: 'metadata-budget-exceeded' };
      if (!equation) throw new EquationError('EMBEDDED_OBJECT_UNINTERPRETED', 'No static semantic decoder is registered for this embedded object type');
    }
    if (!file) throw new EquationError(axmath ? 'AXMATH_BUDGET_EXCEEDED' : 'MTEF_BUDGET_EXCEEDED', axmath ? 'Embedded AxMath object exceeds the 8 MB budget' : 'Embedded object exceeds the 8 MB interpretation budget');
    const streamName = axmath ? 'Contents' : 'Equation Native', stream = file.stream(streamName);
    if (!stream) throw new EquationError(axmath ? 'AXMATH_STREAM_MISSING' : 'MTEF_STREAM_MISSING', axmath ? 'Embedded AxMath object has no Contents stream' : 'The embedded object has no Equation Native stream');
    if (stream.size > (axmath ? 1_000_000 : 1_000_028)) throw new EquationError(axmath ? 'AXMATH_BUDGET_EXCEEDED' : 'MTEF_BUDGET_EXCEEDED', axmath ? 'AxMath Contents exceeds the 1 MB budget' : 'Equation Native stream exceeds its interpretation budget');
    const bytes = stream.read(0, stream.size);
    const decoded = axmath ? parseAxmathContents(bytes) : decodeEquationNative(bytes, sourceLayer);
    if (axmath) {
      Object.assign(decoded.provenance, { stream: streamName, streamOffset: 0, streamBytes: bytes.length, streamSha256: equationHash(bytes) });
      for (const e of [...decoded.diagnostics, ...decoded.provenance.uninterpretedRanges]) e.streamOffset = e.offset;
    }
    Object.assign(decoded.provenance, { objectSha256: sha256, part: target });
    const result = { part: target, progId, ...decoded, ...(typeEvidence && { typeEvidence }) };
    const incomplete = !!decoded.diagnostics.length;
    const issue = incomplete ? { code: 'EMBEDDED_MATH_PARTIAL', message: 'Embedded equation conversion is partial. Source diagnostics describe the unresolved content.',
      details: { part: target, stream: streamName, diagnostics: decoded.diagnostics, provenance: decoded.provenance } } : null;
    const formula = decoded.provenance.equationContentAccounted === true ? withoutAccountedTail(decoded.text) : decoded.text;
    return { result, isEquation: equation, incomplete, issue, formula };
  } catch (error) {
    if (!(error instanceof EquationError)) throw error;
    const errorType = error.code === 'EMBEDDED_OBJECT_UNINTERPRETED' || error.code.endsWith('SOURCE_UNAVAILABLE') ? 'DocumentError' : axmath ? 'AxMathError' : 'MtefError';
    const label = resolvedEmbeddedLabel(progId, typeEvidence);
    const result = { part: target, progId, ...(label !== progId && label !== 'unknown type' && { resolvedProgId: label }), status: 'unavailable', code: error.code, errorType, message: error.message.slice(0, 500),
      offset: errorType === 'DocumentError' ? null : error.offset, ...(error.streamOffset !== undefined && { streamOffset: error.streamOffset }),
      ...(axmath && { format: 'AxMath Contents' }), ...(typeEvidence && { typeEvidence }) };
    return { result, isEquation: equation, formula: mathGap('unreadable part'), incomplete: true,
      issue: { code: !equation || error.code === 'MTEF_STREAM_MISSING' ? 'EMBEDDED_OBJECT_UNINTERPRETED' : 'EMBEDDED_MATH_DECODE_FAILED',
        message: `Embedded object ${label}: ${error.code}: ${error.message.slice(0,300)}.`, details: result } };
  } finally { file?.close(); }
}
