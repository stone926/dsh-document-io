import { placedEquation, type MathRule, type PositionedEquation } from './office-metafile-equation.js';
import { decodeGdiText, GDI_CHARSET_SYMBOL } from '../font/font-charset.js';
import { decodeSymbol, isPuaCode } from '../font/symbol-maps.js';
import { inspectWmf, type WmfTextRecord } from './office-metafile-inspect.js';
import { EquationError } from '../word/word-equation-stream.js';
import { parseMtef } from '../word/word-mtef.js';
import { isStandardWmf, validatePlaceableWmf, visitWmf } from './office-metafile.js';
import { standardWmfFrame } from './office-metafile-wmf-frame.js';
import { wmfInlineGlyph } from './office-wmf-glyph.js';

const modes = new Set([0, 0x102, 0x103, 0x104, 0x106, 0x107, 0x108, 0x12e, 0x201, 0x209,
  0x20b, 0x20c, 0x231, 0x2fb, 0x12d, 0x1f0, 0x626]);
const invalid = Symbol();
const reject = (): never => { throw invalid; };

function chunk(data: Buffer, record: WmfTextRecord) {
  const { pos, fontOffset, font, bytes } = record;
  const x = data.readInt16LE(pos + 8), y = data.readInt16LE(pos + 6);
  const height = Math.abs(data.readInt16LE(fontOffset + 6));
  if (!height || data.readInt16LE(fontOffset + 10) || data.readInt16LE(fontOffset + 12)) reject();
  let text = '';
  if (font.canonicalSymbol || font.charset === GDI_CHARSET_SYMBOL) {
    for (const code of bytes) {
      const mapped = decodeSymbol(font.faceName, code.toString(16))[0];
      if (mapped === undefined) reject();
      text += mapped;
    }
  } else text = decodeGdiText(bytes, font.charset, font.faceName);
  if (!text || /[\u0000-\u001f\ufffd]/u.test(text) || [...text].some(ch => isPuaCode(ch.codePointAt(0)!))) reject();
  return { x, y, height, text, font: font.faceName, pos,
    ...(font.canonicalSymbol && bytes.length === 1 && { symbolByte: bytes[0]! }) };
}

// Text records can be grouped by font rather than in visual reading order.
// Only solid black pens occupy handles before the first font. Each segment
// is an explicit MOVETO/LINETO pair with no intervening mapping changes.
export function wmfEquationReading(data: Buffer, structured = false): PositionedEquation<ReturnType<typeof chunk>> | undefined {
  try {
    if (data.length > 65536 || standardWmfFrame(data, reject).windowPhases !== 1) return;
    let count = 0, marker = false, aligned = false;
    const rules: MathRule[] = [];
    const pens: number[] = [];
    let width = 0, fontSeen = false;
    let start: { left: number; y: number; pos: number } | undefined;
    visitWmf(data, 0, reject, (pos, type, words) => {
      if (start && type !== 0x213) reject();
      if (type === 0x2fb) fontSeen = true;
      if (pens.length && [0x103, 0x20b, 0x20c].includes(type)) reject();
      if (structured && !fontSeen && type === 0x2fa) {
        if (pens.length >= 16 || words < 8 || data.readUInt16LE(pos + 6) || data.readUInt32LE(pos + 12)) reject();
        const size = data.readInt16LE(pos + 8);
        if (size <= 0) reject();
        pens.push(size);
      } else if (pens.length && !fontSeen && type === 0x12d) {
        if (words !== 4) reject();
        width = pens[data.readUInt16LE(pos + 6)] ?? reject();
      } else if (pens.length && !fontSeen && type === 0x1f0) reject();
      else if (width && !fontSeen && type === 0x214 && words === 5) {
        start = { left: data.readInt16LE(pos + 8), y: data.readInt16LE(pos + 6), pos };
      } else if (start && type === 0x213) {
        if (words !== 5 || rules.length >= 16) reject();
        const endY = data.readInt16LE(pos + 6);
        rules.push({ ...start, right: data.readInt16LE(pos + 8), width, ...(endY !== start.y && { endY }) });
        start = undefined;
      } else if (type === 0xa32) {
        if (!aligned || words < 7 || data.readUInt16LE(pos + 12) || ++count > 256) reject();
      } else if (!modes.has(type)) reject();
      else if (type === 0x12e) aligned = words >= 4 && data.readUInt16LE(pos + 6) === 24;
      else if (type === 0x626) {
        if (words < 5 || data.readUInt16LE(pos + 6) !== 15) reject();
        const size = data.readUInt16LE(pos + 8);
        if (size + 10 > words * 2) reject();
        if (size >= 8 && data.toString('latin1', pos + 10, pos + 18) === 'MathType') marker = true;
      }
    });
    if (!marker || start || pens.length && (!count || !rules.length)) return;
    if (!count) return { text: '', scripts: false, runs: [], blank: true };
    const runs: ReturnType<typeof chunk>[] = [];
    inspectWmf(data, record => runs.push(chunk(data, record)));
    if (runs.length !== count) return;
    return placedEquation(runs, rules, structured);
  } catch (error) {
    if (error !== invalid) throw error;
  }
}

// A MathType picture may carry its own MTEF in a structured WMF
// META_ESCAPE/MFCOMMENT. Match only a single length-delimited equation,
// never an application string found by scanning the compressed payload.
export const MAX_MATH_WMF_BYTES = 65536 + 22;
function inspectFormula(data: Buffer) {
  if (data.length > MAX_MATH_WMF_BYTES || data.length < 18) return;
  const wrapped = data.readUInt32LE(0) === 0x9ac6cdd7;
  if (!wrapped && (!isStandardWmf(data) || data.length > MAX_MATH_WMF_BYTES - 22)) return;
  let marker = false, offset = 0, length = 0, otherApp = false;
  try {
    const inspect = (position: number, type: number) => {
      if (type !== 0x626 || data.readUInt16LE(position + 6) !== 15) return;
      const start = position + 10, size = data.readUInt16LE(position + 8);
      const name = data.toString('latin1', start, start + Math.min(size, 8));
      let header = 0, bytes = 0;
      if (name === 'MathType' && size >= 12) {
        const tag = data.readUInt16LE(start + 8);
        if (!tag && size === 12 && !marker) { marker = true; return; }
        if (tag !== 0x5555) reject();
        header = 12;
        bytes = data.readUInt16LE(start + 10);
      } else if (name === 'AppsMFCC') {
        if (size < 39 || data.readUInt16LE(start + 8) !== 1) reject();
        if (data.toString('latin1', start + 18, start + 39) !== 'Design Science, Inc.\0') { otherApp = true; return; }
        header = 39;
        bytes = data.readUInt32LE(start + 10);
        if (data.readUInt32LE(start + 14) !== bytes) reject();
      } else return;
      if (offset || bytes < 5 || bytes + header !== size) reject();
      offset = start + header;
      length = bytes;
    };
    if (wrapped) validatePlaceableWmf(data, reject, inspect);
    else visitWmf(data, 0, reject, inspect);
    if (!marker) return;
    const glyph = wrapped && !!offset && data[offset] === 0x3c;
    if (otherApp && !glyph) return;
    return { offset, length, wrapped, glyph };
  } catch (error) {
    if (error !== invalid) throw error;
  }
}

function decodePayload(data: Buffer, offset: number, length: number, source: 'original' | 'normalized') {
  try {
    const decoded = parseMtef(data.subarray(offset, offset + length), source);
    if (decoded.sourceCoverage !== 'accounted' || decoded.diagnostics.length || !decoded.text.trim()) return;
    return { text: decoded.text, offset, length, provenance: decoded.provenance };
  } catch (error) {
    if (!(error instanceof EquationError)) throw error;
  }
}

export function wmfMathType(data: Buffer, source: 'original' | 'normalized' = 'original') {
  const record = inspectFormula(data);
  if (record?.offset && !record.glyph) return decodePayload(data, record.offset, record.length, source);
}

// If no equation payload was written, an intact MathType frame can still
// establish a positioned formula or a short label. Never substitute it for a
// malformed, incomplete or competing application record.
export function wmfPictureFormula(data: Buffer, source: 'original' | 'normalized') {
  const record = inspectFormula(data);
  if (!record) return;
  const { wrapped, offset, length } = record;
  if (record.glyph) return wmfInlineGlyph(data, offset, length);
  if (offset) {
    const formula = decodePayload(data, offset, length, source);
    if (formula) return { text: formula.text, provenance: { ...formula.provenance, backend: 'wmf-mtef', offset, bytes: length } };
    return;
  }
  const base = wrapped ? 22 : 0;
  const label = wmfEquationReading(data.subarray(base), true);
  if (label?.layout && /^\$[^$]+\$$/u.test(label.text)) {
    return { text: label.text.slice(1, -1), provenance: { backend: 'wmf-positioned-math', offset: base, runs: label.runs, rules: label.rules } };
  }
  if (!label || label.scripts || !/^[a-zA-Z]{1,20}(?:,[a-zA-Z]{1,20}){0,5}$/u.test(label.text)) return;
  return { text: label.text, provenance: { backend: 'wmf-positioned-text', offset: base, runs: label.runs } };
}
