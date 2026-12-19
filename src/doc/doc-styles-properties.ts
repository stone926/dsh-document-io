import { docHexOpcode, docPrl, docShading, docSprmSize, docU16, eqError, needDocRange, visibilityError } from './doc-fields-structures.js';
import type { DocPrl } from './doc-fields-structures.js';
import type { DocPropertyKind } from './doc-styles-sheet.js';

const DOC_VIEW: ReadonlyMap<number, DocViewFlag> = new Map([
  [0x0800, 'deletedRevision'], [0x0801, 'insertedRevision'], [0x0802, 'fieldHidden'],
  [0x0811, 'webHidden'], [0x083C, 'hidden'],
] as const);
export type DocViewFlag = 'deletedRevision' | 'insertedRevision' | 'fieldHidden' | 'webHidden' | 'hidden';
export type DocViewFlags = Record<DocViewFlag, boolean>;
export const DOC_EXCLUDE = ['deletedRevision', 'fieldHidden', 'webHidden', 'hidden'] as const;
export const docViewFlag = (opcode: number) => DOC_VIEW.get(opcode);
export const docDefaultViewFlags = (): DocViewFlags =>
  ({ deletedRevision: false, insertedRevision: false, fieldHidden: false, webHidden: false, hidden: false });

// MS-DOC 2.6.1. Both versions of sprmCRgLid0/1 select a language slot.
// These two-byte properties leave field identity and visibility unchanged.
export const DOC_LANGUAGE_SLOTS: ReadonlyMap<number, 'ascii' | 'eastAsia'> = new Map([
  [0x486D, 'ascii'], [0x4873, 'ascii'], [0x486E, 'eastAsia'], [0x4874, 'eastAsia'],
]);

export const DOC_NO_PROOF = 0x0875;
export const validDocToggle = (value: number) => value === 0 || value === 1 || value === 0x80 || value === 0x81;

const CHAR_INERT = new Set([
  0x6A03, 0x080A, 0x0855, 0x0856, 0x0806, 0x4804, 0x6805, 0x4807, 0x6815, 0x6816, 0x6817, 0x4863, 0x6864, 0x4866, 0x4867,
  0x2A0C, 0x0835, 0x0836, 0x0837, 0x0838, 0x0839, 0x083A, 0x083B, 0x2A3E, 0x8840, 0x2A42, 0x4A43, 0x4845, 0x2A48, 0x484B,
  0x4A4F, 0x4A50, 0x4A51, 0x4852, 0x2A53, 0x0854, 0x0858, 0x085A, 0x085C, 0x085D, 0x4A5E, 0x485F, 0x4A60, 0x4A61,
  0x0868, ...DOC_LANGUAGE_SLOTS.keys(), 0x286F, 0x6870, DOC_NO_PROOF, 0x2A86,
]);
const PARA_IN_TABLE = 0x2416;
const PARA_WORD_WRAP = 0x2434;
const PARA_USE_DOCUMENT_GRID = 0x2447;
const PARA_ADJUST_RIGHT = 0x2448;
const PARA_FONT_ALIGNMENT = 0x4439;
const PARA_TABLE_DEPTH = 0x6649;
const PARA_INERT = new Set([
  0x2403, 0x2406, 0x245B, 0x245C, 0x442D, PARA_IN_TABLE, 0x2431, PARA_WORD_WRAP, PARA_USE_DOCUMENT_GRID, PARA_ADJUST_RIGHT, 0x2461, PARA_FONT_ALIGNMENT,
  // List identity and paragraph layout affect markers and positioning.
  // Character visibility is evaluated separately from these properties.
  0x260A, 0x460B, 0xA413, 0xA414, 0x8418, 0x8419, 0x841A, 0x261B, 0x2423, 0x442B, 0x842F, 0x4455, 0x2437, 0x2438,
  0x6424, 0x6425, 0x6426, 0x6427, 0x6428, 0x6429, 0x4456, 0x4457, 0x4458, 0x4459,
  0x6467, PARA_TABLE_DEPTH, 0x840E, 0x840F, 0x8411, 0x845D, 0x845E, 0x8460,
]);
const STYLE_CHAR_INERT = new Set([
  0x4A43, 0x484B, 0x485F, 0x4A61, ...DOC_LANGUAGE_SLOTS.keys(), 0x4A4F, 0x4A50, 0x4A51, 0x0835, 0x0836, 0x0837,
  0x0838, 0x0839, 0x083A, 0x083B, 0x2A3E, 0x8840, 0x4845, 0x2A48, 0x4852, 0x2A53, 0x0854, 0x0858, 0x085C, 0x085D, 0x4A5E,
  0x4A60, 0x6870, 0x2A42, 0x083C,
]);
const EQ_PARA = new Set([0x6412, 0x4457, 0x845D, 0x845E, 0x8460]);
const EQ_CHAR = new Set([0x6A09, 0x4A30]);

function parseDocLineSpacing(operand: Buffer): Record<string, unknown> {
  if (operand.length !== 4) throw new RangeError('LSPD operand must be exactly 4 bytes.');
  const dyaLineRaw = operand.readUInt16LE(0), fMultLinespace = operand.readUInt16LE(2);
  if (fMultLinespace > 1 || (dyaLineRaw > 0x7bc0 && dyaLineRaw < 0x8440)) throw new RangeError('LSPD is outside its specified bounds.');
  const base = { dyaLineRaw, fMultLinespace };
  if (dyaLineRaw >= 0x8440) return { ...base, mode: 'exact', twips: 0x10000 - dyaLineRaw };
  if (fMultLinespace === 1) return { ...base, mode: 'multiple', numerator: dyaLineRaw, denominator: 240 };
  return { ...base, mode: 'minimum', minimumTwips: dyaLineRaw };
}

function allowed(opcode: number, kind: DocPropertyKind, eq: boolean): boolean {
  if (kind === 'char') return CHAR_INERT.has(opcode) || docViewFlag(opcode) !== undefined || (eq && EQ_CHAR.has(opcode));
  if (kind === 'style-char') return STYLE_CHAR_INERT.has(opcode);
  return PARA_INERT.has(opcode) || opcode === 0x6412 || (eq && EQ_PARA.has(opcode));
}

export function docStylePrls(raw: Buffer, offset: number, kind: DocPropertyKind, eq: boolean, limit: number, tick: () => void) {
  const result: DocPrl[] = [];
  for (let cursor = 0; cursor < raw.length;) {
    tick();
    if (eq && (result.length >= limit || cursor + 2 > raw.length)) {
      throw eqError('FORMAT_INVALID', 'EQ formatting is truncated or exceeds its budget.');
    }
    if (result.length >= limit) throw visibilityError('BUDGET_EXCEEDED', 'Formatting SPRM count exceeds its budget.');
    const opcode = docU16(raw, cursor, visibilityError), size = docSprmSize[opcode >>> 13];
    const details = { opcode: docHexOpcode(opcode), offset: offset + cursor };
    if (kind === 'para' && opcode >= 0xc64e && opcode <= 0xc653 && raw[cursor + 2] === 8) {
      needDocRange(raw, cursor + 3, 8, visibilityError);
      result.push({ opcode: details.opcode, value: 8, operandHex: raw.toString('hex', cursor + 3, cursor + 11), streamOffset: offset + cursor });
      cursor += 11;
      continue;
    }
    if (opcode === 0xc60d && kind === 'para') {
      const length = raw[cursor + 2] ?? 0, start = cursor + 3;
      const deleted = raw[start] ?? 255, adds = start + 1 + 2 * deleted, added = raw[adds] ?? 255;
      if (deleted > 64 || added > 64 || adds + 1 + 3 * added !== start + length || start + length > raw.length) {
        throw visibilityError('SPRM_INVALID', 'Custom tab stops have an invalid operand length.', details);
      }
      result.push({ opcode: details.opcode, value: length, operandHex: raw.toString('hex', start, start + length), streamOffset: offset + cursor });
      cursor = start + length;
      continue;
    }
    if (!eq && opcode === 0xCA71 && (kind === 'char' || kind === 'style-char')) {
      result.push(docShading(raw, cursor + 2, offset + cursor, visibilityError));
      cursor += 13;
      continue;
    }
    if (eq && (size === undefined || !allowed(opcode, kind, true))) {
      throw eqError('FORMAT_UNSUPPORTED', 'EQ formatting operation is outside the static profile.', details);
    }
    if (size === undefined) {
      throw visibilityError('SPRM_UNSUPPORTED', 'Variable-length formatting cannot be proved.', details);
    }
    if (eq && cursor + 2 + size > raw.length) {
      throw eqError('FORMAT_INVALID', 'EQ formatting operand is truncated.', { offset: offset + cursor });
    }
    needDocRange(raw, cursor + 2, size, visibilityError);
    if (!eq && !allowed(opcode, kind, false)) {
      throw visibilityError('SPRM_UNSUPPORTED', 'Formatting operation is outside the admission profile.', details);
    }
    const operand = raw.subarray(cursor + 2, cursor + 2 + size), property = docPrl(opcode, operand, offset + cursor);
    const { value } = property;
    if ((opcode === PARA_IN_TABLE || opcode === PARA_WORD_WRAP || opcode === PARA_USE_DOCUMENT_GRID ||
        opcode === PARA_ADJUST_RIGHT || opcode === 0x2406 || opcode === 0x245B || opcode === 0x245C) && value > 1) {
      throw visibilityError('SPRM_INVALID', 'Paragraph layout flag is outside its Bool8 range.', details);
    }
    if (opcode === PARA_TABLE_DEPTH && (value < 0 || value > 16)) {
      throw visibilityError('SPRM_INVALID', 'Paragraph table depth is outside its supported range.', details);
    }
    if (opcode === PARA_FONT_ALIGNMENT && value > 4) {
      throw visibilityError('SPRM_INVALID', 'Paragraph font alignment is outside its specified range.', details);
    }
    if (opcode === DOC_NO_PROOF && !validDocToggle(value)) {
      if (eq) throw eqError('FORMAT_INVALID', 'Proofing flag is outside its toggle range.', details);
      throw visibilityError('SPRM_INVALID', 'Proofing flag is outside its toggle range.', details);
    }
    if (docViewFlag(opcode) && value > 1 && !(opcode === 0x0802 && !eq && kind === 'char' && validDocToggle(value))) {
      if (eq) throw eqError('VISIBILITY_TOGGLE_UNSUPPORTED', 'Style-relative EQ visibility is not admitted.', { opcode: details.opcode, value });
      throw visibilityError('TOGGLE_UNSUPPORTED', 'Style-relative visibility toggle cannot be proved.', { opcode: details.opcode, value });
    }
    if (eq && opcode === 0x2A48 && value > 2) throw eqError('SCRIPT_INVALID', 'EQ script value is outside its enumeration.');
    if (eq && (opcode === 0x083A || opcode === 0x083B) && value > 1) {
      throw eqError('CASE_FORMAT_UNSUPPORTED', 'Style-relative capitalization is outside the EQ profile.');
    }
    if (eq && opcode === 0x4845 && Math.abs(operand.readInt16LE()) > 3168) {
      throw eqError('FORMAT_INVALID', 'Character displacement exceeds its specified range.');
    }
    if (opcode === 0x4A61 && value > 3276) {
      if (eq) throw eqError('FORMAT_INVALID', 'Complex-script font size is outside its range.');
      throw visibilityError('SPRM_INVALID', 'Complex-script font size is outside the specified range.', { opcode: details.opcode, value });
    }
    if (!eq && opcode === 0x2A86 && value !== 0 && value !== 1 && value !== 2 && value !== 4) {
      throw visibilityError('SPRM_INVALID', 'Font substitution category is outside the specified range.', { opcode: details.opcode, value });
    }
    if (opcode === 0x6412) {
      try {
        property.lineSpacing = parseDocLineSpacing(operand);
      } catch (error) {
        if (!(error instanceof RangeError)) throw error;
        if (eq) throw eqError('FORMAT_INVALID', 'Line spacing is outside its specified range.', { offset: offset + cursor });
        throw visibilityError('SPRM_INVALID', 'Line spacing is outside its specified range.', details);
      }
    }
    result.push(property);
    cursor += 2 + size;
  }
  return result;
}
