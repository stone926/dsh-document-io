import { docHexOpcode, docSprmSize, visibilityError, type DocPrl } from './doc-fields-structures.js';
import type { CfbStream } from '../cfb/cfb-file.js';

const SIMPLE_PRMS = new Map([
  [0x0c, 0x260a], [0x18, 0x2416], [0x19, 0x2417], [0x41, 0x0800], [0x42, 0x0801],
  [0x43, 0x0802], [0x47, 0x0806], [0x4b, 0x080a], [0x4d, 0x2a0c], [0x50, 0x0811],
  [0x51, 0x0818], [0x53, 0x2a33], [0x55, 0x0835], [0x56, 0x0836], [0x57, 0x0837],
  [0x5c, 0x083c], [0x5e, 0x2a3e], [0x62, 0x2a42], [0x68, 0x2a48], [0x73, 0x2a53],
  [0x75, 0x0855], [0x76, 0x0856], [0x78, 0x2640],
]);

export function simplePieceProperties(prm: number, streamOffset: number): DocPrl[] {
  const opcode = SIMPLE_PRMS.get((prm >> 1) & 0x7f);
  if (opcode === undefined) return [];
  const value = prm >> 8;
  return [{ opcode: docHexOpcode(opcode), operandHex: value.toString(16).padStart(2, '0'), value, streamOffset }];
}

function invalid(): never { throw visibilityError('PRL_INVALID', 'Incomplete or invalid property modifier.'); }

// MS-DOC 2.6. Variable operands use a byte count except for extended
// PChgTabs and the two-byte TDefTable length (which includes one count byte).
export function binaryProperties(raw: Buffer, offset: number, tick: () => void, data?: CfbStream): DocPrl[] {
  const list: DocPrl[] = [];
  const visited = new Set<number>();
  let pos = 0;
  while (pos < raw.length) {
    tick();
    if (pos + 2 > raw.length) invalid();
    const start = pos, opcode = raw.readUInt16LE(pos);
    pos += 2;
    let length = docSprmSize[opcode >>> 13];
    if (length === undefined) {
      if (pos >= raw.length) invalid();
      if (opcode === 0xd608 || opcode === 0xd606) {
        if (pos + 2 > raw.length) invalid();
        length = raw.readUInt16LE(pos) - 1;
        pos += 2;
      } else {
        length = raw[pos++]!;
        if (opcode === 0xc615 && length === 0xff) {
          if (pos >= raw.length) invalid();
          const add = 1 + 4 * raw[pos]!;
          if (pos + add >= raw.length) invalid();
          length = add + 1 + 3 * raw[pos + add]!;
        }
      }
    }
    if (length < 0 || pos + length > raw.length) invalid();
    const operand = raw.subarray(pos, pos + length);
    const value = length && length <= 4 ? operand.readUIntLE(0, length) : 0;
    if (data && (opcode === 0x646b || (opcode === 0x6646 && !start))) {
      if (visited.has(value) || visited.size >= 16 || value + 2 > data.size) invalid();
      visited.add(value);
      const size = data.read(value, 2).readUInt16LE();
      if (size < 10 || size > 0x3fa2 || value + 2 + size > data.size) invalid();
      offset = value + 2;
      raw = data.read(offset, size);
      pos = 0;
      continue;
    }
    list.push({ opcode: docHexOpcode(opcode), value, operandHex: operand.toString('hex'), streamOffset: offset + start });
    pos += length;
  }
  return list;
}

const underline = new Map([[1, 'single'], [2, 'words'], [3, 'double'], [4, 'dotted'], [6, 'thick'],
  [7, 'dash'], [9, 'dotDash'], [10, 'dotDotDash'], [11, 'wave'], [20, 'dottedHeavy'], [23, 'dashedHeavy'],
  [25, 'dashDotHeavy'], [26, 'dashDotDotHeavy'], [27, 'wavyHeavy'], [39, 'dashLong'], [43, 'wavyDouble'], [55, 'dashLongHeavy']]);
const emphasis = [undefined, 'dot', 'comma', 'circle', 'underDot'];
const colors = [undefined, '000000', '0000FF', '00FFFF', '00FF00', 'FF00FF', 'FF0000', 'FFFF00', 'FFFFFF',
  '000080', '008080', '008000', '800080', '800000', '808000', '808080', 'C0C0C0'];
const highlight = [undefined, 'black', 'blue', 'cyan', 'green', 'magenta', 'red', 'yellow', 'white',
  'darkBlue', 'darkCyan', 'darkGreen', 'darkMagenta', 'darkRed', 'darkYellow', 'darkGray', 'lightGray'];
const toggles = new Map([[0x0800, 'deletedRevision'], [0x0801, 'insertedRevision'], [0x0802, 'fieldHidden'],
  [0x0811, 'webHidden'], [0x0818, 'specVanish'], [0x083c, 'hidden'], [0x0835, 'b'], [0x0836, 'i'],
  [0x0837, 'strike'], [0x2a53, 'dstrike']]);

type Style = Record<string, unknown>;

export const CHARACTER_STYLE = 0x4a30;
const RESET = 0x2a33;
const eastAsiaLanguages = new Map([[0x804, 'zh-CN'], [0x404, 'zh-TW'], [0x411, 'ja-JP'], [0x412, 'ko-KR']]);
function language(style: Style, { value }: DocPrl) {
  const eastAsia = eastAsiaLanguages.get(value);
  if (eastAsia) style.languages = { eastAsia };
}

const modifiers = new Map<number, (style: Style, property: DocPrl) => void>([
  [0x2a48, (s, { value }) => { s.vertAlign = value === 1 ? 'superscript' : value === 2 ? 'subscript' : undefined; }],
  [0x2a3e, (s, { value }) => { s.underline = underline.get(value); }],
  [0x2a34, (s, { value }) => { s.emphasisMark = emphasis[value]; }],
  [0x2a42, (s, { value }) => { s.color = colors[value]; }],
  [0x6870, (s, { value, operandHex }) => { s.color = value >>> 24 ? undefined : operandHex.slice(0, 6); }],
  [0x2a0c, (s, { value }) => { s.highlight = highlight[value]; }],
  [0x4874, language], [0x486e, language],
]);

export function textStyle(base: Style, properties: readonly DocPrl[]): Style {
  let style = { ...base };
  for (const property of properties) {
    const op = Number(property.opcode), { value } = property;
    const key = toggles.get(op);
    if (key) {
      if (value === 0 || value === 1) style[key] = Boolean(value);
      else if (value === 128 || value === 129) style[key] = Boolean(base[key]) !== (value === 129);
    } else if (op === RESET) style = { ...base };
    else modifiers.get(op)?.(style, property);
  }
  return style;
}

// Keep adjacent text together when the only run boundary is a font or
// spelling change. Symbols are decoded independently at their original FC.
export function characterSignature(properties: readonly DocPrl[]) {
  let key = '';
  for (const { opcode, value } of properties) {
    const op = Number(opcode);
    if (toggles.has(op) || modifiers.has(op) || op === CHARACTER_STYLE || op === RESET) key += opcode + ':' + value + ',';
  }
  return key;
}
