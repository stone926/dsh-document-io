import { circularMarkOutline } from './pdf-native-mark-contour.js';
import { CFF_CHARSETS, CFF_ENCODINGS, CFF_STANDARD_STRINGS } from './pdf-native-encoding-tables.js';

export type PdfCffFont =
  | { isCidKeyed: true }
  | { isCidKeyed: false; roundMarkId?: number; glyphNames: readonly string[]; builtinEncoding: ReadonlyMap<number, number> };

const MAX_SID = 64999;
const MAX_NAME_LENGTH = 127;
const validGlyphName = /^[^\s\x00-\x20\x7f-\xff()[\]{}<>/%]+$/;

export function pdfCffProgramFormat(bytes: Uint8Array): 'Type1C' | 'OpenType' | undefined {
  if (bytes[0] === 1 || bytes[0] === 2) return 'Type1C';
  if (bytes[0] === 0x4f && bytes[1] === 0x54 && bytes[2] === 0x54 && bytes[3] === 0x4f) return 'OpenType';
}

interface CffIndex {
  count: number;
  end: number;
  get(index: number): Buffer;
}

function readIndex(bytes: Buffer, start: number): CffIndex | undefined {
  if (start + 2 > bytes.length) return;
  const count = bytes.readUInt16BE(start);
  if (!count) return { count, end: start + 2, get: () => bytes.subarray(0, 0) };
  const offSize = bytes[start + 2];
  if (!offSize || offSize > 4) return;
  const directory = start + 3;
  const data = directory + (count + 1) * offSize;
  if (data > bytes.length) return;
  const offset = (index: number) => bytes.readUIntBE(directory + index * offSize, offSize);
  if (offset(0) !== 1) return;
  let last = 1;
  for (let index = 1; index <= count; index++) {
    const next = offset(index);
    if (next < last || next > bytes.length - data + 1) return;
    last = next;
  }
  return { count, end: data + last - 1, get: index => bytes.subarray(data + offset(index) - 1, data + offset(index + 1) - 1) };
}

function skipReal(bytes: Buffer, offset: number): number | undefined {
  for (; offset < bytes.length; offset++) {
    const byte = bytes[offset]!;
    const high = byte >> 4, low = byte & 15;
    if (high === 15) return low === 15 ? offset + 1 : undefined;
    if (high === 13 || low === 13) return;
    if (low === 15) return offset + 1;
  }
}

const TOP_DICT_CHARSET = 15, TOP_DICT_ENCODING = 16, TOP_DICT_CHARSTRINGS = 17, TOP_DICT_ROS = 1230;

function readTopDict(bytes: Buffer): Map<number, number> | undefined {
  const offsets = new Map<number, number>();
  const operands: number[] = [];
  for (let offset = 0; offset < bytes.length;) {
    const byte = bytes[offset++]!;
    if (byte <= 21) {
      if (byte === 12 && offset === bytes.length) return;
      const key = byte === 12 ? 1200 + bytes[offset++]! : byte;
      if (key === TOP_DICT_CHARSET || key === TOP_DICT_ENCODING || key === TOP_DICT_CHARSTRINGS || key === TOP_DICT_ROS) {
        if (offsets.has(key) || operands.length !== (key === TOP_DICT_ROS ? 3 : 1)
          || operands.some(value => !Number.isInteger(value) || value < 0)) return;
        offsets.set(key, operands[0]!);
      }
      operands.length = 0;
    } else {
      if (operands.length >= 48) return;
      if (byte >= 32 && byte <= 246) operands.push(byte - 139);
      else if (byte >= 247 && byte <= 254 && offset < bytes.length) {
        const first = byte <= 250 ? byte - 247 : byte - 251;
        operands.push((first * 256 + bytes[offset++]! + 108) * (byte <= 250 ? 1 : -1));
      } else if (byte === 28 && offset + 2 <= bytes.length) {
        operands.push(bytes.readInt16BE(offset));
        offset += 2;
      } else if (byte === 29 && offset + 4 <= bytes.length) {
        operands.push(bytes.readInt32BE(offset));
        offset += 4;
      } else if (byte === 30) {
        const end = skipReal(bytes, offset);
        if (end === undefined) return;
        operands.push(NaN);
        offset = end;
      } else return;
    }
  }
  if (!operands.length) return offsets;
}

function charsetSids(bytes: Buffer, start: number, count: number): { sids: number[]; end: number } | undefined {
  if (start <= 2) {
    const predefined = CFF_CHARSETS[start]!;
    if (count <= predefined.length) return { sids: predefined.slice(0, count), end: start };
    return;
  }
  let cursor = start;
  const format = bytes[cursor++];
  if (format === undefined || format > 2) return;
  const sids = [0];
  const size = 2 + format;
  while (sids.length < count) {
    if (cursor + size > bytes.length) return;
    const sid = bytes.readUInt16BE(cursor);
    const left = format ? bytes.readUIntBE(cursor + 2, format) : 0;
    cursor += size;
    if (sid === 0 || sid + left > MAX_SID || sids.length + left >= count) return;
    for (let index = 0; index <= left; index++) sids.push(sid + index);
  }
  return { sids, end: cursor };
}

function readEncoding(bytes: Buffer, start: number, gids: ReadonlyMap<number, number>):
  { codes: Map<number, number>; end: number } | undefined {
  const codes = new Map<number, number>();
  if (start <= 1) {
    for (const [code, sid] of CFF_ENCODINGS[start]!.entries()) {
      const gid = gids.get(sid);
      if (gid) codes.set(code, gid);
    }
    return { codes, end: start };
  }
  let cursor = start;
  const format = bytes[cursor++], count = bytes[cursor++];
  if (format === undefined || count === undefined || (format & 0x7f) > 1) return;
  const ranged = (format & 0x7f) === 1;
  let gid = 1;
  for (let index = 0; index < count; index++) {
    const first = bytes[cursor++], left = ranged ? bytes[cursor++] : 0;
    if (first === undefined || left === undefined || first + left > 255 || gid + left >= gids.size) return;
    for (let code = first; code <= first + left; code++) {
      if (codes.has(code)) return;
      codes.set(code, gid++);
    }
  }
  if (format & 0x80) {
    const supplements = bytes[cursor++];
    if (supplements === undefined || cursor + supplements * 3 > bytes.length) return;
    const seen = new Set<number>();
    for (let index = 0; index < supplements; index++) {
      const code = bytes[cursor]!, supplementalGid = gids.get(bytes.readUInt16BE(cursor + 1));
      if (!supplementalGid || seen.has(code)) return;
      seen.add(code);
      codes.set(code, supplementalGid);
      cursor += 3;
    }
  }
  return { codes, end: cursor };
}

export function readPdfCffFont(input: Uint8Array): PdfCffFont | undefined {
  const bytes = Buffer.from(input.buffer, input.byteOffset, input.byteLength);
  const headerSize = bytes[2], offSize = bytes[3];
  if (bytes[0] !== 1 || headerSize === undefined || headerSize < 4 || !offSize || offSize > 4) return;
  const names = readIndex(bytes, headerSize);
  if (names?.count !== 1 || !names.get(0).length) return;
  const dicts = readIndex(bytes, names.end);
  if (dicts?.count !== 1) return;
  const top = readTopDict(dicts.get(0));
  if (!top) return;
  const strings = readIndex(bytes, dicts.end);
  const subrs = strings && readIndex(bytes, strings.end);
  const charStringsStart = top.get(TOP_DICT_CHARSTRINGS);
  if (!strings || !subrs || charStringsStart === undefined || charStringsStart < subrs.end) return;
  const charStrings = readIndex(bytes, charStringsStart);
  if (!charStrings?.count) return;
  if (top.has(TOP_DICT_ROS)) return { isCidKeyed: true };

  const charsetStart = top.get(TOP_DICT_CHARSET) ?? 0;
  const encodingStart = top.get(TOP_DICT_ENCODING) ?? 0;
  if (charsetStart > 2 && charsetStart < subrs.end || encodingStart > 1 && encodingStart < subrs.end) return;
  const charset = charsetSids(bytes, charsetStart, charStrings.count);
  if (!charset) return;
  const glyphNames: string[] = [];
  const gids = new Map<number, number>();
  const uniqueNames = new Set<string>();
  for (const [gid, sid] of charset.sids.entries()) {
    const customIndex = sid - CFF_STANDARD_STRINGS.length;
    const custom = customIndex >= 0 && customIndex < strings.count ? strings.get(customIndex) : undefined;
    const name = custom ? custom.length <= MAX_NAME_LENGTH && custom.toString('latin1') : CFF_STANDARD_STRINGS[sid];
    if (!name || !validGlyphName.test(name) || gids.has(sid) || uniqueNames.has(name)) return;
    gids.set(sid, gid);
    uniqueNames.add(name);
    glyphNames.push(name);
  }
  const encoding = readEncoding(bytes, encodingStart, gids);
  if (!encoding) return;
  const sections = [{ start: charStringsStart, end: charStrings.end }];
  if (charsetStart > 2) sections.push({ start: charsetStart, end: charset.end });
  if (encodingStart > 1) sections.push({ start: encodingStart, end: encoding.end });
  sections.sort((left, right) => left.start - right.start);
  if (sections.some((section, index) => index > 0 && section.start < sections[index - 1]!.end)) return;
  // A dedicated mark subset has only one printable glyph. Ordinary text
  // fonts, including fonts containing normal punctuation, stay on the text path.
  const visible = glyphNames.length <= 3 ? glyphNames.filter(name => name !== '.notdef' && name !== 'space') : [];
  const id = visible.length === 1 ? glyphNames.indexOf(visible[0]!) : 0;
  const roundMarkId = id && circularMarkOutline(charStrings.get(id)) ? id : undefined;
  return { isCidKeyed: false, glyphNames, builtinEncoding: encoding.codes, ...(roundMarkId && { roundMarkId }) };
}
