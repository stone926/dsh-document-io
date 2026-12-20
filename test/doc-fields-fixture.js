import { crc32, deflateSync } from 'node:zlib';
import { docBookmarkFixture } from './doc-bookmark-fixture.js';

const WORD_OFFSET = 2048;
const FIB_PAIRS = 154;
const CHPX = 5;
const PAPX = 6;
const SPEC = Buffer.from([0x55, 0x08, 1]);
const CONTROLS = new Set([0x13, 0x14, 0x15]);

const u32 = (...values) => {
  const result = Buffer.alloc(values.length * 4);
  values.forEach((value, index) => result.writeUInt32LE(value, index * 4));
  return result;
};

export function docSprm(opcode, operand) {
  const result = Buffer.alloc(2 + operand.length);
  result.writeUInt16LE(opcode);
  operand.copy(result, 2);
  return result;
}

function font(name, charset = 0) {
  const body = Buffer.alloc(39);
  body[3] = charset;
  const encoded = Buffer.from(name + '\0', 'utf16le');
  return Buffer.concat([Buffer.from([body.length + encoded.length]), body, encoded]);
}

function localPair(word, table, index) {
  const pair = FIB_PAIRS + 8 * index, offset = word.readUInt32LE(pair), size = word.readUInt32LE(pair + 4);
  return table.subarray(offset, offset + size);
}

export function fieldFixture(text, { types, flags, direct = new Map(), paragraph = Buffer.alloc(0), compressed = false, picture } = {}) {
  const file = docBookmarkFixture(), { word, table } = file;
  const style = Buffer.from(localPair(word, table, 1));
  const width = compressed ? 1 : 2, fcEnd = WORD_OFFSET + text.length * width;
  const chpx = word.subarray(CHPX * 512, (CHPX + 1) * 512), papx = word.subarray(PAPX * 512, (PAPX + 1) * 512);
  word.write(text, WORD_OFFSET, compressed ? 'latin1' : 'utf16le');
  word.writeUInt32LE(text.length, 76);
  chpx.fill(0);
  let cursor = 0;
  function pair(index, value) {
    word.writeUInt32LE(cursor, FIB_PAIRS + 8 * index);
    word.writeUInt32LE(value.length, FIB_PAIRS + 8 * index + 4);
    value.copy(table, cursor);
    cursor += value.length;
  }
  pair(33, Buffer.concat([Buffer.from([2]), u32(16, 0, text.length), Buffer.alloc(2), u32(compressed ? 0x40000000 + WORD_OFFSET * 2 : WORD_OFFSET), Buffer.alloc(2)]));
  const cps = [], records = [];
  let beginIndex = 0, endIndex = 0;
  const propertySlots = 4 * (text.length + 1), groupOffsets = new Map();
  let afterProperties = (propertySlots + text.length + 1) & ~1;
  for (let cp = 0; cp < text.length; cp++) {
    const code = text.charCodeAt(cp), control = CONTROLS.has(code);
    if (control) {
      cps.push(cp);
      let value = 0;
      if (code === 0x13) value = types[beginIndex++];
      if (code === 0x15) value = flags[endIndex++];
      records.push(code, value);
    }
    chpx.writeUInt32LE(WORD_OFFSET + cp * width, cp * 4);
    const property = Buffer.concat([control ? SPEC : Buffer.alloc(0), direct.get(cp) ?? Buffer.alloc(0)]);
    if (!property.length) continue;
    const key = property.toString('hex');
    let offset = groupOffsets.get(key);
    if (offset === undefined) {
      offset = afterProperties;
      groupOffsets.set(key, offset);
      chpx[offset] = property.length;
      property.copy(chpx, offset + 1);
      afterProperties = (offset + property.length + 2) & ~1;
    }
    chpx[propertySlots + cp] = offset / 2;
  }
  chpx.writeUInt32LE(fcEnd, text.length * 4);
  chpx[511] = text.length;
  pair(16, Buffer.concat([u32(...cps, text.length + 17), Buffer.from(records)]));
  pair(12, u32(WORD_OFFSET, fcEnd, CHPX));
  papx.fill(0);
  u32(WORD_OFFSET, fcEnd).copy(papx);
  papx[8] = 16;
  const upx = Buffer.concat([Buffer.from([2, 0]), paragraph]);
  if (upx.length % 2) {
    papx[32] = (upx.length + 1) / 2;
    upx.copy(papx, 33);
  } else {
    papx[33] = upx.length / 2;
    upx.copy(papx, 34);
  }
  papx[511] = 1;
  pair(13, u32(WORD_OFFSET, fcEnd, PAPX));
  pair(1, style);
  pair(15, Buffer.concat([Buffer.from([2, 0, 0, 0]), font('Times New Roman'), font('Symbol', 2)]));
  word.copy(file.bytes, file.offset(file.wordStream.start));
  table.copy(file.bytes, file.offset(file.tableStream.start));
  if (picture) {
    const extra = file.bytes.subarray(1024 + 4 * 128, 1024 + 5 * 128);
    extra.fill(0, 0, 64);
    extra.write('Data', 'utf16le');
    extra.writeUInt16LE(10, 64);
    const offset = file.offset(extra.readUInt32LE(116));
    Buffer.alloc(extra.readUInt32LE(120)).copy(file.bytes, offset);
    picture.copy(file.bytes, offset);
  }
  return { ...file, text };
}

export function docEqFieldFixture({ instruction = ' EQ \\F(v0,g) ', direct, paragraph, compressed, types = [49], flags = [0] } = {}) {
  return fieldFixture('\x13' + instruction + '\x15\r', { types, flags, direct, paragraph, compressed });
}

function chunk(kind, body) {
  const bytes = Buffer.concat([Buffer.from(kind), body]);
  const header = Buffer.alloc(4), tail = Buffer.alloc(4);
  header.writeUInt32BE(body.length);
  tail.writeUInt32BE(crc32(bytes));
  return Buffer.concat([header, bytes, tail]);
}

export function officeArtRecord(kind, version, count, body) {
  const header = Buffer.alloc(8);
  header.writeUInt16LE(count * 16 + version);
  header.writeUInt16LE(kind, 2);
  header.writeUInt32LE(body.length, 4);
  return Buffer.concat([header, body]);
}

export function docPicfPngFixture({ raw, compressed, filters = [], width = 2, height = 3, blipProperties = [0x0104], tag = 0x6e0 } = {}) {
  const bitmap = Buffer.alloc((width * 3 + 1) * height);
  for (let row = 0; row < height; row++) {
    bitmap.fill(0x42, row * (width * 3 + 1) + 1, (row + 1) * (width * 3 + 1));
    bitmap[row * (width * 3 + 1)] = filters[row] ?? 0;
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width);
  ihdr.writeUInt32BE(height, 4);
  ihdr.set([8, 2], 8);
  const payload = Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk('IHDR', ihdr),
    chunk('IDAT', compressed ?? deflateSync(raw ?? bitmap)), chunk('IEND', Buffer.alloc(0))]);
  const record = officeArtRecord;
  const options = Buffer.alloc(blipProperties.length * 6);
  for (const [index, property] of blipProperties.entries()) {
    const [id, value] = Array.isArray(property) ? property : [property, 1];
    options.writeUInt16LE(id, index * 6);
    options.writeInt32LE(value, index * 6 + 2);
  }
  const shape = record(0xf004, 15, 0, Buffer.concat([record(0xf00a, 2, 75, u32(1025, 0xa00)),
    record(0xf00b, 3, blipProperties.length, options)]));
  const blip = record(0xf01e, 0, tag, Buffer.concat([Buffer.alloc(tag === 0x6e0 ? 16 : 32), Buffer.from([255]), payload]));
  const fixed = Buffer.alloc(36);
  fixed.set([6, 6]);
  fixed.writeUInt32LE(blip.length, 20);
  const fbse = record(0xf007, 2, 6, Buffer.concat([fixed, blip]));
  const header = Buffer.alloc(68);
  header.writeUInt32LE(header.length + shape.length + fbse.length);
  header.writeUInt16LE(68, 4);
  header.writeUInt16LE(100, 6);
  return { data: Buffer.concat([header, shape, fbse]), payload };
}

export function docCachedPictureFixture({ cachedExtra = Buffer.alloc(0), picture = docPicfPngFixture(), ...options } = {}) {
  const text = '\x13 QUOTE \x01 \x14\x01\x15\r', location = 64;
  const resultCp = text.indexOf('\x14') + 1;
  const direct = new Map([[resultCp, Buffer.concat([SPEC, docSprm(0x6a03, u32(location)), cachedExtra])]]);
  const fixture = fieldFixture(text, { types: [35], flags: [0x80], direct, picture: Buffer.concat([Buffer.alloc(location, 0x21), picture.data]), ...options });
  return { ...fixture, location, payload: picture.payload, resultCp };
}
