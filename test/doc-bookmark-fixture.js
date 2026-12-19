import { END, NONE, ROOT, STORAGE, STREAM } from './cfb-fixture.js';

const sectorBytes = 512;
const fatSector = 0xfffffffd;
const difatSector = 0xfffffffc;
const fis = 154;
const textStart = 2048;
const payloads = (...values) => {
  const bytes = Buffer.alloc(values.length * 4);
  values.forEach((value, index) => bytes.writeUInt32LE(value, index * 4));
  return bytes;
};

function style(index, kind) {
  const body = Buffer.alloc(18);
  body.writeUInt16LE(0xffe);
  body.writeUInt16LE(0xfff0 | kind, 2);
  body.writeUInt16LE(kind === 1 ? 2 : 1, 4);
  const definition = kind === 1 ? Buffer.from([2, 0, index, 0, 0, 0]) : Buffer.alloc(2);
  const combined = Buffer.concat([Buffer.alloc(2), body, Buffer.from([1, 0, 0x73, 0, 0, 0]), definition]);
  combined.writeUInt16LE(combined.length - 2, 0);
  combined.writeUInt16LE(combined.length - 2, 8);
  return combined;
}

function oldBookmark(name, start, end, sentinel, flags) {
  const header = Buffer.alloc(8);
  header.writeUInt16LE(0xffff);
  header.writeUInt16LE(1, 2);
  header.writeUInt16LE(name.length, 6);
  const bkf = payloads(start, sentinel, flags << 16);
  return [Buffer.concat([header, Buffer.from(name, 'utf16le')]), bkf, payloads(end, sentinel)];
}

export function buildDocStreams({ occurrences = 1, tableSize = 4096, tie = false, existingBookmark = false, equationData, separatorExtra = Buffer.alloc(0) } = {}) {
  const text = '\x13 EMBED Equation.3 \x14\x01\x15'.repeat(occurrences) + '\r';
  const word = Buffer.alloc(4096);
  const table = Buffer.alloc(tableSize);
  word.writeUInt16LE(0xa5ec, 0);
  word.writeUInt16LE(0xc1, 2);
  word.writeUInt16LE(14, 32);
  word.writeUInt16LE(22, 62);
  word.writeUInt32LE(text.length, 76);
  word.writeUInt16LE(93, 152);
  word.write(text, textStart, 'utf16le');
  let cursor = 0;
  const pair = (index, bytes) => {
    word.writeUInt32LE(cursor, fis + index * 8);
    word.writeUInt32LE(bytes.length, fis + index * 8 + 4);
    bytes.copy(table, cursor);
    cursor += bytes.length;
  };
  const pieceTable = Buffer.concat([Buffer.from([2]), payloads(16, 0, text.length), Buffer.from([0, 0]), payloads(textStart), Buffer.from([0, 0])]);
  pair(33, pieceTable);
  const cps = [];
  const fieldRecords = [];
  for (let cp = 0; cp < text.length; cp++) {
    const code = text.charCodeAt(cp);
    if (code < 0x13 || code > 0x15) continue;
    cps.push(cp);
    fieldRecords.push(code, code === 0x13 ? 0x3a : code === 0x15 ? 0x80 : 0);
  }
  pair(16, Buffer.concat([payloads(...cps, text.length + 17), Buffer.from(fieldRecords)]));
  const chpx = word.subarray(5 * sectorBytes, 6 * sectorBytes);
  const feature = Buffer.from([0x55, 0x08, 1]);
  const separator = Buffer.concat([feature, Buffer.from([0x0a, 0x08, 1, 0x56, 0x08, 1, 0x03, 0x6a]), payloads(700), separatorExtra]);
  const slots = 4 * (text.length + 1);
  const propStart = (slots + text.length + 1) & ~1;
  const separatorStart = propStart + 4;
  chpx[propStart] = feature.length;
  feature.copy(chpx, propStart + 1);
  chpx[separatorStart] = separator.length;
  separator.copy(chpx, separatorStart + 1);
  for (let cp = 0; cp <= text.length; cp++) {
    chpx.writeUInt32LE(textStart + cp * 2, cp * 4);
    if (cp === text.length) continue;
    const code = text.charCodeAt(cp);
    chpx[slots + cp] = code === 0x14 ? separatorStart / 2 : code === 0x13 || code === 0x15 ? propStart / 2 : 0;
  }
  chpx[511] = text.length;
  pair(12, payloads(textStart, textStart + text.length * 2, 5));
  const styles = Buffer.alloc(20);
  styles.writeUInt16LE(18, 0);
  styles.writeUInt16LE(15, 2);
  styles.writeUInt16LE(18, 4);
  pair(1, Buffer.concat([styles, ...Array.from({ length: 15 }, (_, i) => i === 2 ? style(i, 1) : i === 10 ? style(i, 2) : Buffer.alloc(2))]));
  const papx = word.subarray(6 * sectorBytes, 7 * sectorBytes);
  payloads(textStart, textStart + text.length * 2).copy(papx);
  papx[8] = 16;
  papx[33] = 1;
  papx.writeUInt16LE(2, 34);
  papx[511] = 1;
  pair(13, payloads(textStart, textStart + text.length * 2, 6));
  if (tie || existingBookmark) {
    const parts = oldBookmark('Original', tie ? 0 : 1, 2, text.length + 1, 0x4001);
    parts.forEach((part, partIndex) => pair(21 + partIndex, part));
  }
  const native = Buffer.alloc(4096);
  const data = equationData ?? Buffer.from([5, 1, 0, 6, 0, 0x44, 0x53, 0x4d, 0x54, 0x36, 0, 0, 1, 0, 2, 0, 0x82, 0x78, 0, 0, 0]);
  native.writeUInt16LE(28);
  native.writeUInt32LE(data.length, 8);
  data.copy(native, 28);
  return { word, table, native, text };
}

function directoryEntry(bytes, id, name, type, { left = NONE, right = NONE, child = NONE, start = END, size = 0, color = 1 } = {}) {
  const entry = bytes.subarray(1024 + id * 128, 1024 + (id + 1) * 128);
  entry.write(name, 'utf16le');
  entry.writeUInt16LE((name.length + 1) * 2, 64);
  entry[66] = type;
  entry[67] = color;
  entry.writeUInt32LE(left, 68);
  entry.writeUInt32LE(right, 72);
  entry.writeUInt32LE(child, 76);
  entry.writeUInt32LE(start, 116);
  entry.writeUInt32LE(size, 120);
}

export function docBookmarkFixture(options = {}) {
  const { sectors = 128, poolName = 'ObjectPool', equationName = 'Equation Native', nestedEquation = false } = options;
  const { word, table, native, text } = buildDocStreams(options);
  const extra = Buffer.alloc(4096, 0xab);
  let next = 3;
  const streams = [word, table, extra, native].map(bytes => {
    const start = next;
    const length = Math.ceil(bytes.length / sectorBytes);
    next += length;
    return { bytes, start, size: bytes.length, length };
  });
  const [wordStream, tableStream, extraStream, nativeStream] = streams;
  const fatCount = Math.ceil(sectors / 128);
  const difatCount = Math.max(0, Math.ceil((fatCount - 109) / 127));
  const extraFatStart = sectors - fatCount - difatCount + 1;
  const difatStart = sectors - difatCount;
  if (next > extraFatStart) throw new Error('Fixture streams exceed available sectors.');
  const fatIds = [0, ...Array.from({ length: fatCount - 1 }, (_, i) => extraFatStart + i)];
  const bytes = Buffer.alloc((sectors + 1) * sectorBytes);
  const offset = id => (id + 1) * sectorBytes;
  const fatWrite = (id, value) => bytes.writeUInt32LE(value, offset(fatIds[Math.floor(id / 128)]) + (id % 128) * 4);
  Buffer.from('d0cf11e0a1b11ae1', 'hex').copy(bytes);
  Buffer.from([0x3e, 0, 3, 0, 0xfe, 0xff, 9, 0, 6, 0]).copy(bytes, 24);
  payloads(0, fatCount, 1, 0, 4096, END, 0, difatCount ? difatStart : END, difatCount).copy(bytes, 40);
  for (let i = 0; i < 109; i++) bytes.writeUInt32LE(fatIds[i] ?? NONE, 76 + i * 4);
  for (const id of fatIds) bytes.fill(0xff, offset(id), offset(id + 1));
  for (const id of fatIds) fatWrite(id, fatSector);
  for (let i = 0; i < difatCount; i++) {
    const id = difatStart + i;
    fatWrite(id, difatSector);
    for (let slot = 0; slot < 127; slot++) bytes.writeUInt32LE(fatIds[109 + i * 127 + slot] ?? NONE, offset(id) + slot * 4);
    bytes.writeUInt32LE(i + 1 === difatCount ? END : id + 1, offset(id) + 508);
  }
  fatWrite(1, 2);
  fatWrite(2, END);
  for (const { start, length, bytes: stream } of streams) {
    stream.copy(bytes, offset(start));
    for (let i = 0; i < length; i++) fatWrite(start + i, i + 1 === length ? END : start + i + 1);
  }
  directoryEntry(bytes, 0, 'Root Entry', ROOT, { child: 3 });
  directoryEntry(bytes, 1, 'WordDocument', STREAM, wordStream);
  directoryEntry(bytes, 2, '0Table', STREAM, { ...tableStream, left: nestedEquation ? NONE : 4 });
  directoryEntry(bytes, 3, poolName, STORAGE, { left: 2, right: 1, child: 5 });
  directoryEntry(bytes, 4, nestedEquation ? 'Equation Native' : 'Extra', STREAM, { ...extraStream, color: 0 });
  directoryEntry(bytes, 5, '_700', STORAGE, { child: 6 });
  directoryEntry(bytes, 6, equationName, STREAM, { ...nativeStream, left: nestedEquation ? 7 : NONE });
  if (nestedEquation) directoryEntry(bytes, 7, 'Aux', STORAGE, { child: 4 });
  return { bytes, word, table, native, extra, text, wordStream, tableStream, nativeStream, offset, fatWrite };
}
