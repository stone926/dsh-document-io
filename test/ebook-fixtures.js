import { promises as fs } from 'node:fs';
import { syncBuiltinESMExports } from 'node:module';
import { basename } from 'node:path';
import { zipSync, strToU8 } from 'fflate';

export function traceEvidenceReads(t) {
  const accessed = new Set(), open = fs.open;
  const mock = t.mock.method(fs, 'open', async (path, ...args) => {
    const handle = await open(path, ...args);
    if (typeof path === 'string' && path.endsWith('.ebjson')) {
      const read = handle.read.bind(handle);
      handle.read = (buffer, start, length, position) => {
        accessed.add(`${basename(path)}:${position}`);
        return read(buffer, start, length, position);
      };
    }
    return handle;
  });
  syncBuiltinESMExports();
  t.after(() => { mock.mock.restore(); syncBuiltinESMExports(); });
  return accessed;
}

export function epubFixture({ html = '<h1 id="start">Chapter</h1><p>body tail</p>', extra = {}, spine = '<itemref idref="chapter"/>' } = {}) {
  return Buffer.from(zipSync({
    mimetype: [strToU8('application/epub+zip'), { level: 0 }],
    'META-INF/container.xml': strToU8('<container><rootfiles><rootfile full-path="OPS/book.opf" media-type="application/oebps-package+xml"/></rootfiles></container>'),
    'OPS/book.opf': strToU8(`<package version="3.0"><metadata><title>Fixture</title></metadata><manifest><item id="chapter" href="chapter.xhtml" media-type="application/xhtml+xml"/><item id="font" href="font.otf" media-type="font/otf"/></manifest><spine>${spine}</spine></package>`),
    'OPS/chapter.xhtml': strToU8(`<html><body>${html}</body></html>`),
    ...Object.fromEntries(Object.entries(extra).map(([key, value]) => [key, strToU8(value)])),
  }));
}

export function mobiFixture({ html = '<html><body><h1>Chapter</h1><p>body tail</p></body></html>', compression = 1, exth = true, encryption = 0, version = 6, declaredLength, rawText, boundaries = [] } = {}) {
  const text = Buffer.from(html), title = Buffer.from('MOBI fixture');
  const header = Buffer.alloc(248 + (exth ? 12 + boundaries.length * 12 : 0) + title.length);
  header.writeUInt16BE(compression, 0); header.writeUInt32BE(declaredLength ?? text.length, 4); header.writeUInt16BE(1, 8); header.writeUInt16BE(4096, 10); header.writeUInt16BE(encryption, 12);
  header.write('MOBI', 16); header.writeUInt32BE(232, 20); header.writeUInt32BE(2, 24); header.writeUInt32BE(65001, 28); header.writeUInt32BE(1, 32); header.writeUInt32BE(version, 36);
  header.writeUInt32BE(header.length - title.length, 84); header.writeUInt32BE(title.length, 88); header.writeUInt32BE(0xffffffff, 108); header.writeUInt32BE(exth ? 64 : 0, 128); header.writeUInt32BE(0xffffffff, 244);
  if (exth) {
    header.write('EXTH', 248); header.writeUInt32BE(12 + boundaries.length * 12, 252); header.writeUInt32BE(boundaries.length, 256);
    for (const [index, boundary] of boundaries.entries()) { header.writeUInt32BE(121, 260 + index * 12); header.writeUInt32BE(12, 264 + index * 12); header.writeUInt32BE(boundary, 268 + index * 12); }
  }
  title.copy(header, header.length - title.length);
  const records = [header];
  if (compression === 17480) {
    const huff = Buffer.alloc(24 + 256 * 4 + 32 * 8); huff.write('HUFF'); huff.writeUInt32BE(24, 4); huff.writeUInt32BE(24, 8); huff.writeUInt32BE(24 + 256 * 4, 12);
    for (let i = 0; i < 256; i++) huff.writeUInt32BE(0x88, 24 + i * 4);
    const cdic = Buffer.alloc(20 + text.length); cdic.write('CDIC'); cdic.writeUInt32BE(16, 4); cdic.writeUInt32BE(1, 8); cdic.writeUInt32BE(0, 12); cdic.writeUInt16BE(2, 16); cdic.writeUInt16BE(0x8000 | text.length, 18); text.copy(cdic, 20);
    header.writeUInt32BE(2, 112); header.writeUInt32BE(2, 116); records.push(Buffer.from([0]), huff, cdic);
  } else if (compression === 2) {
    const encoded = [];
    for (let at = 0; at < text.length; at += 8) { const part = text.subarray(at, at + 8); encoded.push(Buffer.from([part.length]), part); }
    records.push(rawText ?? Buffer.concat(encoded));
  } else records.push(rawText ?? text);
  const pdb = Buffer.alloc(78 + records.length * 8 + 2); pdb.write('Fixture'); pdb.write('BOOKMOBI', 60); pdb.writeUInt16BE(records.length, 76);
  let offset = pdb.length;
  for (const [index, record] of records.entries()) { pdb.writeUInt32BE(offset, 78 + index * 8); offset += record.length; }
  return Buffer.concat([pdb, ...records]);
}

export function falsifyZipExpandedSize(bytes, entryName, prefix) {
  const changed = Buffer.from(bytes);
  let crc = 0xffffffff;
  for (const byte of Buffer.from(prefix)) { crc ^= byte; for (let bit = 0; bit < 8; bit++) crc = crc & 1 ? 0xedb88320 ^ crc >>> 1 : crc >>> 1; }
  crc = (crc ^ 0xffffffff) >>> 0;
  for (let at = 0; at + 46 < changed.length; at++) if (changed.readUInt32LE(at) === 0x02014b50) {
    const length = changed.readUInt16LE(at + 28), name = changed.subarray(at + 46, at + 46 + length).toString();
    if (name !== entryName) continue;
    const local = changed.readUInt32LE(at + 42), size = Buffer.byteLength(prefix);
    changed.writeUInt32LE(crc, at + 16); changed.writeUInt32LE(size, at + 24); changed.writeUInt32LE(crc, local + 14); changed.writeUInt32LE(size, local + 22); return changed;
  }
  throw new Error('ZIP entry not found');
}
