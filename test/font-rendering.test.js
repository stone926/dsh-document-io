import { decodeWordGraphStore } from '../dist/word/word-graph-store.js';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { zipSync } from 'fflate';
import sharp from 'sharp';
import { DEFAULTS } from '../dist/document-service.js';
import { minimalBinaryDoc as doctorBinaryDocument } from './binary-doc-fixture.js';
import { cjkCharsetForFontName, decodeGdiFaceName, decodeGdiText, decodePdfFontNameBytes, fontFamiliesMatch } from '../dist/font/font-charset.js';
import { sharedFontCatalog } from '../dist/font/font-catalog.js';
import { extractTtcFace, inspectFontBuffer, parseCmap, sfntTableBuffers, validateFontContainer } from '../dist/font/font-sfnt.js';
import { rasterizeWindowsMetafileWithFonts, windowsMetafileBackend } from '../dist/office/office-gdiplus.js';
import { inspectMetafileFonts } from '../dist/office/office-metafile-inspect.js';
import { displayWmf } from '../dist/office/office-wmf-charset.js';
import { drawingLabels } from '../dist/office/office-preview-labels.js';
import { rasterizeMetafileSvg, renderMetafileToSvg } from '../dist/office/office-metafile-svg.js';
import { SvgFontResolver } from '../dist/office/office-metafile-svg-shared.js';
import { nativePdfRasterHealth, renderNativePdfPage } from '../dist/pdf/pdfium-raster.js';
import { parsePresentation } from '../dist/pptx/pptx-parser.js';
import { docBinaryOperation } from '../dist/doc/doc-binary-operations.js';
import { canonicalSymbolFont, decodeSymbol, symbolFontTable } from '../dist/font/symbol-maps.js';
import { projectWordReading } from '../dist/word/word-projector.js';
import { buildWordGraph } from '../dist/word/word-graph-build.js';
import { readXlsxWorkbook } from '../dist/xlsx/xlsx-package.js';
import { exportDelimited, exportWorkbookPortable } from '../dist/grid.js';
import { blueEmf, redWmf } from './office-image-fixtures.js';
import { buildLimits } from './word-docx-fixture.js';

function wmfRecord(type, payload) {
  const words = 3 + payload.length / 2;
  const buf = Buffer.alloc(words * 2);
  buf.writeUInt32LE(words, 0);
  buf.writeUInt16LE(type, 4);
  payload.copy(buf, 6);
  return buf;
}

function buildPlaceableWmf(records, width = 1200, height = 400, inch = 1440) {
  const body = Buffer.concat([...records, wmfRecord(0x0000, Buffer.alloc(0))]);
  const hdr = Buffer.alloc(18);
  hdr.writeUInt16LE(1, 0);
  hdr.writeUInt16LE(9, 2);
  hdr.writeUInt16LE(0x0300, 4);
  hdr.writeUInt32LE((18 + body.length) / 2, 6);
  hdr.writeUInt16LE(4, 10);
  hdr.writeUInt32LE(Math.max(...records.map(r => r.length / 2), 3), 12);
  const apm = Buffer.alloc(22);
  apm.writeUInt32LE(0x9ac6cdd7, 0);
  apm.writeInt16LE(0, 6);
  apm.writeInt16LE(0, 8);
  apm.writeInt16LE(width, 10);
  apm.writeInt16LE(height, 12);
  apm.writeUInt16LE(inch, 14);
  let sum = 0;
  for (let i = 0; i < 20; i += 2) sum ^= apm.readUInt16LE(i);
  apm.writeUInt16LE(sum, 20);
  return Buffer.concat([apm, hdr, body]);
}

function wmfCreateFont(faceNameBytes, height, charset, weight = 400, italic = 0) {
  const payload = Buffer.alloc(18 + 32);
  payload.writeInt16LE(height, 0);
  payload.writeInt16LE(weight, 8);
  payload[10] = italic;
  payload[13] = charset;
  faceNameBytes.subarray(0, 31).copy(payload, 18);
  return wmfRecord(0x02fb, payload);
}

function wmfExtTextOut(x, y, rawBytes, opts = 0, dxs = []) {
  const padded = rawBytes.length + (rawBytes.length & 1);
  const payload = Buffer.alloc(8 + padded + dxs.length * 2);
  payload.writeInt16LE(y, 0);
  payload.writeInt16LE(x, 2);
  payload.writeUInt16LE(rawBytes.length, 4);
  payload.writeUInt16LE(opts, 6);
  rawBytes.copy(payload, 8);
  dxs.forEach((dx, i) => payload.writeInt16LE(dx, 8 + padded + i * 2));
  return wmfRecord(0x0a32, payload);
}

test('WMF single-glyph text uses the drawing system charset only with consistent packets and spacing', async () => {
  function packet(x, bytes) {
    const raw = Buffer.alloc(8);
    raw.writeUInt16LE(bytes.length);
    raw.set(bytes, 2);
    raw.writeInt16LE(200, 4);
    raw.writeInt16LE(x, 6);
    return wmfRecord(0x0521, raw);
  }
  const drawing = ({ system = 134, step = 160, extra = [], charset = 0 } = {}) => buildPlaceableWmf([
    wmfRecord(0x103, Buffer.from([8, 0])), wmfRecord(0x20c, Buffer.from([0x90, 1, 0xb0, 4])),
    wmfRecord(0x12e, Buffer.from([24, 0])),
    wmfCreateFont(Buffer.from('Times New Roman'), -160, charset), wmfRecord(0x012d, Buffer.alloc(2)),
    packet(40, [82]), packet(140, [58]), packet(200, [0xb4, 0xfa]), packet(200 + step, [0xb1, 0xed]),
    packet(200 + step * 2, [0xcc, 0xfe]), packet(200 + step * 3, [0xbb, 0xf9]), ...extra,
    wmfCreateFont(Buffer.from('System'), 16, system),
  ]);
  const source = drawing(), original = Buffer.from(source);
  const copy = displayWmf(source);
  assert.deepEqual(source, original);
  assert.equal(inspectMetafileFonts(copy).usedFonts[0].charset, 134);
  assert.equal(inspectMetafileFonts(source).usedFonts[0].charset, 0);
  assert.deepEqual(drawingLabels(source).lines, ['R:代表烃基']);
  const illustrated = drawing({ extra: [wmfRecord(0x214, Buffer.alloc(4)), wmfRecord(0x213, Buffer.from([1, 0, 0, 0]))] });
  assert.equal(drawingLabels(illustrated), undefined, 'an arbitrary formula beside strokes is not readable as a sentence');
  const { svg } = await renderMetafileToSvg(copy, 600, 200);
  assert.match(svg, /代.*表.*烃.*基/u);
  for (const options of [{ system: 0 }, { system: 128 }, { step: 95 }, { charset: 2 },
    { extra: [packet(920, [0xe9])] }, { extra: [packet(920, [65, 66])] },
    { extra: [wmfExtTextOut(920, 200, Buffer.from('Text'))] }]) {
    const input = drawing(options);
    assert.equal(displayWmf(input), input);
    assert.equal(drawingLabels(input), undefined);
  }
});

test('an isolated arrow sign requires one triangular head per shaft and complete coverage of the drawing', () => {
  const words = (type, ...values) => {
    const b = Buffer.alloc(values.length * 2);
    values.forEach((v, i) => b.writeUInt16LE(v, i * 2));
    return wmfRecord(type, b);
  };
  const stroke = (x, y, u, v) => [words(0x214, y, x), words(0x213, v, u)];
  const line = y => stroke(60, y, 570, y);
  const tip = (y, x = 570) => words(0x324, 3, x, y, 520, y, 500, y - 23);
  const arrow = (...geometry) => buildPlaceableWmf([
    words(0x103, 8), words(0x20c, 480, 640), words(0x12e, 24),
    wmfCreateFont(Buffer.from('SimSun'), -100, 134), words(0x12d, 0),
    words(0x521, 2, 0xdfb4, 120, 160), words(0x521, 2, 0xafbb, 120, 260),
    words(0x521, 2, 0xc1bc, 120, 360), ...geometry,
  ], 640, 480);
  const top = [...line(200), tip(200)];
  const bottom = [...line(260), words(0x324, 3, 60, 260, 110, 260, 130, 280)];
  const delta = [...stroke(255, 410, 375, 410), ...stroke(375, 410, 315, 310), ...stroke(315, 310, 255, 410)];
  assert.deepEqual(drawingLabels(arrow(...top)).lines, ['催化剂', '→']);
  const complete = drawingLabels(arrow(...bottom, ...top, ...delta));
  assert.deepEqual(complete.lines, ['催化剂', '⇌', '△']);
  assert.equal(complete.strokeOffsets.length, 12);
  for (const other of [[...line(200), tip(200, 561)], [...top, ...line(260)], [...top, ...bottom, ...delta.slice(2)],
    [...top, ...bottom, ...delta, ...stroke(0, 0, 1, 1)], [...top, ...line(260), tip(260)]]) {
    assert.deepEqual(drawingLabels(arrow(...other)).lines, ['催化剂']);
  }
});

function buildMinimalTtf(familyName, codePoints, symbolCmap = false, fsType = 0) {
  const head = Buffer.alloc(54);
  head.writeUInt32BE(0x00010000, 0);
  head.writeUInt32BE(0x5f0f3cf5, 12);
  head.writeUInt16BE(1000, 18);

  const os2 = Buffer.alloc(78);
  os2.writeUInt16BE(1, 0);
  os2.writeUInt16BE(400, 4);
  os2.writeUInt16BE(fsType, 8);
  os2.writeUInt16BE(0x0040, 62);

  const nameUtf16 = Buffer.from(familyName, 'utf16le').swap16();
  const name = Buffer.alloc(6 + 12 + nameUtf16.length);
  name.writeUInt16BE(0, 0);
  name.writeUInt16BE(1, 2);
  name.writeUInt16BE(18, 4);
  name.writeUInt16BE(3, 6);
  name.writeUInt16BE(1, 8);
  name.writeUInt16BE(0x0409, 10);
  name.writeUInt16BE(1, 12);
  name.writeUInt16BE(nameUtf16.length, 14);
  name.writeUInt16BE(0, 16);
  nameUtf16.copy(name, 18);

  const sorted = [...new Set(codePoints)].sort((a, b) => a - b);
  const segCount = sorted.length + 1;
  const segCountX2 = segCount * 2;
  const fmt4Len = 16 + segCount * 8;
  const cmap = Buffer.alloc(12 + fmt4Len);
  cmap.writeUInt16BE(0, 0);
  cmap.writeUInt16BE(1, 2);
  cmap.writeUInt16BE(3, 4);
  cmap.writeUInt16BE(symbolCmap ? 0 : 1, 6);
  cmap.writeUInt32BE(12, 8);
  cmap.writeUInt16BE(4, 12);
  cmap.writeUInt16BE(fmt4Len, 14);
  cmap.writeUInt16BE(segCountX2, 18);
  let pos = 26;
  for (const cp of sorted) { cmap.writeUInt16BE(cp, pos); pos += 2; }
  cmap.writeUInt16BE(0xffff, pos); pos += 4;
  for (const cp of sorted) { cmap.writeUInt16BE(cp, pos); pos += 2; }
  cmap.writeUInt16BE(0xffff, pos); pos += 2;
  for (let i = 0; i < sorted.length; i++) { cmap.writeUInt16BE(((i + 1) - sorted[i]) & 0xffff, pos); pos += 2; }
  cmap.writeInt16BE(1, pos);

  const entries = [
    ['OS/2', os2],
    ['cmap', cmap],
    ['head', head],
    ['name', name],
  ];
  const headerLen = 12 + entries.length * 16;
  let offset = headerLen;
  const paddedBuffers = [];
  const dir = Buffer.alloc(headerLen);
  dir.writeUInt32BE(0x00010000, 0);
  dir.writeUInt16BE(entries.length, 4);
  entries.forEach(([tag, data], index) => {
    const pad = (4 - (data.length % 4)) % 4;
    const padded = pad ? Buffer.concat([data, Buffer.alloc(pad)]) : data;
    const rec = 12 + index * 16;
    dir.write(tag, rec, 4, 'ascii');
    dir.writeUInt32BE(0, rec + 4);
    dir.writeUInt32BE(offset, rec + 8);
    dir.writeUInt32BE(data.length, rec + 12);
    paddedBuffers.push(padded);
    offset += padded.length;
  });
  return Buffer.concat([dir, ...paddedBuffers]);
}

function buildSyntheticTtc(faces) {
  const ttcHeaderSize = 12 + faces.length * 4;
  const parts = [];
  const offsets = [];
  let cursor = ttcHeaderSize;
  for (const face of faces) {
    offsets.push(cursor);
    const numTables = face.readUInt16BE(4);
    const cloned = Buffer.from(face);
    for (let i = 0; i < numTables; i++) {
      const rec = 12 + i * 16;
      cloned.writeUInt32BE(cloned.readUInt32BE(rec + 8) + cursor, rec + 8);
    }
    parts.push(cloned);
    cursor += cloned.length;
  }
  const ttc = Buffer.alloc(ttcHeaderSize);
  ttc.write('ttcf', 0, 4, 'ascii');
  ttc.writeUInt32BE(0x00010000, 4);
  ttc.writeUInt32BE(faces.length, 8);
  offsets.forEach((off, i) => ttc.writeUInt32BE(off, 12 + i * 4));
  return Buffer.concat([ttc, ...parts]);
}

test('SFNT parser validates containers, parses names/OS2/cmap, and extracts TTC faces cleanly', () => {
  const faceA = buildMinimalTtf('DocioTestSans', [0x0041, 0x4e2d, 0x22ef], false, 0x0004);
  const faceB = buildMinimalTtf('DocioTestSymbol', [0xf04c, 0xf068], true, 0x0002);
  assert.deepEqual(validateFontContainer(faceA), { kind: 'ttf', extension: 'ttf', mimeType: 'font/ttf' });
  const [inspected] = inspectFontBuffer(faceA);
  assert.ok(inspected);
  assert.deepEqual(inspected.families, ['DocioTestSans']);
  assert.equal(inspected.embeddingPermission, 'preview-and-print');
  const cmapA = parseCmap(sfntTableBuffers(faceA, 0).get(0x636d6170));
  assert.equal(cmapA.covers(0x4e2d), true);
  assert.equal(cmapA.covers(0x22ef), true);
  assert.equal(cmapA.covers(0x4e2e), false);

  const ttc = buildSyntheticTtc([faceA, faceB]);
  assert.deepEqual(validateFontContainer(ttc), { kind: 'ttc', extension: 'ttc', mimeType: 'font/collection' });
  const extracted = extractTtcFace(ttc, 1);
  assert.ok(extracted);
  assert.deepEqual(validateFontContainer(extracted), { kind: 'ttf', extension: 'ttf', mimeType: 'font/ttf' });
  const [inspectedB] = inspectFontBuffer(extracted);
  assert.ok(inspectedB);
  assert.deepEqual(inspectedB.families, ['DocioTestSymbol']);
  assert.equal(inspectedB.isSymbol, true);
  assert.equal(inspectedB.embeddingPermission, 'restricted-license');
  const cmapB = parseCmap(sfntTableBuffers(extracted, 0).get(0x636d6170));
  assert.equal(cmapB.hasSymbolByte(0x4c), true);
  assert.equal(cmapB.hasSymbolByte(0x4d), false);
});

test('font charset utilities decode GDI/PDF raw CJK names and match cross-locale aliases', () => {
  const korean = Buffer.from([0x88, 0x61]);
  assert.equal(decodeGdiText(korean, 129), '늏');
  assert.equal(decodeGdiText(korean, 130), '가');
  assert.equal(decodeGdiText(Buffer.from('84428461d3bdf7d3d932', 'hex'), 130), 'ㄱㅏ힣漢、');
  assert.equal(decodeGdiFaceName(Buffer.from('886100', 'hex'), 130), '가');
  assert.equal(decodeGdiText(Buffer.from('847f41', 'hex'), 130), '\ufffd\x7fA');
  const gbkSongti = Buffer.from([0xcb, 0xce, 0xcc, 0xe5]);
  assert.equal(decodeGdiFaceName(gbkSongti, 134), '宋体');
  assert.equal(decodeGdiFaceName(gbkSongti, 0), '宋体');
  assert.equal(decodePdfFontNameBytes(gbkSongti), '宋体');
  assert.equal(decodePdfFontNameBytes(Buffer.from('ABCDEF+SymbolMT', 'ascii')), 'ABCDEF+SymbolMT');
  assert.equal(decodeGdiText(Buffer.from([0xd6, 0xd0, 0xce, 0xc4]), 134, '宋体'), '中文');
  assert.equal(cjkCharsetForFontName('宋体'), 134);
  assert.equal(cjkCharsetForFontName('ABCDEF+方正小标宋_GBK'), 134);
  assert.equal(cjkCharsetForFontName('Hiragino Sans'), 128);
  assert.equal(cjkCharsetForFontName('Malgun Gothic'), 129);
  assert.equal(cjkCharsetForFontName('MingLiU'), 136);
  assert.equal(fontFamiliesMatch('宋体', 'SimSun'), true);
  assert.equal(fontFamiliesMatch('黑体', 'SimHei'), true);
});

test('MT Extra symbol map decodes verified MathType codepoints and leaves unverified fragments unmapped', () => {
  assert.equal(canonicalSymbolFont('MT Extra'), 'mt extra');
  assert.equal(canonicalSymbolFont('MTExtra'), 'mt extra');
  const table = symbolFontTable('MT Extra');
  assert.ok(table);
  assert.equal(table.evidence.mapVersion, 'mathtype-mtextra-unicode-v1');
  for (const [hex, expected] of [
    ['4C', '⋯'], ['F04C', '⋯'], ['4D', '⋮'], ['4F', '⋱'], ['51', '∵'],
    ['68', 'ℏ'], ['6C', 'ℓ'], ['6D', '∓'], ['49', '⋂'], ['70', '≺'], ['61', '↦'],
  ]) {
    const [char, evidence] = decodeSymbol('MT Extra', hex);
    assert.equal(char, expected);
    assert.equal(evidence.mapVersion, 'mathtype-mtextra-unicode-v1');
    assert.equal(evidence.mapSha256, table.evidence.mapSha256);
  }
  assert.equal(decodeSymbol('MT Extra', '31')[0], undefined);
  assert.equal(decodeSymbol('MT Extra', '36')[0], undefined);
  assert.equal(decodeSymbol('Symbol', 'F0BD')[0], '⏐');
  assert.equal(decodeSymbol('Symbol', 'F0BE')[0], '⎯');
});

test('WMF inspection and preview dispatch Korean byte records through the active LOGFONT', async () => {
  const bytes = buildPlaceableWmf([
    wmfCreateFont(Buffer.from('Batang\0'), -200, 129), wmfRecord(0x012d, Buffer.from([0, 0])),
    wmfExtTextOut(10, 80, Buffer.from([0x88, 0x61])),
    wmfCreateFont(Buffer.from('Batang\0'), -200, 130), wmfRecord(0x012d, Buffer.from([1, 0])),
    wmfExtTextOut(300, 80, Buffer.from([0x88, 0x61])),
  ]);
  const { fonts } = inspectMetafileFonts(bytes);
  assert.deepEqual(fonts.find(font => font.charset === 129).sampleCodePoints, [0xb28f]);
  assert.deepEqual(fonts.find(font => font.charset === 130).sampleCodePoints, [0xac00]);
  const { svg } = await renderMetafileToSvg(bytes, 300, 100);
  assert.ok(svg.includes('늏') && svg.includes('가'));
});

test('a private GDI symbol byte needs its own rendering slot and a Unicode record retains its literal', async () => {
  const cmap = parseCmap(sfntTableBuffers(buildMinimalTtf('Private GDI', [0xf041, 0x62], true), 0).get(0x636d6170));
  const font = { charset: 2, faceName: 'Private GDI', weight: 400, italic: false };
  const resolver = new SvgFontResolver({ findExact: async () => ({ isSymbol: true }), cmapOf: async () => cmap });
  assert.equal((await resolver.decodeRun(font, Buffer.from('Ab4'))).text, '\uf041b□');
  assert.equal((await resolver.decodeRun(font, 'Ab4')).text, 'Ab4');
  const missing = new SvgFontResolver({ findExact: async () => undefined });
  assert.equal((await missing.decodeRun(font, Buffer.from('A'))).text, '□');
});

test('cross-platform metafile-svg renders calibration WMF/EMF and MathType formulas with dx and CJK text', async () => {
  for (const [bytes, color] of [[redWmf(), [255, 0, 0, 255]], [blueEmf(), [0, 0, 255, 255]]]) {
    const { png } = await rasterizeMetafileSvg(bytes, 96, 48, 1024 * 1024);
    const { data, info } = await sharp(png).ensureAlpha().raw().toBuffer({ resolveWithObject: true });
    assert.deepEqual([info.width, info.height], [96, 48]);
    const center = ((info.height >> 1) * info.width + (info.width >> 1)) * 4;
    assert.deepEqual([...data.subarray(center, center + 4)], color);
    assert.equal(data[3], 0);
  }

  const mathWmf = buildPlaceableWmf([
    wmfRecord(0x020b, Buffer.from([0, 0, 0, 0])),
    wmfRecord(0x020c, Buffer.from([0x90, 0x01, 0xb0, 0x04])),
    wmfRecord(0x012e, Buffer.from([0x19, 0x00])),
    wmfRecord(0x02fa, Buffer.from([0, 0, 12, 0, 0, 0, 0, 0, 0, 0])),
    wmfRecord(0x012d, Buffer.from([0, 0])),
    wmfRecord(0x0214, Buffer.from([0xc8, 0x00, 0x64, 0x00])),
    wmfRecord(0x0213, Buffer.from([0xc8, 0x00, 0x58, 0x02])),
    wmfCreateFont(Buffer.from('MT Extra\0', 'ascii'), -240, 2),
    wmfRecord(0x012d, Buffer.from([1, 0])),
    wmfRecord(0x0214, Buffer.from([0xfa, 0x00, 0x80, 0x02])),
    wmfExtTextOut(0, 0, Buffer.from([0x4c])),
    wmfCreateFont(Buffer.from('Times New Roman\0', 'ascii'), -240, 0),
    wmfRecord(0x012d, Buffer.from([2, 0])),
    wmfRecord(0x0214, Buffer.from([0xa0, 0x00, 0x80, 0x00])),
    wmfExtTextOut(0, 0, Buffer.from('ab', 'ascii'), 0, [300, 120]),
    wmfCreateFont(Buffer.from([0xcb, 0xce, 0xcc, 0xe5, 0x00]), -200, 134),
    wmfRecord(0x012d, Buffer.from([3, 0])),
    wmfRecord(0x0214, Buffer.from([0x40, 0x01, 0x80, 0x03])),
    wmfExtTextOut(0, 0, Buffer.from([0xd6, 0xd0, 0xce, 0xc4])),
  ], 1200, 400);

  const inspected = inspectMetafileFonts(mathWmf);
  assert.ok(inspected);
  assert.ok(inspected.fonts.some(f => f.faceName === 'MT Extra' && f.symbolBytes.includes(0x4c)));
  assert.ok(inspected.fonts.some(f => f.faceName === '宋体'));

  const built = await renderMetafileToSvg(mathWmf, 300, 100);
  assert.match(built.svg, /<line x1="100" y1="200" x2="600" y2="200"/);
  assert.match(built.svg, /⋯/);
  assert.match(built.svg, /<tspan x="128">a<\/tspan><tspan x="428">b<\/tspan>/);
  assert.match(built.svg, /中文/);
  assert.ok(built.fontReport.fonts.some(f => f.requested === 'MT Extra' && f.status === 'symbol-unicode-fallback'));

  const rendered = await rasterizeMetafileSvg(mathWmf, 300, 100, 1024 * 1024);
  const raw = await sharp(rendered.png).ensureAlpha().raw().toBuffer();
  let ink = 0;
  for (let i = 3; i < raw.length; i += 4) if (raw[i] > 16) ink++;
  assert.ok(ink > 200);

  const glyphIndexWmf = buildPlaceableWmf([
    wmfRecord(0x020b, Buffer.from([0, 0, 0, 0])),
    wmfRecord(0x020c, Buffer.from([0x90, 0x01, 0xb0, 0x04])),
    wmfCreateFont(Buffer.from('Times New Roman\0', 'ascii'), -200, 0),
    wmfRecord(0x012d, Buffer.from([0, 0])),
    wmfExtTextOut(50, 200, Buffer.from([0x01, 0x00]), 0x10),
  ], 1200, 400);
  const giBuilt = await renderMetafileToSvg(glyphIndexWmf, 200, 80);
  assert.ok(giBuilt.fontReport.warnings.some(w => w.includes('raw glyph indices')));
  assert.ok(giBuilt.fontReport.fonts.some(f => f.glyphIndexUsed === true));
});

test('Windows GDI+ metafile pipeline resolves MT Extra via private registration and Unicode fallback when absent', { skip: !windowsMetafileBackend }, async () => {
  const mtExtraWmf = buildPlaceableWmf([
    wmfRecord(0x020b, Buffer.from([0, 0, 0, 0])),
    wmfRecord(0x020c, Buffer.from([0x90, 0x01, 0x20, 0x03])),
    wmfRecord(0x012e, Buffer.from([0x18, 0x00])),
    wmfCreateFont(Buffer.from('MT Extra\0', 'ascii'), -280, 2),
    wmfRecord(0x012d, Buffer.from([0, 0])),
    wmfExtTextOut(100, 260, Buffer.from([0x4c])),
  ], 800, 400);

  const normal = await rasterizeWindowsMetafileWithFonts(mtExtraWmf, 200, 100, 1024 * 1024);
  assert.ok(normal.png.length > 0);
  assert.ok(normal.fontReport.fonts.some(f => f.requested === 'MT Extra' && ['exact', 'private-registered', 'symbol-unicode-fallback'].includes(f.status)));

  const simulatedBare = await rasterizeWindowsMetafileWithFonts(mtExtraWmf, 200, 100, 1024 * 1024, undefined, { disablePrivateRegistration: true });
  assert.ok(simulatedBare.png.length > 0);
  const raw = await sharp(simulatedBare.png).ensureAlpha().raw().toBuffer();
  let ink = 0;
  for (let i = 3; i < raw.length; i += 4) if (raw[i] > 16) ink++;
  assert.ok(ink > 40);
});

test('PDFium cross-platform fallback renders non-embedded CID CJK PDF with ToUnicode', async t => {
  const health = await nativePdfRasterHealth({});
  if (health.fontPolicy.missing?.includes('zh-cn')) {
    t.skip('Host has no installed zh-cn fallback font');
    return;
  }
  const stream = 'BT /F1 24 Tf 10 50 Td <00010002> Tj ET\n';
  const toUni = `/CIDInit /ProcSet findresource begin\n12 dict begin begincmap\n/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n/CMapName /Adobe-Identity-UCS def /CMapType 2 def\n1 begincodespacerange <0000> <FFFF> endcodespacerange\n2 beginbfchar\n<0001> <4E2D>\n<0002> <6587>\nendbfchar\nendcmap CMapName currentdict /CMap defineresource pop end end\n`;
  const objs = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 120 100] /Resources << /Font << /F1 4 0 R >> >> /Contents 7 0 R >>',
    '<< /Type /Font /Subtype /Type0 /BaseFont /SyntheticNonExist /Encoding /Identity-H /DescendantFonts [5 0 R] /ToUnicode 6 0 R >>',
    '<< /Type /Font /Subtype /CIDFontType2 /BaseFont /SyntheticNonExist /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /FontDescriptor << /Type /FontDescriptor /FontName /SyntheticNonExist /Flags 4 /FontBBox [0 -200 1000 800] /ItalicAngle 0 /Ascent 800 /Descent -200 /CapHeight 700 /StemV 80 >> /DW 1000 >>',
    `<< /Length ${Buffer.byteLength(toUni)} >>\nstream\n${toUni}endstream`,
    `<< /Length ${Buffer.byteLength(stream)} >>\nstream\n${stream}endstream`,
  ];
  let pdf = '%PDF-1.4\n';
  const offs = [0];
  objs.forEach((b, i) => { offs.push(Buffer.byteLength(pdf)); pdf += `${i + 1} 0 obj\n${b}\nendobj\n`; });
  const xref = Buffer.byteLength(pdf);
  pdf += `xref\n0 ${offs.length}\n0000000000 65535 f \n${offs.slice(1).map(o => `${String(o).padStart(10, '0')} 00000 n \n`).join('')}trailer\n<< /Size ${offs.length} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`;

  const dir = await mkdtemp(join(tmpdir(), 'docio-pdf-fallback-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const source = join(dir, 'cid.pdf');
  const outDir = join(dir, 'out');
  await writeFile(source, Buffer.from(pdf));
  const rendered = await renderNativePdfPage(source, outDir, {}, 1);
  const png = await readFile(join(outDir, rendered.artifacts.image));
  const raw = await sharp(png).ensureAlpha().raw().toBuffer();
  let nonWhite = 0;
  for (let i = 0; i < raw.length; i += 4) if (raw[i] < 245 || raw[i + 1] < 245 || raw[i + 2] < 245) nonWhite++;
  assert.ok(nonWhite > 100);
});

test('XLSX decodes Wingdings rich-text runs and cell-style symbol fonts while preserving ordinary cells', async () => {
  const parts = {
    '[Content_Types].xml': Buffer.from(`<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`),
    '_rels/.rels': Buffer.from(`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
    'xl/workbook.xml': Buffer.from(`<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>`),
    'xl/_rels/workbook.xml.rels': Buffer.from(`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`),
    'xl/styles.xml': Buffer.from(`<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><name val="Calibri"/></font><font><name val="Symbol"/></font></fonts><cellXfs count="2"><xf fontId="0" numFmtId="0"/><xf fontId="1" numFmtId="0"/></cellXfs></styleSheet>`),
    'xl/sharedStrings.xml': Buffer.from(`<?xml version="1.0" encoding="UTF-8"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="3" uniqueCount="3"><si><r><rPr><rFont val="Wingdings"/></rPr><t>&#xF076;</t></r><r><rPr><rFont val="Calibri"/></rPr><t> item</t></r></si><si><t>a&#xF8EB;</t></si><si><t>v</t></si></sst>`),
    'xl/worksheets/sheet1.xml': Buffer.from(`<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s" s="1"><v>1</v></c><c r="C1" t="s" s="0"><v>2</v></c><c r="D1" s="1"><v>42</v></c><c r="E1" t="str"><f>&quot;&#xE100;&quot;</f><v>&#xE100;</v></c><c r="F1" t="inlineStr"><is><t>[U+E100]</t></is></c></row></sheetData></worksheet>`),
  };
  const { book } = await readXlsxWorkbook(Buffer.from(zipSync(parts)), DEFAULTS);
  const cells = book.sheets[0].cells;
  assert.equal(cells.find(c => c.address === 'A1').readingValue, '❖ item');
  assert.equal(cells.find(c => c.address === 'A1').value, '\uf076 item');
  assert.equal(cells.find(c => c.address === 'B1').readingValue, 'a⎛');
  assert.equal(cells.find(c => c.address === 'B1').value, 'a\uf8eb');
  assert.equal(cells.find(c => c.address === 'C1').value, 'v');
  assert.equal(cells.find(c => c.address === 'D1').value, '42');
  const formula = cells.find(c => c.address === 'E1');
  assert.equal(formula.formula, '="\ue100"');
  assert.equal(formula.cached.value, '\ue100');
  assert.equal(formula.cached.readingValue, '[unknown symbol]');
  assert.equal(formula.unresolvedSymbols[0].scalarIndex, 0);
  const literal = cells.find(c => c.address === 'F1');
  assert.equal(literal.value, '[U+E100]');
  assert.equal(literal.unresolvedSymbols, undefined);
  const normalized = await readXlsxWorkbook(Buffer.from(zipSync(parts)), DEFAULTS, undefined, 'normalized-file');
  const mapped = normalized.book.sheets[0].cells.find(c => c.address === 'A1').symbolMappings[0];
  assert.equal(mapped.recovery.sourceLayer, 'normalized');
  const opts = { selection: { sheet: book.sheets[0].name } };
  assert.match(exportWorkbookPortable(book, opts, 'markdown'), /a⎛/u);
  assert.match(exportDelimited(book, ',', opts).bytes.toString(), /\uf076 item,a\uf8eb,v,42/u);
});

test('PPTX decodes Wingdings buChar bullets along the list style inheritance chain', async t => {
  const parts = {
    '[Content_Types].xml': Buffer.from(`<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`),
    '_rels/.rels': Buffer.from(`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>`),
    'ppt/presentation.xml': Buffer.from(`<?xml version="1.0" encoding="UTF-8"?><p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>`),
    'ppt/_rels/presentation.xml.rels': Buffer.from(`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>`),
    'ppt/slides/slide1.xml': Buffer.from(`<?xml version="1.0" encoding="UTF-8"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="List"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:buFont typeface="Wingdings"/><a:buChar char="u"/></a:lvl1pPr></a:lstStyle><a:p><a:pPr lvl="0"/><a:r><a:t>Inherited diamond bullet</a:t></a:r></a:p><a:p><a:pPr><a:buFont typeface="Wingdings"/><a:buChar char="v"/></a:pPr><a:r><a:t>Explicit diamondx bullet</a:t></a:r></a:p><a:p><a:pPr><a:buFont typeface="Webdings"/><a:buChar char="&#xF06E;"/></a:pPr><a:r><a:t>Webdings circle</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`),
  };
  const dir = await mkdtemp(join(tmpdir(), 'docio-pptx-bullets-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const source = join(dir, 'bullets.pptx');
  const outDir = join(dir, 'out');
  await writeFile(source, Buffer.from(zipSync(parts)));
  await parsePresentation(source, outDir, DEFAULTS, 'test-fp');
  const view = await readFile(join(outDir, 'view.txt'), 'utf8');
  assert.match(view, /◆ Inherited diamond bullet/);
  assert.match(view, /❖ Explicit diamondx bullet/);
  assert.match(view, /⬤ Webdings circle/);
});

test('DOCX resolves theme font slots from word/theme/theme1.xml without THEME_FONT_UNRESOLVED', async () => {
  const parts = {
    '[Content_Types].xml': Buffer.from(`<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>`),
    '_rels/.rels': Buffer.from(`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`),
    'word/_rels/document.xml.rels': Buffer.from(`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>`),
    'word/theme/theme1.xml': Buffer.from(`<?xml version="1.0" encoding="UTF-8"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface="DengXian"/><a:cs typeface="Arial"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="SimSun"/><a:cs typeface="Arial"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>`),
    'word/document.xml': Buffer.from(`<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:rPr><w:rFonts w:asciiTheme="majorHAnsi"/></w:rPr><w:t>\uF061</w:t></w:r></w:p></w:body></w:document>`),
  };
  const graph = await buildWordGraph(Buffer.from(zipSync(parts)), { origin: 'original', limits: buildLimits(), metafileRenderer: true });
  assert.equal(graph.issues.some(issue => issue.code === 'THEME_FONT_UNRESOLVED'), false);
  const faces = await sharedFontCatalog().allFaces();
  assert.ok(Array.isArray(faces));
});

test('binary DOC reading decodes sprmCSymbol (0x6A09) placeholders and PUA Symbol runs', async t => {
  const ffnEntry = (name, charset) => {
    const utf16 = Buffer.from(name + '\0', 'utf16le');
    const body = Buffer.alloc(39 + utf16.length);
    body[3] = charset;
    utf16.copy(body, 39);
    return Buffer.concat([Buffer.from([body.length]), body]);
  };
  const sttbfFfn = Buffer.concat([
    Buffer.from([0x03, 0x00, 0x00, 0x00]),
    ffnEntry('Symbol', 2),
    ffnEntry('MT Extra', 2),
    ffnEntry('Webdings', 2),
  ]);
  const textFc = 2048;
  const textChars = Buffer.from('(A(((\uf8eb(\r', 'utf16le');
  const fkp = Buffer.alloc(512);
  const ends = Array.from({ length: textChars.length / 2 + 1 }, (_, index) => textFc + index * 2);
  ends.forEach((v, i) => fkp.writeUInt32LE(v, i * 4));
  const grpprls = [
    Buffer.from([0x09, 0x6a, 0x00, 0x00, 0xae, 0xf0]),
    Buffer.alloc(0),
    Buffer.from([0x09, 0x6a, 0x01, 0x00, 0x4c, 0xf0]),
    Buffer.from([0x09, 0x6a, 0x02, 0x00, 0x79, 0xf0]),
    Buffer.alloc(0),
    Buffer.from([0x51, 0x4a, 0x00, 0x00]),
    Buffer.from([0x09, 0x6a, 0x02, 0x00, 0x7f, 0xf0]),
    Buffer.alloc(0),
  ];
  let chunkPos = 510;
  const ptrBase = ends.length * 4;
  grpprls.forEach((grp, idx) => {
    if (!grp.length) {
      fkp[ptrBase + idx] = 0;
    } else {
      const start = (chunkPos - (1 + grp.length)) & ~1;
      fkp[start] = grp.length;
      grp.copy(fkp, start + 1);
      fkp[ptrBase + idx] = start / 2;
      chunkPos = start;
    }
  });
  fkp[511] = grpprls.length;

  const clx = Buffer.alloc(21);
  clx[0] = 2;
  clx.writeUInt32LE(16, 1);
  clx.writeUInt32LE(0, 5);
  clx.writeUInt32LE(textChars.length / 2, 9);
  clx.writeUInt32LE(textFc, 15);

  const bteChpx = Buffer.alloc(12);
  bteChpx.writeUInt32LE(textFc, 0);
  bteChpx.writeUInt32LE(textFc + textChars.length, 4);
  bteChpx.writeUInt32LE(5, 8);

  const cfb = Buffer.from(doctorBinaryDocument());
  const docStream = cfb.subarray(512 * 3, 512 * 3 + 4096);
  const tableStream = cfb.subarray(512 * 11, 512 * 11 + 4096);
  tableStream.fill(0);
  sttbfFfn.copy(tableStream, 0);
  const bteOff = sttbfFfn.length;
  bteChpx.copy(tableStream, bteOff);
  const clxOff = bteOff + bteChpx.length;
  clx.copy(tableStream, clxOff);

  docStream.writeUInt32LE(textChars.length / 2, 76);
  const setPair = (idx, fc, lcb) => {
    docStream.writeUInt32LE(fc, 154 + idx * 8);
    docStream.writeUInt32LE(lcb, 154 + idx * 8 + 4);
  };
  setPair(12, bteOff, bteChpx.length);
  setPair(15, 0, sttbfFfn.length);
  setPair(33, clxOff, clx.length);
  docStream.fill(0, textFc, textFc + 512);
  textChars.copy(docStream, textFc);
  fkp.copy(docStream, 2560);

  const workDir = await mkdtemp(join(tmpdir(), 'docio-doc-sym-'));
  t.after(() => rm(workDir, { recursive: true, force: true }));
  const source = join(workDir, 'sym.doc');
  const outDir = join(workDir, 'out');
  await writeFile(source, cfb);
  await docBinaryOperation('word_binary', source, outDir, {});
  const graph = decodeWordGraphStore(await readFile(join(outDir, 'word-graph.jsonl')));
  const projected = projectWordReading(graph, { uri: route => 'docio://sym/' + route });
  const text = projected.lines.join('\n');
  assert.ok(text.startsWith('→A⋯⊖(⎛[unknown symbol]'));
  assert.ok(graph.issues.some(issue => issue.code === 'DOC_BINARY_SYMBOL_UNMAPPED'));
});
