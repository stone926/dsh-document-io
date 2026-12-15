import assert from 'node:assert/strict';
import test from 'node:test';
import { prepareWindowsMetafile } from '../dist/office/office-gdi-fonts.js';
import { rewriteEmfMissingSymbolFonts } from '../dist/office/office-metafile-symbol-rewrite.js';

function record(type, size) {
  const bytes = Buffer.alloc(size);
  bytes.writeUInt32LE(type, 0);
  bytes.writeUInt32LE(size, 4);
  return bytes;
}

function textOut(type, units, { options = 0, advances = [] } = {}) {
  const stride = type === 83 ? 1 : 2;
  const textEnd = 76 + Math.ceil(units.length * stride / 4) * 4;
  const bytes = record(type, textEnd + advances.length * 4);
  bytes.writeUInt32LE(units.length, 44);
  bytes.writeUInt32LE(76, 48);
  bytes.writeUInt32LE(options, 52);
  for (const [index, code] of units.entries()) {
    if (stride === 1) bytes[76 + index] = code;
    else bytes.writeUInt16LE(code, 76 + index * 2);
  }
  if (advances.length) {
    bytes.writeUInt32LE(textEnd, 72);
    advances.forEach((value, index) => bytes.writeInt32LE(value, textEnd + index * 4));
  }
  return bytes;
}

function metafile(records, { name = 'Webdings', headerSize = 108 } = {}) {
  const font = record(82, 104);
  font.writeUInt32LE(1, 8);
  font.writeUInt32LE(400, 28);
  font[35] = 2;
  font.write(name, 40, 'utf16le');
  const select = record(37, 12);
  select.writeUInt32LE(1, 8);
  const header = record(1, headerSize);
  header.write(' EMF', 40, 'latin1');
  const bytes = Buffer.concat([header, font, select, ...records, record(14, 20)]);
  bytes.writeUInt32LE(bytes.length, 48);
  bytes.writeUInt32LE(records.length + 4, 52);
  return bytes;
}

const replacement = 'Synthetic Unicode Font';
const target = 0x23d0;
const symbolPlans = new Map([['webdings', {
  canonicalSymbol: 'Webdings', replacementFace: replacement, verifiedPoints: new Set([target]),
}]]);

function mockWindows({ missingGlyphCount = 0, unverifiedGlyphCount = 0 } = {}) {
  const searches = [];
  const api = {
    probe(name) {
      return name === replacement ? { actual: replacement, missingGlyphCount, unverifiedGlyphCount }
        : { actual: 'Native substitute', missingGlyphCount: 0, unverifiedGlyphCount };
    },
  };
  const catalog = {
    async findCovering(points) {
      searches.push(points);
      return { families: [replacement] };
    },
  };
  const prepare = data => prepareWindowsMetafile(data, { catalog, disablePrivateRegistration: true }, api);
  return { prepare, searches };
}

test('Windows leaves supplementary Webdings records in the source encoding and reports the limit', async () => {
  for (const bytes of [
    metafile([textOut(83, [0x21, 0x7c])]),
    metafile([textOut(84, [0xf021])]),
  ]) {
    const { prepare, searches } = mockWindows();
    const result = await prepare(bytes);
    assert.equal(result.data, bytes);
    assert.equal(result.rewritten, false);
    assert.deepEqual(searches, []);
    assert.equal(result.report.fonts[0].status, 'substituted');
    assert.equal(result.report.fonts[0].basis, undefined);
    assert.match(result.report.warnings.join('\n'), /multi-unit Unicode replacements/);
  }
});

test('Windows rewrites BMP symbol text and preserves both advance coordinates per character', async () => {
  const bytes = metafile([textOut(83, [0x7c, 0x20], { options: 0x2000, advances: [12, -3, 24, 7] })]);
  const { prepare, searches } = mockWindows();
  const { data, rewritten, report } = await prepare(bytes);
  assert.equal(rewritten, true);
  assert.deepEqual(searches, [[target, 0x20]]);
  assert.equal(report.fonts[0].status, 'symbol-unicode-fallback');
  assert.equal(report.fonts[0].resolved, replacement);
  assert.match(report.fonts[0].basis, /^verified-symbol-map-unicode-fallback:/);
  assert.equal(data.subarray(108 + 40, 108 + 104).toString('utf16le').split('\0')[0], replacement);
  const text = data.subarray(108 + 104 + 12);
  assert.equal(text.readUInt32LE(0), 84);
  assert.equal(text.subarray(76, 80).toString('utf16le'), '\u23d0 ');
  const dx = text.readUInt32LE(72);
  assert.deepEqual(Array.from({ length: 4 }, (_, i) => text.readInt32LE(dx + 4 * i)), [12, -3, 24, 7]);
});

test('Windows rewrites BMP symbol text in all three EMF header versions', async () => {
  for (const headerSize of [88, 100, 108]) {
    const bytes = metafile([textOut(84, [0xf07c])], { headerSize });
    const { prepare } = mockWindows();
    const { data, rewritten } = await prepare(bytes);
    assert.equal(rewritten, true);
    assert.equal(data.readUInt32LE(4), headerSize);
    assert.equal(data.readUInt16LE(headerSize + 104 + 12 + 76), target);
  }
});

test('Windows only reports verified fallback after it rewrites the full family', async () => {
  const known = textOut(84, [0xf07c]);
  const unsupported = metafile([known, record(108, 36)]);
  const { prepare } = mockWindows();
  const data = await prepare(unsupported);
  assert.equal(data.rewritten, false);
  assert.equal(data.data, unsupported);
  assert.equal(data.report.fonts[0].status, 'substituted');
  assert.match(data.report.warnings.join('\n'), /could not rewrite its symbol text/);

  const bytes = metafile([known, textOut(84, [0xf021])]);
  const rewrite = rewriteEmfMissingSymbolFonts(bytes, symbolPlans);
  assert.equal(rewrite.data, bytes);
  assert.deepEqual([...rewrite.applied], []);
});

test('Windows declines a BMP fallback if glyph coverage is missing or unverified', async () => {
  const bytes = metafile([textOut(84, [0xf07c])]);
  for (const options of [{ missingGlyphCount: 1 }, { unverifiedGlyphCount: 1 }]) {
    const { prepare } = mockWindows(options);
    const result = await prepare(bytes);
    assert.equal(result.data, bytes);
    assert.equal(result.report.fonts[0].status, 'substituted');
    assert.equal(result.report.fonts[0].unverifiedGlyphCount, options.unverifiedGlyphCount);
  }
});
