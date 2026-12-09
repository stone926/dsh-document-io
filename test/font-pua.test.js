import assert from 'node:assert/strict';
import test from 'node:test';
import { createFontPuaResolver, glyphNameToUnicode, isFontPuaTarget } from '../dist/font-pua.js';
import { decodeGdiText, GDI_CHARSET_CHINESEBIG5 } from '../dist/font-charset.js';
import { isFontPuaConflict, MAX_FONT_PUA_ALTERNATIVES } from '../dist/font-pua-policy.js';
import { decodeSymbol, symbolFontTable } from '../dist/symbol-maps.js';

function cmapGroups(groups, format = 12) {
  const data = Buffer.alloc(16 + 12 * groups.length);
  data.writeUInt16BE(format, 0);
  data.writeUInt32BE(data.length, 4);
  data.writeUInt32BE(groups.length, 12);
  groups.forEach(([start, end, glyphId], index) => {
    const at = 16 + 12 * index;
    data.writeUInt32BE(start, at);
    data.writeUInt32BE(end, at + 4);
    data.writeUInt32BE(glyphId, at + 8);
  });
  return data;
}

function cmapPoints(points) {
  return cmapGroups(points.map(([code, glyphId]) => [code, code, glyphId]));
}

function cmap4WithGlyphArray(code, glyphId) {
  const data = Buffer.alloc(34);
  data.writeUInt16BE(4, 0);
  data.writeUInt16BE(data.length, 2);
  data.writeUInt16BE(4, 6);
  data.writeUInt16BE(code, 14);
  data.writeUInt16BE(0xffff, 16);
  data.writeUInt16BE(code, 20);
  data.writeUInt16BE(0xffff, 22);
  data.writeInt16BE(-1, 24);
  data.writeUInt16BE(1, 26);
  data.writeUInt16BE(4, 28);
  data.writeUInt16BE(glyphId + 1, 32);
  return data;
}

function cmapTable(records) {
  const header = Buffer.alloc(4 + 8 * records.length);
  header.writeUInt16BE(records.length, 2);
  let position = header.length;
  const offsets = new Map();
  records.forEach(([platform, encoding, data], index) => {
    const at = 4 + 8 * index;
    header.writeUInt16BE(platform, at);
    header.writeUInt16BE(encoding, at + 2);
    if (!offsets.has(data)) {
      offsets.set(data, position);
      position += data.length;
    }
    header.writeUInt32BE(offsets.get(data), at + 4);
  });
  return Buffer.concat([header, ...offsets.keys()]);
}

function namedPost(names) {
  const header = Buffer.alloc(34 + 2 * names.length);
  header.writeUInt32BE(0x00020000, 0);
  header.writeUInt16BE(names.length, 32);
  const custom = [];
  names.forEach((name, index) => {
    const nameIndex = typeof name === 'number' ? name : 258 + custom.length;
    header.writeUInt16BE(nameIndex, 34 + index * 2);
    if (typeof name === 'string') custom.push(Buffer.concat([Buffer.of(name.length), Buffer.from(name)]));
  });
  return Buffer.concat([header, ...custom]);
}

function sfnt(records, post, count = 3, head) {
  const maxp = Buffer.alloc(32);
  maxp.writeUInt32BE(0x00010000, 0);
  maxp.writeUInt16BE(count, 4);
  const tables = [['cmap', cmapTable(records)], ['maxp', maxp], ...(post ? [['post', post]] : [])];
  if (head) tables.push(['head', head]);
  const header = Buffer.alloc(12 + 16 * tables.length);
  header.writeUInt32BE(0x00010000, 0);
  header.writeUInt16BE(tables.length, 4);
  let offset = header.length;
  tables.forEach(([tag, data], index) => {
    const at = 12 + 16 * index;
    header.write(tag, at, 4, 'ascii');
    header.writeUInt32BE(offset, at + 8);
    header.writeUInt32BE(data.length, at + 12);
    offset += data.length;
  });
  return Buffer.concat([header, ...tables.map(([, data]) => data)]);
}

test('excludes range placeholder glyphs in a Last Resort font', () => {
  const head = Buffer.alloc(54);
  const records = [[0, 6, cmapGroups([[0x41, 0x5a, 1], [0xe020, 0xe020, 1]], 13)]];
  const named = namedPost([0, 'A', 'B']);
  assert.equal(createFontPuaResolver(sfnt(records, named, 3, head))(0xe020).text, 'A');
  head.writeUInt16BE(0x4000, 16);
  assert.equal(createFontPuaResolver(sfnt(records, named, 3, head)), undefined);
});

test('uses the exact glyph across symbol and supplementary Unicode cmap subtables', () => {
  const resolve = createFontPuaResolver(sfnt([
    [3, 0, cmap4WithGlyphArray(0xf021, 2)],
    [0, 4, cmapPoints([[0x1f642, 2], [0x100000, 2]])],
  ]));
  const expected = { text: '\u{1f642}', basis: 'reverse-cmap', glyphId: 2 };
  assert.deepEqual(resolve(0xf021), expected);
  assert.deepEqual(resolve(0x100000), expected);
  assert.deepEqual(resolve.byGlyphId(2), expected);
  assert.equal(resolve(0x21), undefined);
  assert.equal(resolve(0xe021), undefined);
  assert.equal(resolve(0xf021).conflict, undefined);
});

test('uses a symbol byte as a glyph reference and never as a Unicode reverse alias', () => {
  const resolve = createFontPuaResolver(sfnt([
    [3, 0, cmap4WithGlyphArray(0x21, 1)],
  ], namedPost([0, 'afii10017', 2])));
  assert.deepEqual(resolve(0xf021), { text: '\u0410', basis: 'glyph-name', glyphId: 1, glyphName: 'afii10017' });
});

test('uses the Macintosh standard post name order and Adobe compound name rules', () => {
  const resolve = createFontPuaResolver(sfnt([
    [3, 10, cmapPoints([[0xe020, 1], [0xe021, 2]])],
  ], namedPost([0, 36, 'f_f_i.alt'])));
  assert.deepEqual(resolve(0xe020), { text: 'A', basis: 'glyph-name', glyphId: 1, glyphName: 'A' });
  assert.deepEqual(resolve(0xe021), { text: 'ffi', basis: 'glyph-name', glyphId: 2, glyphName: 'f_f_i.alt' });
  assert.equal(glyphNameToUnicode('u1F642_uni00660069.alt'), '\u{1f642}fi');
  assert.equal(glyphNameToUnicode('dalethatafpatah'), '\u05d3\u05b2');
  assert.equal(glyphNameToUnicode('uniE000'), undefined);
  assert.equal(glyphNameToUnicode('uniD800'), undefined);
  assert.equal(glyphNameToUnicode('uni202E'), undefined);
  assert.equal(glyphNameToUnicode('u110000'), undefined);
  assert.equal(glyphNameToUnicode('A_missingName'), undefined);
  assert.equal(glyphNameToUnicode('.notdef'), undefined);
  assert.equal(isFontPuaTarget('\u{ffffd}'), false);
});

test('ranks an embedded glyph name above ambiguous aliases and an exact reverse cmap above the name', () => {
  const named = namedPost([0, 'A', 'B']);
  const aliases = [
    sfnt([[0, 4, cmapPoints([[0x41, 1], [0x42, 1], [0xe020, 1]])]], named),
    sfnt([[0, 6, cmapGroups([[0x41, 0x42, 1]], 13)], [0, 4, cmapPoints([[0xe020, 1]])]], named),
  ];
  for (const bytes of aliases) {
    const resolve = createFontPuaResolver(bytes);
    const { text, basis, glyphId, conflict } = resolve(0xe020);
    assert.deepEqual({ text, basis, glyphId }, { text: 'A', basis: 'glyph-name', glyphId: 1 });
    assert.deepEqual(conflict, { selected: { rule: 'glyph-name', text: 'A', glyphId: 1, glyphName: 'A' },
      alternatives: [{ rule: 'reverse-cmap-alias', text: 'B', glyphId: 1 }] });
  }
  const exact = createFontPuaResolver(sfnt([[0, 4, cmapPoints([[0x42, 1], [0xe020, 1]])]], named));
  const result = exact(0xe020);
  assert.equal(result.text, 'B');
  assert.deepEqual(result.conflict, { selected: { rule: 'reverse-cmap', text: 'B', glyphId: 1 },
    alternatives: [{ rule: 'glyph-name', text: 'A', glyphId: 1, glyphName: 'A' }] });
  assert.ok(isFontPuaConflict(result.conflict));
});

test('prefers the stronger cmap binding for equally ranked glyphs independent of record order', () => {
  const records = [
    [0, 4, cmapPoints([[0x41, 1], [0xe020, 1]])],
    [3, 10, cmapPoints([[0x42, 2], [0xe020, 2]])],
  ];
  const shared = [[0, 2, records[1][2]], ...records];
  for (const ordering of [records, [...records].reverse(), shared, [...shared].reverse()]) {
    const resolve = createFontPuaResolver(sfnt(ordering));
    assert.deepEqual(resolve.glyphIdsByCode(0xe020), [2, 1]);
    assert.deepEqual(resolve(0xe020), { text: 'B', basis: 'reverse-cmap', glyphId: 2,
      conflict: { selected: { rule: 'reverse-cmap', text: 'B', glyphId: 2 },
        alternatives: [{ rule: 'reverse-cmap', text: 'A', glyphId: 1 }] } });
  }
  const forwardConflict = createFontPuaResolver(sfnt([
    records[0], [3, 10, cmapPoints([[0x41, 2], [0xe020, 2]])],
  ]));
  assert.deepEqual(forwardConflict(0xe020), { text: 'A', basis: 'reverse-cmap-alias', glyphId: 2 });
});

test('prefers an ordinary Unicode form and then numerical scalar order among equal reverse aliases', () => {
  const resolve = createFontPuaResolver(sfnt([[3, 10, cmapPoints([
    [0xb5, 1], [0x3bc, 1], [0xe020, 1], [0xe021, 2], [0xfe45, 2], [0x10000, 2],
  ])]]));
  assert.equal(resolve(0xe020).text, 'μ');
  assert.equal(resolve(0xe020).conflict.alternatives[0].text, 'µ');
  assert.equal(resolve(0xe021).text, '\ufe45');
  assert.equal(resolve(0xe021).conflict.alternatives[0].text, '\u{10000}');
});

test('bounds a format 13 alias list and counts the hidden disagreements only', () => {
  const resolve = createFontPuaResolver(sfnt([
    [0, 6, cmapGroups([[0x41, 0x60, 1]], 13)], [0, 4, cmapPoints([[0xe020, 1]])],
  ], namedPost([0, 'Z', 'B'])));
  const result = resolve(0xe020);
  assert.equal(result.text, 'Z');
  assert.equal(result.conflict.alternatives.length, MAX_FONT_PUA_ALTERNATIVES);
  assert.equal(result.conflict.omittedAlternatives, 31 - MAX_FONT_PUA_ALTERNATIVES);
  assert.ok(isFontPuaConflict(result.conflict));
});

test('requires bounded tables and valid glyph indices', () => {
  assert.equal(createFontPuaResolver(sfnt([[0, 4, cmapPoints([[0xe020, 3]])]])), undefined);
  assert.equal(createFontPuaResolver(sfnt([[0, 6, cmapGroups([[0, 0x10ffff, 1]], 13)]])), undefined);
  const malformed = sfnt([[0, 4, cmapPoints([[0xe020, 1]])]], namedPost([0, 'A', 'B']));
  assert.equal(createFontPuaResolver(malformed.subarray(0, -2)), undefined);
  const resolve = createFontPuaResolver(sfnt([[0, 4, cmapPoints([[0xe020, 0]])]]));
  assert.equal(resolve.hasGlyphId(0), false);
  assert.equal(resolve.hasGlyphId(3), false);
  assert.equal(resolve.hasGlyphId(2), true);
  assert.equal(resolve.byGlyphId(0), undefined);
  assert.equal(resolve(0xe020), undefined);
});

test('resolves OpenType and Apple post 2.5 name indices', () => {
  for (const version of [0x00025000, 0x00028000]) {
    const post = Buffer.alloc(37);
    post.writeUInt32BE(version);
    post.writeUInt16BE(3, 32);
    post.writeInt8(35, 35);
    const resolve = createFontPuaResolver(sfnt([[3, 1, cmapPoints([[0xe012, 1]])]], post));
    assert.deepEqual(resolve(0xe012), { text: 'A', basis: 'glyph-name', glyphId: 1, glyphName: 'A' });
  }
});

test('a Windows symbol cmap can identify the actual encoded byte in a subset without a public cmap', () => {
  const resolve = createFontPuaResolver(sfnt([[3, 0, cmapPoints([[0x24, 1], [0xf024, 1], [0xf041, 2], [0xf042, 2]])]]));
  assert.equal(resolve.byGlyphId(1), undefined);
  assert.deepEqual(resolve.symbolBytesByGlyphId(1), [0x24]);
  assert.deepEqual(resolve.symbolBytesByGlyphId(2), [0x41, 0x42]);
  const unicodeOnly = createFontPuaResolver(sfnt([[3, 1, cmapPoints([[0xf024, 1]])]]));
  assert.deepEqual(unicodeOnly.symbolBytesByGlyphId(1), []);
});

test('ranks the actual embedded glyph and encoded byte above a competing declared font map', () => {
  const symbol = [3, 0, cmapPoints([[0xf024, 1]])];
  const unicode = [3, 10, cmapPoints([[0xf022, 1]])];
  const byteResolver = createFontPuaResolver(sfnt([symbol, unicode]));
  const [byteText, byteProof] = decodeSymbol('Symbol', 'F022', { resolver: byteResolver, fontPart: 'fixture' });
  assert.equal(byteText, '∃');
  assert.equal(byteProof.mappedByte, 0x24);
  assert.equal(byteProof.fontPart, 'fixture');
  assert.deepEqual(byteProof.conflict, { selected: { rule: 'source-symbol-byte', text: '∃', glyphId: 1, mappedByte: 0x24 },
    alternatives: [{ rule: 'declared-font-map', text: '∀', mappedByte: 0x22 }] });

  const reverse = createFontPuaResolver(sfnt([symbol, [3, 10, cmapPoints([[0x41, 1], [0xf022, 1]])]]));
  const [text, proof] = decodeSymbol('Symbol', 'F022', { resolver: reverse, fontPart: 'fixture' });
  assert.equal(text, 'A');
  assert.equal(proof.glyphId, 1);
  assert.equal(proof.rule, 'reverse-cmap');
  assert.equal(proof.symbolTable.mapSha256, symbolFontTable('Symbol').evidence.mapSha256);
  assert.equal(proof.symbolTable.declaredMapping.mappedByte, 0x22);
  assert.deepEqual(proof.conflict.alternatives.map(({ rule, text }) => [rule, text]), [
    ['source-symbol-byte', '∃'], ['declared-font-map', '∀'],
  ]);
});

test('rejects duplicate tables and table data that overlaps other structures', () => {
  const source = sfnt([[0, 4, cmapPoints([[0x41, 1], [0xe020, 1]])]]);
  const duplicate = Buffer.from(source);
  duplicate.write('cmap', 28, 4, 'ascii');
  assert.equal(createFontPuaResolver(duplicate), undefined);
  const directoryOverlap = Buffer.from(source);
  directoryOverlap.writeUInt32BE(12, 20);
  assert.equal(createFontPuaResolver(directoryOverlap), undefined);
  const tableOverlap = Buffer.from(source);
  tableOverlap.writeUInt32BE(source.readUInt32BE(20) + 4, 36);
  assert.equal(createFontPuaResolver(tableOverlap), undefined);
});

test('resolves Adobe ZapfDingbats glyph names a1 through a206 from the locked list', () => {
  assert.equal(glyphNameToUnicode('a1'), '✁');
  assert.equal(glyphNameToUnicode('a19'), '✓');
  assert.equal(glyphNameToUnicode('a20'), '✔');
  assert.equal(glyphNameToUnicode('a104'), '❤');
  assert.equal(glyphNameToUnicode('a206'), '❰');
  assert.equal(glyphNameToUnicode('a207'), undefined);
  const resolve = createFontPuaResolver(sfnt([[3, 0, cmapPoints([[0xf033, 1]])]], namedPost([0, 'a19', 2])));
  assert.deepEqual(resolve(0xf033), { text: '✓', basis: 'glyph-name', glyphId: 1, glyphName: 'a19' });
});

test('Big5 GDI charset uses Big5-HKSCS to decode Hong Kong supplementary characters', () => {
  assert.equal(decodeGdiText(Buffer.from([0x92, 0xb0]), GDI_CHARSET_CHINESEBIG5), '兛');
  assert.equal(decodeGdiText(Buffer.from([0x8d, 0x67]), GDI_CHARSET_CHINESEBIG5), '㠠');
});

