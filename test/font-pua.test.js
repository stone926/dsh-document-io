import assert from 'node:assert/strict';
import test from 'node:test';
import { createFontPuaResolver, glyphNameToUnicode, isFontPuaTarget } from '../dist/font/font-pua.js';
import { decodeGdiText, GDI_CHARSET_CHINESEBIG5 } from '../dist/font/font-charset.js';
import { isFontPuaConflict, MAX_FONT_PUA_ALTERNATIVES, selectFontPuaCandidate } from '../dist/font/font-pua-policy.js';
import { currentRecoveryMode, withRecoveryMode } from '../dist/recovery-policy.js';
import { decodeSymbol, symbolFontTable } from '../dist/font/symbol-maps.js';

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

function cmapVariation(selector, base, glyphId) {
  const isDefault = glyphId === undefined;
  const data = Buffer.alloc(isDefault ? 29 : 30);
  data.writeUInt16BE(14, 0);
  data.writeUInt32BE(data.length, 2);
  data.writeUInt32BE(1, 6);
  data.writeUIntBE(selector, 10, 3);
  data.writeUInt32BE(21, isDefault ? 13 : 17);
  data.writeUInt32BE(1, 21);
  data.writeUIntBE(base, 25, 3);
  if (!isDefault) data.writeUInt16BE(glyphId, 28);
  return data;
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
  const records = [[0, 4, cmapPoints([[0x41, 1], [0xe020, 1]])]];
  assert.equal(createFontPuaResolver(sfnt(records, undefined, 3, head))(0xe020).text, 'A');
  head.writeUInt16BE(0x4000, 16);
  assert.equal(createFontPuaResolver(sfnt(records, undefined, 3, head)), undefined);
});

test('uses the exact glyph across symbol and supplementary Unicode cmap subtables', () => {
  const resolve = createFontPuaResolver(sfnt([
    [3, 0, cmap4WithGlyphArray(0xf021, 2)],
    [0, 4, cmapPoints([[0x1f642, 2], [0x100000, 2]])],
  ]));
  for (const code of [0xf021, 0x100000]) {
    const { recovery, ...mapping } = resolve(code);
    assert.deepEqual(mapping, { text: '\u{1f642}', basis: 'reverse-cmap', glyphId: 2 });
    assert.equal(recovery.derivation, 'nominal-glyph-equivalence');
    assert.equal(recovery.evidenceStatus, 'supported');
  }
  assert.equal(resolve.byGlyphId(2), undefined);
  assert.equal(withRecoveryMode('heuristic', () => resolve.byGlyphId(2).text), '\u{1f642}');
  assert.equal(resolve(0x21), undefined);
  assert.equal(resolve(0xe021), undefined);
  assert.equal(resolve(0xf021).conflict, undefined);
});

test('uses a symbol byte as a glyph reference and never as a Unicode reverse alias', () => {
  const resolve = createFontPuaResolver(sfnt([
    [3, 0, cmap4WithGlyphArray(0x21, 1)],
  ], namedPost([0, 'afii10017', 2])));
  assert.equal(resolve(0xf021), undefined);
  const { recovery, ...mapping } = withRecoveryMode('heuristic', () => resolve(0xf021));
  assert.deepEqual(mapping, { text: '\u0410', basis: 'glyph-name', glyphId: 1, glyphName: 'afii10017' });
  assert.equal(recovery.derivation, 'heuristic');
});

test('uses the Macintosh standard post name order and Adobe compound name rules', () => {
  const resolve = createFontPuaResolver(sfnt([
    [3, 10, cmapPoints([[0xe020, 1], [0xe021, 2]])],
  ], namedPost([0, 36, 'f_f_i.alt'])));
  assert.equal(resolve(0xe020).text, 'A');
  assert.equal(resolve(0xe020).recovery.derivation, 'conventional-mapping');
  assert.equal(resolve(0xe021), undefined);
  assert.equal(withRecoveryMode('heuristic', () => resolve(0xe021).text), 'ffi');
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

test('admits an explicit Unicode name when its source glyph is bound', () => {
  const resolve = createFontPuaResolver(sfnt([[0, 4, cmapPoints([[0xe100, 1], [0xe101, 2]])]],
    namedPost([0, 'uni03B1', 'u1F600.alt'])));
  for (const mode of ['strict', 'heuristic']) withRecoveryMode(mode, () => {
    assert.equal(resolve(0xe100).text, 'α');
    assert.equal(resolve(0xe101).text, '😀');
    assert.equal(resolve(0xe100).recovery.derivation, 'conventional-mapping');
    assert.equal(resolve(0xe102), undefined);
  });
});

test('retains competing glyph names and cmap aliases unresolved', () => {
  const named = namedPost([0, 'A', 'B']);
  const aliases = [
    sfnt([[0, 4, cmapPoints([[0x41, 1], [0x42, 1], [0xe020, 1]])]], named),
    sfnt([[0, 6, cmapGroups([[0x41, 0x42, 1]], 13)], [0, 4, cmapPoints([[0xe020, 1]])]], named),
  ];
  for (const bytes of aliases) {
    const resolve = createFontPuaResolver(bytes);
    assert.equal(resolve(0xe020), undefined);
    assert.equal(withRecoveryMode('heuristic', () => resolve(0xe020)), undefined);
  }
  const exact = createFontPuaResolver(sfnt([[0, 4, cmapPoints([[0x42, 1], [0xe020, 1]])]], named));
  assert.equal(exact(0xe020), undefined);
});

test('rejects contradictory source cmap bindings in either mode regardless of record order', () => {
  const records = [
    [0, 4, cmapPoints([[0x41, 1], [0xe020, 1]])],
    [3, 10, cmapPoints([[0x42, 2], [0xe020, 2]])],
  ];
  const shared = [[0, 2, records[1][2]], ...records];
  for (const ordering of [records, [...records].reverse(), shared, [...shared].reverse()]) {
    const resolve = createFontPuaResolver(sfnt(ordering));
    assert.deepEqual(resolve.glyphIdsByCode(0xe020), [2, 1]);
    assert.equal(resolve.candidatesByCode(0xe020).binding, 'conflicting');
    assert.equal(resolve(0xe020), undefined);
    assert.equal(withRecoveryMode('heuristic', () => resolve(0xe020)), undefined);
  }
  const forwardConflict = createFontPuaResolver(sfnt([
    records[0], [3, 10, cmapPoints([[0x41, 2], [0xe020, 2]])],
  ]));
  assert.equal(forwardConflict(0xe020), undefined);
});

test('does not use normalization or scalar order to settle equal reverse aliases', () => {
  const resolve = createFontPuaResolver(sfnt([[3, 10, cmapPoints([
    [0xb5, 1], [0x3bc, 1], [0xe020, 1], [0xe021, 2], [0xfe45, 2], [0x10000, 2],
  ])]]));
  assert.equal(resolve(0xe020), undefined);
  assert.equal(withRecoveryMode('heuristic', () => resolve(0xe020)), undefined);
  assert.equal(withRecoveryMode('heuristic', () => resolve(0xe021)), undefined);
});

test('bounds a format 13 alias list without promoting a visible candidate above hidden alternatives', () => {
  const resolve = createFontPuaResolver(sfnt([
    [0, 6, cmapGroups([[0x41, 0x60, 1]], 13)], [0, 4, cmapPoints([[0xe020, 1]])],
  ], namedPost([0, 'Z', 'B'])));
  const { candidates, countOmittedAlternatives } = resolve.candidatesByCode(0xe020);
  assert.equal(candidates.length, MAX_FONT_PUA_ALTERNATIVES + 2);
  assert.equal(countOmittedAlternatives('Z'), 31 - (MAX_FONT_PUA_ALTERNATIVES + 1));
  assert.equal(resolve(0xe020), undefined);
  assert.equal(withRecoveryMode('heuristic', () => resolve(0xe020)), undefined);
});

test('checks format 14 alternatives for the target glyph only', () => {
  const records = [[0, 4, cmapPoints([[0x394, 1], [0x82a6, 2], [0xe100, 1]])]];
  assert.equal(createFontPuaResolver(sfnt(records))(0xe100).text, 'Δ');
  const unrelated = createFontPuaResolver(sfnt([...records, [0, 5, cmapVariation(0xe0100, 0x82a6, 2)]]));
  assert.equal(unrelated(0xe100).text, 'Δ');
  for (const [variation, alternate] of [
    [cmapVariation(0xe0100, 0x82a6, 1), '芦\u{e0100}'],
    [cmapVariation(0xfe00, 0x394), 'Δ\ufe00'],
  ]) {
    const resolve = createFontPuaResolver(sfnt([...records, [0, 5, variation]]));
    assert.ok(resolve.candidatesByCode(0xe100).candidates.some(candidate => candidate.text === alternate));
    assert.equal(resolve(0xe100), undefined);
    assert.equal(withRecoveryMode('heuristic', () => resolve(0xe100)), undefined);
  }
  const corrupt = createFontPuaResolver(sfnt([...records, [0, 5, cmapVariation(0xe0100, 0x82a6, 3)]]));
  assert.equal(corrupt(0xe100), undefined);
  assert.equal(withRecoveryMode('heuristic', () => corrupt(0xe100)), undefined);
  const explicit = createFontPuaResolver(sfnt([...records, [0, 5, cmapVariation(0xe0100, 0x82a6, 3)]],
    namedPost([0, 'uni0394', 0])));
  assert.equal(explicit(0xe100).text, 'Δ');
  assert.equal(explicit(0xe100).recovery.derivation, 'conventional-mapping');
});

test('keeps independent GID naming evidence when an unsupported Unicode cmap prevents source binding', () => {
  const unsupported = Buffer.alloc(8);
  unsupported.writeUInt16BE(2, 0);
  const nominal = [0, 4, cmapPoints([[0x3b1, 1], [0xe100, 1]])];
  const legacyRecords = Array.from({ length: 33 }, () => [1, 0, unsupported]);
  const unrelated = createFontPuaResolver(sfnt([...legacyRecords, nominal]));
  assert.equal(unrelated(0xe100).text, 'α');
  assert.equal(unrelated(0xe100).recovery.derivation, 'nominal-glyph-equivalence');

  const unverified = createFontPuaResolver(sfnt([nominal, [3, 1, unsupported]], namedPost([0, 'uni03B1', 0])));
  assert.equal(unverified.candidatesByCode(0xe100).binding, 'unverified');
  assert.equal(unverified(0xe100), undefined);
  assert.equal(withRecoveryMode('heuristic', () => unverified(0xe100)), undefined);
  const separatelyBound = unverified.byGlyphId(1);
  assert.equal(separatelyBound.text, 'α');
  assert.equal(separatelyBound.recovery.derivation, 'conventional-mapping');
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
    assert.equal(resolve(0xe012).text, 'A');
    assert.equal(resolve(0xe012).basis, 'glyph-name');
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

test('uses the bound embedded glyph and rejects a contradicted historical mapping', () => {
  const symbol = [3, 0, cmapPoints([[0xf024, 1]])];
  const unicode = [3, 10, cmapPoints([[0xf022, 1]])];
  const byteResolver = createFontPuaResolver(sfnt([symbol, unicode]));
  const [byteText, byteProof] = decodeSymbol('Symbol', 'F022', { resolver: byteResolver, fontPart: 'fixture' });
  assert.equal(byteText, '∃');
  assert.equal(byteProof.mappedByte, 0x24);
  assert.equal(byteProof.fontPart, 'fixture');
  assert.equal(byteProof.symbolTable.contradicted, true);
  assert.equal(byteProof.conflict.alternatives[0].text, '∀');

  const reverse = createFontPuaResolver(sfnt([symbol, [3, 10, cmapPoints([[0x41, 1], [0xf022, 1]])]]));
  const [text, proof] = decodeSymbol('Symbol', 'F022', { resolver: reverse, fontPart: 'fixture' });
  assert.equal(text, 'A');
  assert.equal(proof.glyphId, 1);
  assert.equal(proof.rule, 'reverse-cmap');
  assert.equal(proof.symbolTable.mapSha256, symbolFontTable('Symbol').evidence.mapSha256);
  assert.equal(proof.symbolTable.declaredMapping.mappedByte, 0x22);
  assert.equal(proof.symbolTable.contradicted, true);
  assert.deepEqual(proof.conflict.alternatives.map(({ text }) => text), ['∃', '∀']);
  assert.equal(proof.recovery.derivation, 'nominal-glyph-equivalence');
});

test('checks the actual font for low explicit symbol codes and preserves valid historical conventions', () => {
  const [standard, standardEvidence] = decodeSymbol('Webdings', 'F079');
  assert.equal(standard, '⊖');
  assert.equal(standardEvidence.recovery.derivation, 'conventional-mapping');
  assert.equal(decodeSymbol('Webdings', 'F779')[0], undefined);
  const resolver = createFontPuaResolver(sfnt([[0, 4, cmapPoints([[0x34, 1], [0xf034, 1]])]]));
  for (const mode of ['strict', 'heuristic']) withRecoveryMode(mode, () => {
    for (const code of ['0034', 'F034']) {
      const [text, proof] = decodeSymbol('Wingdings', code, { resolver });
      assert.equal(text, '4');
      assert.equal(proof.symbolTable.contradicted, true);
    }
  });
  const disjointUnicode = createFontPuaResolver(sfnt([[0, 4, cmapPoints([[0x34, 1], [0x3b2, 2], [0xf034, 2]])]]));
  assert.equal(decodeSymbol('Wingdings', '0034', { resolver: disjointUnicode })[0], '4');
  assert.equal(decodeSymbol('Wingdings', 'F034', { resolver: disjointUnicode })[0], 'β');
});

test('uses the historical encoding when an embedded symbol glyph name is a generic slot label', () => {
  const resolver = createFontPuaResolver(sfnt([[3, 0, cmapPoints([[0xf023, 1]])]], namedPost([0, 'numbersign', 0])));
  for (const code of ['0023', 'F023']) {
    const [text, proof] = decodeSymbol('MT Extra', code, { resolver });
    assert.equal(text, 'ˋ');
    assert.equal(proof.recovery.derivation, 'conventional-mapping');
    assert.equal(proof.conflict, undefined);
  }
  const explicit = createFontPuaResolver(sfnt([[3, 0, cmapPoints([[0xf023, 1]])]], namedPost([0, 'uni0023', 0])));
  const [text, proof] = decodeSymbol('MT Extra', 'F023', { resolver: explicit });
  assert.equal(text, '#');
  assert.equal(proof.symbolTable.contradicted, true);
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

test('uses the ZapfDingbats list only in the bound font naming domain', () => {
  const scope = 'zapf-dingbats';
  assert.equal(glyphNameToUnicode('a1'), undefined);
  assert.equal(glyphNameToUnicode('a1', scope), '✁');
  assert.equal(glyphNameToUnicode('a19', scope), '✓');
  assert.equal(glyphNameToUnicode('a20', scope), '✔');
  assert.equal(glyphNameToUnicode('a104', scope), '❤');
  assert.equal(glyphNameToUnicode('a206', scope), '❰');
  assert.equal(glyphNameToUnicode('a207', scope), undefined);
  const font = sfnt([[3, 0, cmapPoints([[0xf033, 1]])]], namedPost([0, 'a19', 2]));
  const resolve = createFontPuaResolver(font);
  assert.equal(resolve(0xf033), undefined);
  assert.equal(withRecoveryMode('heuristic', () => resolve(0xf033)), undefined);
  const known = createFontPuaResolver(font, { glyphNameScope: scope })(0xf033);
  assert.equal(known.text, '✓');
  assert.equal(known.glyphNameScope, scope);
});

test('fuses independent support only on unresolved positions', () => {
  const comparator = { rule: 'reverse-cmap-alias', text: '¼', evidence: {} };
  const name = { rule: 'glyph-name', text: '=', evidence: {} };
  const repeatedName = { ...name, glyphName: 'equal', support: [{ domain: 'font-program', strength: 'moderate' }] };
  const plausibleContext = { ...name, support: [{ domain: 'context', strength: 'weak' }] };
  const independent = [comparator, name, plausibleContext];
  assert.equal(selectFontPuaCandidate(independent), undefined);
  withRecoveryMode('heuristic', () => {
    assert.equal(selectFontPuaCandidate([comparator, name, repeatedName]), undefined);
    assert.equal(selectFontPuaCandidate([plausibleContext]), undefined);
    const result = selectFontPuaCandidate(independent);
    assert.equal(result.selected.text, '=');
    assert.equal(result.recovery.derivation, 'heuristic');
    assert.ok(isFontPuaConflict(result.conflict));
    assert.equal(selectFontPuaCandidate([{ ...name, blocked: true }]), undefined);
    const accepted = selectFontPuaCandidate([
      { ...comparator, admission: 'normative-decoding' },
      { ...plausibleContext, blocksStrict: false },
    ]);
    assert.equal(accepted.selected.text, '¼');
    assert.equal(accepted.recovery.derivation, 'normative-decoding');
  });
});

test('isolates concurrent recovery mode scopes', async () => {
  assert.equal(currentRecoveryMode(), 'strict');
  const modes = await Promise.all(['strict', 'heuristic'].map(mode => withRecoveryMode(mode, async () => {
    await Promise.resolve();
    return [currentRecoveryMode(), withRecoveryMode(undefined, currentRecoveryMode)];
  })));
  assert.deepEqual(modes, [['strict', 'strict'], ['heuristic', 'heuristic']]);
  assert.equal(currentRecoveryMode(), 'strict');
});

test('Big5 GDI charset uses Big5-HKSCS to decode Hong Kong supplementary characters', () => {
  assert.equal(decodeGdiText(Buffer.from([0x92, 0xb0]), GDI_CHARSET_CHINESEBIG5), '兛');
  assert.equal(decodeGdiText(Buffer.from([0x8d, 0x67]), GDI_CHARSET_CHINESEBIG5), '㠠');
});

test('Euclid math font names select the corresponding symbol encoding only', () => {
  for (const face of ['Euclid Symbol', 'EuclidSymbol']) {
    assert.equal(symbolFontTable(face), symbolFontTable('Symbol'));
    assert.equal(decodeSymbol(face, 'f073')[0], 'σ');
    assert.equal(decodeSymbol(face, 'f065')[0], 'ε');
    assert.equal(decodeSymbol(face, 'f06d')[0], 'µ');
  }
  assert.equal(symbolFontTable('Euclid Extra'), symbolFontTable('MT Extra'));
  assert.equal(symbolFontTable('EuclidExtra'), symbolFontTable('MT Extra'));
  assert.equal(symbolFontTable('Euclid'), undefined);
});

test('Marlett check and cross mappings are confined to the verified symbol slots', () => {
  for (const [slot, text] of [['0062', '✓'], ['F062', '✓'], ['72', '✕'], ['f072', '✕']]) {
    const [decoded, proof] = decodeSymbol('Marlett', slot);
    assert.equal(decoded, text);
    assert.equal(proof.recovery.derivation, 'conventional-mapping');
    assert.equal(proof.mappedByte, parseInt(slot, 16) & 255);
  }
  assert.equal(decodeSymbol('Marlett', 'f061')[0], undefined);
  assert.equal(decodeSymbol('Marlett', 'e062')[0], undefined);
  assert.equal(decodeSymbol('Unspecified', 'f072')[0], undefined);
  assert.notEqual(decodeSymbol('Symbol', 'f072')[0], '✕');
});
