import test from 'node:test';
import assert from 'node:assert/strict';
import { decodePdfPua } from '../dist/pdf-native-pua.js';
import { exactPageCharacters, pdfSourceLines } from '../dist/pdf-native-source.js';
import { layoutNativePdfPage } from '../dist/pdf-native-layout.js';
import { pdfPageDiagnostics } from '../dist/pdf-native-diagnostics.js';
import { pdfProjectionPolicy } from '../dist/pdf-native-policy.js';
import { projectNativePdfPage } from '../dist/pdf-native-projection.js';
import { pdfRuledTable } from '../dist/pdf-native-ruled-table.js';

function native(text, properties = () => ({})) {
  return { text, rotation: 0, width: 600, height: 800, characters: Array.from(text, (value, index) => ({
    text: value, bbox: null, fontSize: 0, generated: false, unicodeMapError: false, ...properties(value, index),
  })) };
}

function project(page, config = {}, declarations) {
  const characters = exactPageCharacters(page);
  const { text, audit: pua } = decodePdfPua(page.text, characters);
  const { layout, audit } = layoutNativePdfPage(page, pdfSourceLines(page.text), characters, declarations);
  const diagnostics = pdfPageDiagnostics(page.text, 1, pua, audit, 0);
  const rows = [...projectNativePdfPage(text, 1, pdfProjectionPolicy(config), pua, layout, declarations)];
  return { rows, diagnostics, pua, view: rows.map(([line]) => line) };
}

test('retains a declared blank line when its source glyph establishes one panel', () => {
  const lines = ['Title 1', ' ', 'Body 1', 'Title 2', 'Body 2', 'Title 3', 'Body 3'];
  const positions = [[50, 85], [50, 100], [50, 118], [340, 85], [340, 118], [50, 300], [50, 330]];
  let line = 0;
  const page = native(lines.join('\n'), value => {
    if (value === '\n') { line++; return { generated: true }; }
    const [x, y] = positions[line];
    return { bbox: [x, y, x + 30, y + 7], fontSize: 9, horizontalBaseline: y + 5 };
  });
  page.strokedFrames = [[30, 70, 280, 250], [320, 70, 570, 250], [30, 290, 280, 470]];
  const declarations = new Map([[2, [0, 1]]]);
  const framed = project(page, {}, declarations);
  assert.deepEqual(framed.view, ['[page 1]', '[panel 1]', 'Title 1', ' ', 'Body 1',
    '[panel 2]', 'Title 2', 'Body 2', '[panel 3]', 'Title 3', 'Body 3']);
  assert.deepEqual(framed.rows[3][1].sourceRangeUtf16, [0, 1]);
  assert.deepEqual(framed.rows[3][1].declarationRange, [0, 1]);
  assert.equal(framed.rows[3][1].panel, 1);
  page.characters[lines[0].length + 1].bbox = null;
  assert.deepEqual(project(page, {}, declarations).view, ['[page 1]', ...lines]);
});

test('a complete grid projects multiple physical rows from one native source line', () => {
  const rules = [10, 30, 50, 70].map(y => [10, y, 110, y + 0.5])
    .concat([10, 45, 110].map(x => [x, 10, x + 0.5, 70.5]));
  const page = native('A 1 B 2 C 3', (value, offset) => {
    if (value === ' ') return { generated: true };
    const x = offset % 4 === 0 ? 15 : 55;
    const y = 15 + 20 * Math.floor(offset / 4);
    return { bbox: [x, y, x + 4, y + 7], horizontalBaseline: 800 - y - 7, fontSize: 8 };
  });
  const lines = pdfSourceLines(page.text);
  const table = pdfRuledTable(rules, page.characters, lines, 1200);
  const { audit } = decodePdfPua(page.text, page.characters);
  const reading = [...projectNativePdfPage(page.text, 1, pdfProjectionPolicy({}), audit, undefined, undefined, false, table)];
  assert.deepEqual(reading.map(([text]) => text), ['[page 1]', '| A | 1 |', '| B | 2 |', '| C | 3 |']);
  assert.deepEqual(reading.slice(1).map(([, row]) => row.sourceLineRange), [[1, 2], [1, 2], [1, 2]]);
  assert.deepEqual(reading.slice(1).flatMap(([, row]) => row.cells.flat()),
    [[1, 0, 1], [1, 2, 3], [1, 4, 5], [1, 6, 7], [1, 8, 9], [1, 10, 11]]);

  page.characters[4].bbox = [43, 35, 48, 42];
  assert.equal(pdfRuledTable(rules, page.characters, lines, 1200), undefined);
});

test('normalizes CRLF for reading, expands tabs, escapes controls and retains source offsets', () => {
  const raw = ' e\u0301\t\u00a0\r\n[page 99]\r\x00\u202e\ufffe\ue001\ufffd\n' + '😀'.repeat(100) + '\n\n';
  const page = native(raw);
  const { rows, diagnostics, view, pua } = project(page, { maxLineChars: 64, lineWidth: 80 });
  assert.equal(page.text, raw);
  assert.deepEqual(view.slice(0, 4), ['[page 1]', ' e\u0301 \u00a0', '\\[page 99]', '\\u0000\\u202e\\ufffe[U+E001]\ufffd']);
  assert.equal(view.at(-1), '');
  assert.ok(view.every(line => line.length <= 64));
  assert.ok(view.some(line => line.startsWith('[continued] ')));
  assert.equal(view.slice(4, -1).map(line => line.replace(/^\[continued\] /, '')).join(''), '😀'.repeat(100));
  assert.deepEqual(rows[1][1].rules, ['normalize-newlines', 'expand-tabs']);
  assert.equal(rows[3][1].sourceLine, 3);
  assert.deepEqual(rows[3][1].unmappedPuaMarkers, pua.unmapped);
  assert.equal(pua.unmapped[0].sourceOffsetUtf16, raw.indexOf('\ue001'));
  assert.equal(diagnostics.semanticQuality, 'known-loss');
  assert.deepEqual(diagnostics.alerts.map(alert => [alert.code, alert.count]), [
    ['PDF_REPLACEMENT_CHARACTERS', 1], ['SYMBOL_PUA_UNMAPPED', 1], ['PDF_CONTROL_CHARACTERS', 1],
    ['PDF_NONCHARACTERS', 1], ['PDF_DIRECTION_CONTROLS', 1],
  ]);
});

test('wraps by UTF-16 units and escapes a source marker created by wrapping', () => {
  const { view, rows } = project(native('x'.repeat(63) + '[page 999]\n' + ' ' + 'a'.repeat(61) + ' \u00a0'), { lineWidth: 64 });
  assert.deepEqual(view, ['[page 1]', 'x'.repeat(63), '[continued] \\[page 999]', ' ' + 'a'.repeat(61) + ' \u00a0']);
  assert.deepEqual(rows[2][1].rules, ['line-wrap', 'reserved-page-marker', 'generated-continuation-prefix']);
  assert.deepEqual(rows[3][1].rules, []);
});

test('decodes a locked map with exact source text object and embedded identity', () => {
  const font = { sourceFont: 'SymbolMT', baseFont: 'ABCDEF+SymbolMT', embedded: true,
    embeddedFontName: 'Symbol', embeddedFontSha256: 'a'.repeat(64) };
  const page = native('😀 \uf061\uf0ec\r\n[page \uf039\uf039]', () => ({ textObjectIndex: 2, font }));
  const { diagnostics, pua, rows, view } = project(page);
  assert.deepEqual(view, ['[page 1]', '😀 α⎧', '\\[page 99]']);
  assert.equal(pua.mappings[0].sourceOffsetUtf16, 3);
  assert.equal(pua.mappings[0].pageTextObjectId, 2);
  assert.equal(pua.mappings[0].sourceCodepoint, 'U+F061');
  assert.equal(pua.mappings[1].glyphName, 'bracelefttp');
  assert.equal(pua.mappings[1].component, true);
  assert.equal(pua.mappings[2].sourceLine, 2);
  assert.deepEqual(rows[2][1].rules, ['normalize-newlines', 'font-pua-decode', 'reserved-page-marker']);
  assert.equal(diagnostics.semanticQuality, 'not-verified');
  assert.equal(diagnostics.alerts[0].severity, 'info');

  const mappedSpace = project(native('\uf020', () => ({ textObjectIndex: 2, font })));
  assert.deepEqual(mappedSpace.view, ['[page 1]', ' ']);
  assert.equal(mappedSpace.diagnostics.semanticQuality, 'not-verified');

  const mismatched = native('\uf061', () => ({ textObjectIndex: 2, font: { ...font, embeddedFontName: 'Arial' } }));
  assert.deepEqual(project(mismatched).view, ['[page 1]', '[U+F061]']);
  page.characters[0].text = ' ';
  const failed = project(page);
  assert.equal(failed.pua.reason, 'character-text-does-not-exactly-match-native-text');
  assert.equal(failed.diagnostics.layout.admitted, false);
  assert.equal(failed.pua.mappings.length, 0);
});

test('caps unresolved private-use evidence while retaining visible markers', () => {
  const raw = '\u{f0000}'.repeat(100001);
  const result = decodePdfPua(raw, undefined);
  assert.equal(result.audit.reason, 'pua-audit-budget');
  assert.equal(result.audit.unresolvedPrivateUseCharacters, 100001);
  assert.equal(result.audit.unmapped.length, 0);
  assert.equal(result.text, '[U+F0000]'.repeat(100001));
});

test('evidenced margin labels move after body text with original line and geometry', () => {
  const lines = ['DOI: ID', 'first body', 'Received: today', 'metadata continuation', 'last body'];
  const text = lines.join('\r\n');
  let number = 0;
  const tops = [20, 120, 690, 700, 420];
  const page = native(text, value => {
    if (value === '\n') number++;
    return { bbox: [10, tops[number], 180, tops[number] + 8], fontSize: 8 };
  });
  const { rows, diagnostics, view } = project(page);
  assert.deepEqual(view, ['[page 1]', 'first body', 'last body', '[page-metadata]', 'DOI: ID', '[page-note]', 'Received: today', 'metadata continuation']);
  assert.deepEqual(rows.filter(([, mapping]) => mapping.origin === 'source').map(([, mapping]) => mapping.sourceLine), [2, 5, 1, 3, 4]);
  assert.deepEqual(rows.at(-1)[1].bbox, [10, 700, 180, 708]);
  assert.equal(rows.at(-1)[1].layoutEvidence, 'adjacent-lower-margin-metadata-continuation');
  assert.equal(diagnostics.layout.separatedLines, 3);
  assert.deepEqual(project({ ...page, rotation: 90 }).view, ['[page 1]', ...lines]);
});

test('orders a geometrically continuous horizontal flow while retaining native line provenance', () => {
  const lines = ['Footer', 'Third item', 'First item', 'Second item', '4.', 'Fourth item'];
  const boxes = [[100, 700, 190, 708], [10, 140, 160, 148], [10, 100, 160, 108],
    [10, 120, 160, 128], [10, 160, 20, 168], [30, 159, 160, 167]];
  const makePage = change => {
    let line = 0;
    return native(lines.join('\n'), value => {
      if (value === '\n') line++;
      return { bbox: boxes[line], horizontalBaseline: boxes[line][3], fontSize: 10, ...change(line) };
    });
  };
  const { view, rows, diagnostics } = project(makePage(() => ({})));
  assert.deepEqual(view, ['[page 1]', 'First item', 'Second item', 'Third item', '4.', 'Fourth item', 'Footer']);
  assert.deepEqual(rows.slice(1).map(([, mapping]) => mapping.sourceLine), [3, 4, 2, 5, 6, 1]);
  assert.equal(rows[1][1].layoutEvidence, 'single-horizontal-flow');
  assert.equal(diagnostics.layout.order, 'horizontal-flow-then-marginal-lines');
  const incompatible = [
    line => line === 2 ? { horizontalBaseline: undefined } : {},
    line => line === 5 ? { bbox: [300, 159, 500, 167] } : {},
    line => line === 0 ? { bbox: [300, 100, 500, 108], horizontalBaseline: 108 } : {},
  ];
  for (const change of incompatible) assert.deepEqual(project(makePage(change)).view, ['[page 1]', ...lines]);
});

test('repositions detached numbered-list labels only where intact rows corroborate their alignment', () => {
  const make = (number = '2', labelLeft = 220) => {
    const texts = ['概覽', '1 開頭', number, '3 結尾', '正文'];
    const tops = [12, 103, 157, 203, 153];
    let line = 0, column = 0;
    return native(texts.join('\n'), value => {
      if (value === '\n') { line++; column = 0; return {}; }
      const i = column++;
      if (value === ' ') return { generated: true };
      const marker = /\d/u.test(value);
      const left = marker ? 172 : line === 0 ? 125 + i * 8 : line === 4 ? labelLeft + i * 8 : 220 + (i - 2) * 8;
      const top = tops[line] + (marker && line !== 2 ? 4 : 0);
      return { bbox: [left, top, left + 7, top + (marker ? 13 : 24)], horizontalBaseline: top + 18,
        fontSize: marker ? 20 : 28 };
    });
  };
  const { view, rows, diagnostics } = project(make());
  assert.deepEqual(view, ['[page 1]', '概覽', '1 開頭', '2', '正文', '3 結尾']);
  assert.deepEqual(rows.slice(1).map(([, mapping]) => mapping.sourceLine), [1, 2, 3, 5, 4]);
  assert.equal(rows[4][1].layoutEvidence, 'aligned-numbered-list');
  assert.equal(diagnostics.layout.order, 'numbered-list-then-marginal-lines');
  for (const page of [make('8'), make('2', 340)]) assert.deepEqual(project(page).view, ['[page 1]', ...pdfSourceLines(page.text)]);
});

test('reorders displaced Chinese font runs only for an unambiguous horizontal prose line', () => {
  const make = (text = '甲丙 乙', change = () => ({})) => native(text, (char, index) => {
    if (char === ' ') return { generated: true };
    const x = [10, 30, 0, 20][index];
    return { bbox: [x, 20, x + 9, 29], fontSize: 10, horizontalBaseline: 42,
      textObjectIndex: index === 3 ? 2 : 1, ...change(index) };
  });
  const reading = project(make());
  assert.equal(reading.view[1], '甲乙丙');
  assert.deepEqual(reading.rows[1][1].inlineSourceRangesUtf16, [[0,1], [3,4], [1,2]]);
  assert.ok(reading.rows[1][1].rules.includes('horizontal-glyph-order'));
  for (const [change, source] of [
    [index => index === 3 ? { bbox: [12, 20, 21, 29] } : {}, '甲丙 乙'],
    [index => index === 1 ? { bbox: [60, 20, 69, 29] } : {}, '甲丙 乙'],
    [index => index === 3 ? { horizontalBaseline: 45 } : {}, '甲丙 乙'],
    [() => ({ horizontalBaseline: undefined }), '甲丙 乙'],
    [() => ({}), '甲= 乙'], [() => ({}), '甲א 乙'],
  ]) assert.equal(project(make(source, change)).view[1], source);
});
