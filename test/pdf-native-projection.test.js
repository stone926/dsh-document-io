import test from 'node:test';
import assert from 'node:assert/strict';
import { decodePdfPua } from '../dist/pdf-native-pua.js';
import { exactPageCharacters, pdfSourceLines } from '../dist/pdf-native-source.js';
import { layoutNativePdfPage } from '../dist/pdf-native-layout.js';
import { pdfPageDiagnostics } from '../dist/pdf-native-diagnostics.js';
import { pdfProjectionPolicy } from '../dist/pdf-native-policy.js';
import { projectNativePdfPage } from '../dist/pdf-native-projection.js';

function native(text, properties = () => ({})) {
  return { text, rotation: 0, width: 600, height: 800, characters: Array.from(text, (value, index) => ({
    text: value, bbox: null, fontSize: 0, generated: false, unicodeMapError: false, ...properties(value, index),
  })) };
}

function project(page, config = {}) {
  const characters = exactPageCharacters(page);
  const { text, audit: pua } = decodePdfPua(page.text, characters);
  const { layout, audit } = layoutNativePdfPage(page, pdfSourceLines(page.text), characters);
  const diagnostics = pdfPageDiagnostics(page.text, 1, pua, audit, 0);
  const rows = [...projectNativePdfPage(text, 1, pdfProjectionPolicy(config), pua, layout)];
  return { rows, diagnostics, pua, view: rows.map(([line]) => line) };
}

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
