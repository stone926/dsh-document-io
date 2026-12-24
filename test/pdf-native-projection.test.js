import { decideFontPuaCandidate, isFontPuaCandidateList, MAX_FONT_PUA_ALTERNATIVES } from '../dist/font/font-pua-policy.js';
import test from 'node:test';
import assert from 'node:assert/strict';
import { decodePdfPua } from '../dist/pdf/pdf-native-pua.js';
import { applyPdfSymbolControlReplacements, decodePdfSymbolControlBytes, exactPageCharacters, pdfSourceLines } from '../dist/pdf/pdf-native-source.js';
import { layoutNativePdfPage } from '../dist/pdf/pdf-native-layout.js';
import { pdfPageDiagnostics } from '../dist/pdf/pdf-native-diagnostics.js';
import { pdfProjectionPolicy } from '../dist/pdf/pdf-native-policy.js';
import { projectNativePdfPage } from '../dist/pdf/pdf-native-projection.js';
import { PdfInlineGraphics } from '../dist/pdf/pdf-native-inline-graphics.js';
import { pdfInlineStyles, renderPdfInlineStyles, validPdfInlineStyles } from '../dist/pdf/pdf-native-inline-styles.js';
import { analyzePdfVisualCoverage, framedPdfFigures } from '../dist/pdf/pdf-native-visual-coverage.js';
import { pdfRuledTable } from '../dist/pdf/pdf-native-ruled-table.js';

import { logicalReading, PdfNativeRanges } from '../dist/pdf/pdf-native-declaration-reading.js';
import { PdfPuaGlyphs } from '../dist/pdf/pdf-native-pua-glyph.js';
import { PdfDeclarationPageBudget } from '../dist/pdf/pdf-native-declaration-reading.js';
import { projectedPdfGlyphs } from '../dist/pdf/pdf-native-projected-glyphs.js';
import { chineseInlineOrder } from '../dist/pdf/pdf-native-inline-order.js';

test('PDF glyph provenance distinguishes an accepted marker-shaped sequence from an unresolved scalar', () => {
  const glyph = [{ text: '\ue110', generated: false }];
  const reading = '[unknown symbol]';
  const accepted = projectedPdfGlyphs(glyph, 12, reading, reading, new Map([[12, reading]]));
  const unresolved = projectedPdfGlyphs(glyph, 12, reading, reading, new Map());
  assert.equal(accepted[0].generated, false);
  assert.equal(unresolved[0].generated, true);
});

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
  const rows = [...projectNativePdfPage(text, 1, pdfProjectionPolicy(config), pua, layout, declarations, false,
    undefined, undefined, characters)];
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
  assert.deepEqual(view.slice(0, 4), ['[page 1]', ' e\u0301 \u00a0', '\\[page 99]', '\\u0000\\u202e\\ufffe[unknown symbol]\ufffd']);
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
  const marker = '[unknown symbol]';
  assert.deepEqual(project(native('x'.repeat(60) + marker + marker), { lineWidth: 64 }).view,
    ['[page 1]', 'x'.repeat(60), '[continued] ' + marker + marker]);
  const sequence = 'a\u0301';
  assert.deepEqual(project(native('x'.repeat(62) + sequence + marker), { lineWidth: 64 }).view,
    ['[page 1]', 'x'.repeat(62), `[continued] ${sequence}${marker}`]);
});

test('decodes a locked map with a standard reference and exact source text object', () => {
  const font = { sourceFont: 'SymbolMT', baseFont: 'ABCDEF+SymbolMT', embedded: false };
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

  const mismatched = native('\uf061', () => ({ textObjectIndex: 2, font: { ...font, embedded: true, embeddedFontName: 'Arial' } }));
  assert.deepEqual(project(mismatched).view, ['[page 1]', '[unknown symbol]']);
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
  assert.equal(result.text, '[unknown symbol]'.repeat(100001));
});

test('private-use projection uses the source glyph over a conflicting locked label and keeps structural failures as markers', () => {
  const font = { sourceFont: 'Symbol', baseFont: 'Symbol', embedded: true, embeddedFontName: 'Symbol',
    embeddedFontSha256: 'a'.repeat(64) };
  const text = '\uf061';
  const config = { font, textObjectIndex: 1 };
  for (const reason of ['unverified-embedded-font-glyph', 'embedded-font-notdef']) {
    const sourcePua = { sourceText: text, reason };
    const result = project(native(text, () => ({ ...config, sourcePua })));
    assert.deepEqual(result.view, ['[page 1]', '[unknown symbol]']);
    assert.equal(result.pua.mappings.length, 0);
    assert.equal(result.pua.unmappedMarkers[0].reason, reason);
  }
  for (const selected of ['Δ', 'α']) {
    const evidence = { ...font, basis: 'reverse-cmap' };
    const sourcePua = { sourceText: text, candidates: [{ rule: 'reverse-cmap', text: selected, glyphId: 1, evidence,
      admission: 'nominal-glyph-equivalence' }] };
    const result = project(native(text, () => ({ ...config, sourcePua })));
    assert.deepEqual(result.view, ['[page 1]', selected]);
    const [mapping] = result.pua.mappings;
    assert.equal(mapping.rule, 'reverse-cmap');
    assert.equal(mapping.conflict, undefined);
  }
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

test('a detached prompt follows geometry without sorting diagram labels or crossing ambiguous rows', () => {
  const lines = ['Worksheet', 'Read carefully.', 'Name:________', 'State your reasoning.', 'b', 'a', 'Exercise 4.'];
  const boxes = [[10,10,90,20],[10,40,110,50],[250,10,380,20],[10,90,200,100],
    [240,89,245,99],[20,120,25,130],[10,72,70,82]];
  function page(change = {}) {
    let n = 0;
    return native(lines.join('\n'), value => {
      if (value === '\n') { n++; return {}; }
      return { bbox: boxes[n], horizontalBaseline: boxes[n][3], fontSize: 10, ...(n === 6 ? change : {}) };
    });
  }
  const { rows, diagnostics, view } = project(page());
  assert.deepEqual(view, ['[page 1]', lines[0], lines[2], lines[1], lines[6], lines[3], lines[4], lines[5]]);
  assert.equal(rows[4][1].sourceLine, 7);
  assert.equal(rows[4][1].layoutEvidence, 'aligned-form-label');
  assert.equal(diagnostics.layout.order, 'body-and-aligned-form-labels');
  for (const change of [{ horizontalBaseline: undefined }, { bbox: [190,72,250,82] }, { bbox: [10,52,70,62] }]) {
    assert.deepEqual(project(page(change)).view, ['[page 1]', ...lines]);
  }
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

test('monospaced code follows printed line numbers, including blank rows, headings and measured indents', () => {
  const make = (patch = () => ({}), body = ['a();', '  next();', 'if (ok) {', 'run();', '}']) => {
    const lines = ['End', ...body, '21', '22', '23', '24', '25', '26'];
    const visual = [7,0,1,3,4,5,0,1,2,3,4,5];
    let row = 0, column = 0;
    return native(lines.join('\n'), value => {
      if (value === '\n') { row++; column = 0; return { generated: true }; }
      const y = visual[row] * 14;
      const x = (row >= 6 ? 20 : row === 4 || row === 2 ? 60 : 40) + (row === 2 ? -10 : 0) + column++ * 5;
      return { fontName: 'LiberationMono', fontSize: 10, bbox: [x, y, x + 4, y + 7], horizontalBaseline: 790 - y,
        ...patch(row, column) };
    });
  };
  const page = make();
  const declarations = new Map([[7, [20, 22]], [2, [0, 4]]]);
  const { view, rows } = project(page, {}, declarations);
  assert.deepEqual(view, ['[page 1]', '21 a();', '22     next();', '23', '24 if (ok) {', '25     run();', '26 }', 'End']);
  assert.deepEqual(rows[1][1].mergedSourceLines, [7, 2]);
  assert.deepEqual(rows[1][1].sourceLineDeclarationRanges, [{ sourceLine: 7, declarationRange: [20, 22] },
    { sourceLine: 2, declarationRange: [0, 4] }]);
  assert.deepEqual(rows[2][1].mergedJoiners, ['   ']);
  assert.equal(rows[3][1].mergedSourceLines, undefined);
  for (const ambiguous of [
    make(row => row === 7 ? { horizontalBaseline: 760 } : {}),
    make(row => row >= 6 ? { fontName: 'Times' } : {}),
    make(row => row === 8 ? { generated: true } : {}),
    make(undefined, ['Index','Item','Cost','Tax','Sum']),
  ]) assert.deepEqual(project(ambiguous).view, ['[page 1]', ...pdfSourceLines(ambiguous.text)]);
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

test('Chinese inline order separates full-width punctuation advances from actual gutters', () => {
  const make = (extra = 0, mark = '，') => {
    const raw = '的践字 实 队' + mark + '1仿宋_GB';
    const order = '的实践队字' + mark + '1仿宋_GB';
    const page = native(raw, (char, index) => {
      if (char === ' ') return { generated: true };
      const x = 10 + 15 * order.indexOf(char) + (index > 7 ? extra : 0);
      return { textObjectIndex: index < 4 ? 1 : index < 7 ? 2 : 3, fontSize: 15, horizontalBaseline: 50,
        bbox: [x, 40, x + (char === mark ? 1.35 : 14), 54] };
    });
    return { page, raw, order };
  };
  const { page, raw, order } = make();
  const { view, rows } = project(page);
  assert.equal(view[1], order);
  const ranges = rows[1][1].inlineSourceRangesUtf16;
  assert.equal(ranges.map(([start, end]) => raw.slice(start, end)).join(''), order);
  for (const other of [make(12), make(0, ',')]) assert.equal(project(other.page).view[1], other.raw);
});

test('analyzes sparse-text full-page scans, OCR text layers, and embedded body visuals without false positives', () => {
  const basePage = { width: 600, height: 800, rotation: 0, text: 'Header', characters: [] };
  const sparse = analyzePdfVisualCoverage(
    { ...basePage, imageObjects: [{ bbox: [0, 0, 595, 795], pixelWidth: 1600, pixelHeight: 2200 }] },
    [], 15, [],
  );
  assert.deepEqual(sparse, { sparseOverImagePercent: 99 });

  const ocrChars = Array.from('识别出来的扫描文本内容验证测试二十个字以上'.repeat(8), ch => ({
    text: ch, bbox: [20, 40, 30, 50], fontName: '*SimSun-7756', fontSize: 10, generated: false, unicodeMapError: false, textRenderMode: 3,
  }));
  const scanned = analyzePdfVisualCoverage(
    { ...basePage, imageObjects: [{ bbox: [0, 0, 600, 800], pixelWidth: 1600, pixelHeight: 2200 }] },
    ocrChars, ocrChars.length, [],
  );
  assert.deepEqual(scanned, { scannedTextLayer: true });

  const diagram = analyzePdfVisualCoverage(
    { ...basePage, imageObjects: [
      { bbox: [100, 200, 400, 450], pixelWidth: 600, pixelHeight: 500 },
      { bbox: [10, 10, 40, 30], pixelWidth: 32, pixelHeight: 24 },
    ] },
    [{ text: 'A', bbox: [20, 40, 30, 50], fontName: 'Helvetica', fontSize: 12, generated: false, unicodeMapError: false }],
    1, [],
  );
  assert.deepEqual(diagram, { embeddedVisualCount: 1, imagePosition: 'center' });
});

test('inline filled contours mark a bounded text gap and keep authored graphic tokens distinct', () => {
  const text = 'x= .';
  const chars = native(text, (c, index) => {
    const left = [10, 15, 38, 40][index];
    return { bbox: [left, 22, left + 4, 30], horizontalBaseline: 770, fontSize: 10, generated: c === ' ' };
  }).characters;
  const graphics = [[21, 22, 26, 30], [27, 21, 32, 30], [33, 25, 38, 30]];
  const styles = boxes => pdfInlineStyles(text, chars, [], 600, 800, new PdfInlineGraphics(boxes, 800));
  assert.deepEqual(styles(graphics), [{ kind: 'graphic', start: 2, end: 2, bbox: [21, 21, 38, 30] }]);
  assert.ok(validPdfInlineStyles(styles(graphics), text));
  assert.equal(renderPdfInlineStyles(text, styles(graphics)).text, 'x= [graphic] .');
  assert.equal(renderPdfInlineStyles('[graphic]', []).text, '\\[graphic]');
  for (const boxes of [[], graphics.slice(0, 1), [[0, 20, 40, 30]], [[21, 20, 23, 29], [36, 24, 39, 29]],
    [[22, 13, 26, 18], [26, 13, 32, 18]], [[21, 21, 26, 22], [26, 20, 31, 21]]]) {
    assert.deepEqual(styles(boxes), []);
  }
  for (const bbox of [undefined, [-1, 0, 1, 1], [3, 5, 2, 7], [0, 1, NaN, 9]]) {
    assert.equal(validPdfInlineStyles([{ ...styles(graphics)[0], bbox }], text), false);
  }
  chars[3].horizontalBaseline -= 5;
  assert.deepEqual(styles(graphics), []);
});

test('formats PDF superscripts, subscripts, mixed-weight bold, token underlines, and fill-in blanks', () => {
  const applyPdfInlineStyles = (line, glyphs, rules, width) => {
    const styles = pdfInlineStyles(line, glyphs, rules, width);
    assert.ok(validPdfInlineStyles(styles, line));
    return renderPdfInlineStyles(line, styles).text;
  };
  const makeChars = (text, fn) => Array.from(text, (ch, idx) => ({
    text: ch,
    bbox: [20 + idx * 8, 100, 27 + idx * 8, 110],
    fontName: 'Times-Roman',
    fontSize: 10,
    fontWeight: 400,
    horizontalBaseline: 690,
    generated: false,
    unicodeMapError: false,
    ...fn(ch, idx),
  }));

  const mathLine = 'Bn + ai';
  const mathChars = makeChars(mathLine, (_ch, i) => i === 1
    ? { bbox: [28, 97, 33, 106], fontSize: 6.5, horizontalBaseline: 694 }
    : i === 6 ? { bbox: [68, 104, 73, 113], fontSize: 6.5, horizontalBaseline: 687 } : {});
  assert.equal(applyPdfInlineStyles(mathLine, mathChars, [], 600), 'B^{n} + a_{i}');

  const benchLine = 'MMLU 89.1 91.0';
  const benchChars = makeChars(benchLine, (_ch, i) => i >= 10 ? { fontWeight: 700, fontName: 'Times-Bold' } : {});
  const underlineRule = [20 + 5 * 8, 111.2, 27 + 8 * 8, 111.8];
  assert.equal(applyPdfInlineStyles(benchLine, benchChars, [underlineRule], 600), 'MMLU <u>89.1</u> <strong>91.0</strong>');

  const blankLine = '45. Answer .';
  const blankChars = makeChars(blankLine, (_ch, i) => i === 11 ? { bbox: [220, 100, 224, 110] } : {});
  const blankRule = [120, 110.5, 215, 111.1];
  assert.equal(applyPdfInlineStyles(blankLine, blankChars, [blankRule], 600), '45. Answer [blank] .');
});

function scriptGlyphs(text, left, { baseline = 700, fontSize = 10, top = 93, bottom = 100, fontName = 'SimHei', fontWeight = 400 } = {}) {
  const step = fontSize / 2;
  return Array.from(text, (text, index) => {
    const x = left + index * step;
    return { text, fontSize, fontName, fontWeight, horizontalBaseline: baseline,
      bbox: [x, top, x + step - 0.1, bottom], generated: false, unicodeMapError: false };
  });
}
const raised = { baseline: 704, fontSize: 7, top: 91, bottom: 96 };
const lowered = { baseline: 699.1, fontSize: 7, top: 97, bottom: 101 };

test('uses adjacent CJK, Latin and mathematical anchors and keeps aligned normal-sized numbers', () => {
  const glyphs = [
    ...scriptGlyphs('精神', 10, { fontWeight: 3028 }), ...scriptGlyphs('1', 20, { ...raised, fontWeight: 3028 }),
    ...scriptGlyphs('  ', 23.5), ...scriptGlyphs('13', 33.5, raised), ...scriptGlyphs('C', 40.5),
    ...scriptGlyphs(' X', 45.5), ...scriptGlyphs('i', 55.5, lowered),
    ...scriptGlyphs(' dimensions2', 170, { baseline: 698, top: 95, bottom: 102, fontWeight: 4232 }),
  ];
  const raw = glyphs.map(glyph => glyph.text).join('');
  const characters = projectedPdfGlyphs(glyphs, 0, raw, raw, new Map());
  const styles = pdfInlineStyles(raw, characters, [], 600);
  assert.equal(renderPdfInlineStyles(raw, styles).text, '精神^{1}  ^{13}C X_{i} dimensions2');
});

test('preserves local scripts alongside a decoded glyph whose Unicode length changes', () => {
  const glyphs = [...scriptGlyphs('\uf001 ', 10), ...scriptGlyphs('x', 20), ...scriptGlyphs('2', 25, raised)];
  const raw = glyphs.map(glyph => glyph.text).join('');
  const decoded = new Map([[0, 'fi']]);
  const characters = projectedPdfGlyphs(glyphs, 0, 'fi x2', 'fi x2', decoded);
  const styles = pdfInlineStyles('fi x2', characters, [], 600);
  assert.deepEqual(styles, [{ start: 4, end: 5, kind: 'super' }]);
  assert.equal(raw, '\uf001 x2');
});

test('annotates only a raised and complete bracketed numeric reference', () => {
  const glyphs = [...scriptGlyphs('成果。', 10), ...scriptGlyphs('［2］', 25, raised),
    ...scriptGlyphs(' x[2]', 35.5), ...scriptGlyphs('[3', 60.5, raised)];
  const raw = glyphs.map(glyph => glyph.text).join('');
  assert.equal(renderPdfInlineStyles(raw, pdfInlineStyles(raw, glyphs, [], 600)).text, '成果。^{［2］} x[2][3');
});

test('retains the page range inside a raised numeric reference', () => {
  const glyphs = [...scriptGlyphs('参考。', 10), ...scriptGlyphs('[2]25', 25, raised),
    ...scriptGlyphs(' ', 42.5, raised), ...scriptGlyphs('－', 44.8, raised),
    ...scriptGlyphs(' ', 48.3, raised), ...scriptGlyphs('28', 50.5, raised)];
  const raw = glyphs.map(glyph => glyph.text).join('');
  assert.equal(renderPdfInlineStyles(raw, pdfInlineStyles(raw, glyphs, [], 600)).text, '参考。^{[2]25 － 28}');
});

test('recognizes a descended math glyph beside a short lowercase base', () => {
  const glyphs = [...scriptGlyphs('a', 10, { top: 95 }),
    ...scriptGlyphs('f', 15, { ...lowered, top: 96, bottom: 103 }),
    ...scriptGlyphs(' g', 18.5), ...scriptGlyphs('2', 28.5, { ...lowered, top: 92, bottom: 104 })];
  const raw = glyphs.map(glyph => glyph.text).join('');
  assert.equal(renderPdfInlineStyles(raw, pdfInlineStyles(raw, glyphs, [], 600)).text, 'a_{f} g2');
});

test('groups adjacent raised glyphs attached to one base despite different script metrics', () => {
  const glyphs = [...scriptGlyphs('A', 10), ...scriptGlyphs('2', 15, raised),
    ...scriptGlyphs('＋', 18.5, { ...raised, fontSize: 5.2, baseline: 706, bottom: 94 }),
    ...scriptGlyphs('+ 3', 21.1)];
  const raw = glyphs.map(glyph => glyph.text).join('');
  assert.equal(renderPdfInlineStyles(raw, pdfInlineStyles(raw, glyphs, [], 600)).text, 'A^{2＋}+ 3');
});

function geometricPage(rows, rules, declarationLines) {
  const characters = rows.flatMap((row, index) => index ? [{ text: '\r\n', generated: true }, ...row] : row);
  const page = { text: characters.map(glyph => glyph.text).join(''), characters, width: 600, height: 800, rotation: 0 };
  const { layout } = layoutNativePdfPage(page, pdfSourceLines(page.text), characters);
  const { audit } = decodePdfPua(page.text, characters);
  return [...projectNativePdfPage(page.text, 1, pdfProjectionPolicy({}), audit, layout, declarationLines, false,
    undefined, undefined, characters, undefined, [], 600, undefined, undefined, undefined, page.text, rules)];
}

test('rejoins detached exponents and identifies all contributing source lines', () => {
  const reading = geometricPage([
    scriptGlyphs('v in m s', 20),
    scriptGlyphs('−1', 60, raised),
    scriptGlyphs('. The instrument returns a steady result.', 67),
    scriptGlyphs('Different line.', 20, { baseline: 686, top: 107, bottom: 114 }),
  ]);
  assert.deepEqual(reading.map(([text]) => text), ['[page 1]', 'v in m s^{−1}. The instrument returns a steady result.', 'Different line.']);
  assert.deepEqual(reading[1][1].mergedSourceLines, [1, 2, 3]);
  assert.deepEqual(reading[1][1].mergedJoiners, ['', '']);
  assert.equal(reading[1][1].bboxScope, 'source-native-line-union');
});

test('retains source-line declarations when joining scripts', () => {
  const rows = [scriptGlyphs('s', 20), scriptGlyphs('−1', 25, raised), scriptGlyphs('. The rest', 32)];
  for (const [references, evidence] of [
    [new Map([[2, [7, 8]], [3, [8, 10]]]), { declarationRange: [7, 10] }],
    [new Map([[1, [5, 7]], [2, [6, 8]], [3, [8, 10]]]), { declarationRange: [5, 10] }],
    [new Map([[1, [5, 6]], [3, [8, 10]]]), { sourceLineDeclarationRanges: [
      { sourceLine: 1, declarationRange: [5, 6] }, { sourceLine: 3, declarationRange: [8, 10] },
    ] }],
  ]) {
    const [, joined] = geometricPage(rows, [], references);
    assert.equal(joined[0], 's^{−1}. The rest');
    assert.deepEqual(joined[1].mergedSourceLines, [1, 2, 3]);
    assert.ok(joined[1].rules.includes('source-declared-text'));
    assert.equal(joined[1].transformationScope, 'source-line-before-wrap');
    assert.deepEqual(joined[1].declarationRange, evidence.declarationRange);
    assert.deepEqual(joined[1].sourceLineDeclarationRanges, evidence.sourceLineDeclarationRanges);
  }
});

test('rejoins a leading isotope when its continuation contains a later wrapped row', () => {
  const reading = geometricPage([
    [...scriptGlyphs('e.g. ', 20), ...scriptGlyphs('1', 45, raised)],
    [...scriptGlyphs('H precedes a long sequence', 48.5),
      ...scriptGlyphs(' next', 20, { baseline: 686, top: 107, bottom: 114 })],
  ]);
  assert.deepEqual(reading.map(([text]) => text), ['[page 1]', 'e.g. ^{1}H precedes a long sequence next']);
});

test('retains separate fraction rows, cross-column text and separate baselines', () => {
  const left = [...scriptGlyphs('Bound x', 20), ...scriptGlyphs('1', 55, raised)];
  const cases = [
    { right: [...scriptGlyphs('2', 55, lowered), ...scriptGlyphs('.', 58.5)] },
    { right: [...scriptGlyphs('2', 58.5, lowered), ...scriptGlyphs('.', 62)], rules: [[55, 96, 62, 96.2]] },
    { right: scriptGlyphs('next column', 190) },
    { right: scriptGlyphs('next baseline', 59, { baseline: 688, top: 105, bottom: 112 }) },
  ];
  for (const { right, rules } of cases) {
    const reading = geometricPage([left, right], rules);
    assert.equal(reading.length, 3);
    assert.ok(reading.every(([, row]) => row.mergedSourceLines === undefined));
  }
});

test('maps PDFium discretionary hyphens after style tokens while preserving literal hyphens', () => {
  const page = native('A bold ex-emplified example-term', (char, i) => ({
    generated: char === ' ',
    ...(i >= 2 && i < 6 ? { fontSize: 10, fontWeight: 700 } : { fontSize: 10, fontWeight: 400 }),
    ...(i === 9 && { isHyphen: true }),
  }));
  const { rows } = project(page);
  assert.equal(rows[1][0], 'A <strong>bold</strong> ex-emplified example-term');
  assert.deepEqual(rows[1][1].softHyphens, [26]);
  const authored = '<strong>literal</strong> [blank]';
  const literal = project(native(authored));
  assert.equal(literal.view[1], '\\<strong>literal\\</strong> \\[blank]');
  assert.deepEqual(literal.rows[1][1].rules, ['reserved-inline-style-marker']);
});

test('puts isolated numbered score rows after the main instructions only with matching drawn score lines and total', () => {
  const nativeOrder = ['No. 2 (15)', 'Total (35)', 'No. 3 (10)', 'No. 1 (10)', 'Question (pts)  Score',
    'Take-home examination', 'Two hours to complete the exam', 'Instructions for this examination'];
  const top = [252, 333, 290, 215, 180, 80, 233, 273];
  const left = [20, 20, 20, 20, 15, 190, 235, 235];
  const make = (lines, rules) => {
    let line = 0, column = 0;
    const page = native(lines.join('\n'), char => {
      if (char === '\n') {
        line++;
        column = 0;
        return { generated: true };
      }
      const x = left[line] + column++ * 7, y = top[line];
      return { bbox: [x, y, x + 6, y + 10], fontSize: 10, horizontalBaseline: 800 - y - 8 };
    });
    page.strokedHorizontalRules = rules;
    return project(page).view.slice(1);
  };
  const rules = [[110, 225, 160, 225.5], [110, 262, 160, 262.5]];
  assert.deepEqual(make(nativeOrder, rules), [nativeOrder[5], nativeOrder[6], nativeOrder[7],
    nativeOrder[4], nativeOrder[3], nativeOrder[0], nativeOrder[2], nativeOrder[1]]);
  assert.deepEqual(make(nativeOrder, rules.slice(0, 1)), nativeOrder);
  const wrongTotal = nativeOrder.with(1, 'Total (36)');
  assert.deepEqual(make(wrongTotal, rules), wrongTotal);
});

test('bounds figure text with visible framed imagery while keeping the caption outside', () => {
  const text = 'A model response\nCoordinates next\nFigure caption';
  let line = 0;
  const page = native(text, char => {
    if (char === '\n') {
      line++;
      return { generated: true };
    }
    const y = [310, 330, 500][line];
    return { bbox: [75, y, 80, y + 10], horizontalBaseline: 800 - y - 8, fontSize: 10 };
  });
  page.imageObjects = [{ bbox: [80, 105, 300, 305], pixelWidth: 440, pixelHeight: 400 }];
  page.strokedFrames = [[70, 100, 520, 450]];
  const { layout } = layoutNativePdfPage(page, pdfSourceLines(text), page.characters);
  const figures = framedPdfFigures(page, layout);
  assert.deepEqual(figures, [{ bbox: [70, 100, 520, 450], start: 0, end: 1 }]);
  const { audit } = decodePdfPua(text, page.characters);
  const rows = [...projectNativePdfPage(text, 1, pdfProjectionPolicy({}), audit, layout, undefined, false,
    undefined, undefined, page.characters, undefined, undefined, page.width, figures)];
  assert.deepEqual(rows.map(([value]) => value), ['[page 1]', '[figure labels · pages/1]', 'A model response',
    'Coordinates next', '[end figure labels]', 'Figure caption']);
  assert.equal(framedPdfFigures({ ...page, imageObjects: [] }, layout), undefined);
});

test('decodes Wingdings C1 control bytes through locked symbol tables and excludes them from control-character warnings', () => {
  const rawText = 'A\u009fB\n\u0097 item';
  const page = native(rawText, (_ch, i) => ({
    fontName: i === 1 ? 'Wingdings' : i === 4 ? 'Wingdings 2' : 'SimSun',
  }));
  const characters = exactPageCharacters(page);
  const symbolControl = decodePdfSymbolControlBytes(rawText, characters);
  assert.equal(symbolControl.replacements.size, 2);
  assert.equal(symbolControl.replacements.get(1), '•');
  assert.equal(symbolControl.replacements.get(4), '⦁');
  const decodedText = applyPdfSymbolControlReplacements(rawText, symbolControl.replacements);
  assert.equal(decodedText, 'A•B\n⦁ item');
  const { audit: pua } = decodePdfPua(decodedText, characters);
  const { layout, audit } = layoutNativePdfPage(page, pdfSourceLines(rawText), characters);
  const diagnostics = pdfPageDiagnostics(rawText, 1, pua, audit, 0, undefined, false, symbolControl.controlOffsets);
  assert.equal(diagnostics.counts.controlCharacters, 0);
  const rows = [...projectNativePdfPage(decodedText, 1, pdfProjectionPolicy({}), pua, layout, undefined, false,
    undefined, undefined, characters, undefined, undefined, page.width, undefined, undefined, symbolControl.lines)];
  assert.deepEqual(rows.map(([value]) => value), ['[page 1]', 'A•B', '⦁ item']);
  assert.ok(rows[1][1].rules.includes('symbol-control-byte-decode'));
});

test('preserves PDF CJK compatibility ideographs, Kangxi radicals, and Unicode soft hyphens', () => {
  const text = '3,3­二甲基丁烷\n摘⾃ ⾃ 塚';
  const page = native(text);
  const { view } = project(page);
  assert.deepEqual(view, ['[page 1]', ...text.split('\n')]);
});

test('ActualText protects PUA and an embedded CID font without a verified symbol slot leaves PUA unresolved', () => {
  const fontEvidence = {
    sourceFont: 'Symbol', baseFont: 'Symbol', embedded: true,
    embeddedFontName: 'SymbolMT', embeddedFontSha256: 'a'.repeat(64),
  };
  const chars = [
    { text: '', bbox: [0, 0, 5, 10], fontName: 'Symbol', fontSize: 10, generated: false, unicodeMapError: false, textObjectIndex: 1, font: fontEvidence },
    { text: 'A', bbox: [6, 0, 12, 10], fontName: 'Symbol', fontSize: 10, generated: false, unicodeMapError: false, textObjectIndex: 2, font: fontEvidence },
  ];
  const nativeRanges = new PdfNativeRanges(chars, 'A');
  const records = [
    { kind: 'ActualText', text: '', start: 0, end: 1, source: { pageId: '1 0 R', type: 'marked-content', location: 'page', objectPaths: [[1]], showRange: [0, 1] } },
    { kind: 'ActualText', text: 'A', start: 1, end: 2, source: { pageId: '1 0 R', type: 'marked-content', location: 'page', objectPaths: [[2]], showRange: [1, 2] } },
  ];
  const logical = logicalReading(records, nativeRanges, 100, new Map());
  assert.equal(logical.characters[0].textObjectIndex, undefined);
  assert.equal(logical.characters[0].font, undefined);
  assert.equal(logical.characters[1].textObjectIndex, undefined);
  assert.equal(logical.characters[1].font, undefined);
  const pua = decodePdfPua(logical.text, logical.characters);
  assert.equal(pua.text, 'A');
  assert.deepEqual(pua.audit.protectedOffsets, [0]);

  const sha = 'b'.repeat(64);
  const subsetFontEvidence = {
    sourceFont: 'FNMFAF+SymbolMT', baseFont: 'FNMFAF+SymbolMT', embedded: true,
    embeddedFontName: 'FNMFAF+SymbolMT', embeddedFontSha256: sha,
  };
  const subsetChar = { text: '', bbox: [0, 0, 5, 10], fontName: 'FNMFAF+SymbolMT', fontSize: 10, generated: false, unicodeMapError: false, textObjectIndex: 3, font: subsetFontEvidence };
  const declFont = {
    id: '2 0 R', baseFont: 'FNMFAF+SymbolMT', subtype: 'Type0',
    cidFont: {
      programId: '3 0 R',
      program: () => ({ sha256: sha, resolve: undefined, glyphCount: 100 }),
      glyphSource: () => ({ encoding: 'Identity-H', cid: 12, cidToGidMap: 'Identity', glyphId: 12 }),
    },
  };
  const glyphs = new PdfPuaGlyphs({ embeddedFontSha256: () => sha }, new PdfDeclarationPageBudget());
  const bound = glyphs.bind({}, declFont, subsetChar, '', { pageId: '1 0 R', streamId: '4 0 R', invocation: 'page', offset: 0, operator: 'Tj', fontId: '2 0 R', objectPath: [1], stringIndex: 0, operandRange: [0, 2], byteRange: [0, 2], sourceCode: '000C', codeCount: 1 });
  assert.deepEqual(bound.candidates, []);
  subsetChar.sourcePua = bound;
  assert.equal(decodePdfPua('', [subsetChar]).text, '[unknown symbol]');
});

test('chineseInlineOrder never merges non-generated displaced spaces into overlapping spans', () => {
  // Source order: "答"(0) "案"(1) "："(2) "市"(3) "一"(4) "棺"(5) " "(6, non-generated displaced left) "终"(7)
  // Plus a generated space between index 2 and 3.
  const line = '答案： 市一棺 终';
  const mk = (text, left, obj, generated = false, width = 10) => ({
    text,
    generated,
    unicodeMapError: false,
    textObjectIndex: obj,
    horizontalBaseline: 100,
    fontSize: 12,
    bbox: [left, 90, left + width, 102],
  });
  const chars = [
    mk('答', 10, 1),
    mk('案', 20, 1),
    mk('：', 30, 1),
    mk(' ', 40, 1, true, 2),
    mk('市', 50, 2),
    mk('一', 60, 2),
    mk('棺', 70, 2),
    mk(' ', 43, 3, false, 4),
    mk('终', 80, 2),
  ];
  const spans = chineseInlineOrder(line, chars);
  assert.ok(spans && spans.length > 0);
  const sorted = [...spans].sort((a, b) => a[0] - b[0]);
  let offset = 0;
  for (const [start, end] of sorted) {
    assert.ok(start < end, `empty span [${start}, ${end}]`);
    assert.ok(start >= offset, `overlapping span [${start}, ${end}] after ${offset}`);
    assert.match(line.slice(offset, start), /^ *$/);
    offset = end;
  }
  assert.match(line.slice(offset), /^ *$/);
});

test('chineseInlineOrder restores visual X order for cross-font math prose and pure-Latin formula lists', () => {
  const mk = (text, left, right, obj, size = 12, base = 100, gen = false) => ({
    text, generated: gen, unicodeMapError: false, textObjectIndex: obj,
    horizontalBaseline: base, fontSize: size, bbox: gen ? null : [left, 90, right, 102],
  });
  const listLine = 'afW , , ';
  const listChars = [
    mk('a', 92.1, 97.5, 1), mk('f', 106.6, 114.4, 1), mk('W', 123.5, 133.4, 1),
    mk(' ', 0, 0, undefined, 12, 100, true),
    mk(',', 98.7, 100.3, 2), mk(' ', 102.7, 105.7, 2), mk(',', 115.4, 117.0, 2), mk(' ', 119.4, 122.4, 2),
  ];
  const listSpans = chineseInlineOrder(listLine, listChars);
  assert.ok(listSpans);
  assert.equal(listSpans.map(([s, e]) => listLine.slice(s, e)).join(''), 'a, f, W');

  const mathLine = '记为 ab//';
  const mathChars = [
    mk('记', 114.6, 125.5, 1, 12, 102.08), mk('为', 127.1, 137.0, 1, 12, 102.08),
    mk(' ', 0, 0, undefined, 12, 102.08, true),
    mk('a', 140.6, 147.0, 2, 13.99, 102.56), mk('b', 156.3, 162.7, 2, 13.99, 102.56),
    mk('/', 147.7, 151.9, 3, 13.99, 102.56), mk('/', 151.9, 156.1, 3, 13.99, 102.56),
  ];
  const mathSpans = chineseInlineOrder(mathLine, mathChars);
  assert.ok(mathSpans);
  assert.equal(mathSpans.map(([s, e]) => mathLine.slice(s, e)).join(''), '记为 a//b');
});

test('Type 3 and Type 1 one-byte fonts verify AGL Differences and 1-byte misplaced ToUnicode targets', async () => {
  const { bindPdfDeclarations } = await import('../dist/pdf/pdf-native-declaration-bind.js');
  const toUnicode = {
    stream: Buffer.from(`begincmap
1 begincodespacerange <0000> <ffff> endcodespacerange
1 beginbfrange <30> <31> [<0030> <0031>] endbfrange
endcmap`, 'latin1'),
  };
  const makeObjects = (font, bytes, chars) => ({
    source: {
      pageId: '1 0 R',
      shows: [{ index: 0, font, fontName: 'F1', streamId: '4 0 R', invocation: 'page', offset: 10, operator: 'Tj',
        strings: [{ bytes, range: { start: 6, end: 10 } }] }],
      actualText: [],
    },
    usesEmbeddedFont: () => false,
    embeddedFontSha256: () => undefined,
    advanceAxis: () => [1, 0],
    origin: i => [i * 8, 2],
    shows: [{ path: [1], glyphs: chars.map((character, index) => ({ character, index })) }],
  });

  // Case 1: Type 3 with 2-byte ToUnicode codespace + 1-byte rules + GID glyph names (e.g. Matplotlib CJK)
  const type3Gid = {
    id: '2 0 R', baseFont: 'FZRJEE+NotoSerifSC', subtype: 'Type3',
    toUnicode, toUnicodeId: '3 0 R',
    glyphDifferences: new Map([[0x30, 'uni00000011'], [0x31, 'uni00000012']]),
  };
  const chars1 = [
    { text: '0', bbox: [1, 2, 8, 9], fontName: 'FZRJEE+NotoSerifSC', textObjectIndex: 1, fontSize: 10, generated: false, unicodeMapError: false },
    { text: '1', bbox: [9, 2, 16, 9], fontName: 'FZRJEE+NotoSerifSC', textObjectIndex: 1, fontSize: 10, generated: false, unicodeMapError: false },
  ];
  bindPdfDeclarations(makeObjects(type3Gid, Uint8Array.of(0x30, 0x31), chars1), chars1, '01', 500);
  assert.equal(chars1.every(c => !c.glyphFinding), true);

  // Case 2: Type 3 without ToUnicode but with standard AGL Differences clears PDFium's spurious unicodeMapError
  const type3Agl = {
    id: '5 0 R', baseFont: 'BMQQDV+DejaVuSans', subtype: 'Type3',
    glyphDifferences: new Map([[0x30, 'zero'], [0x32, 'two']]),
  };
  const chars2 = [
    { text: '0', bbox: [1, 2, 8, 9], fontName: 'BMQQDV+DejaVuSans', textObjectIndex: 1, fontSize: 10, generated: false, unicodeMapError: true },
    { text: '2', bbox: [9, 2, 16, 9], fontName: 'BMQQDV+DejaVuSans', textObjectIndex: 1, fontSize: 10, generated: false, unicodeMapError: true },
  ];
  bindPdfDeclarations(makeObjects(type3Agl, Uint8Array.of(0x30, 0x32), chars2), chars2, '02', 500);
  assert.equal(chars2.every(c => !c.glyphFinding && !c.unicodeMapError), true);

  // Case 3: Type 1 with 2-byte misplaced ToUnicode + AGL Differences including unmapped tabular numerals
  const type1ToUni = {
    stream: Buffer.from(`begincmap
1 begincodespacerange <0000> <ffff> endcodespacerange
1 beginbfrange <5A> <5A> <005A> endbfrange
endcmap`, 'latin1'),
  };
  const type1Font = {
    id: '6 0 R', baseFont: 'YYRFFY+MuseoSans-500', subtype: 'Type1',
    toUnicode: type1ToUni, toUnicodeId: '7 0 R',
    glyphDifferences: new Map([[0x5A, 'Z'], [0x30, 'zero.tnum']]),
  };
  const chars3 = [
    { text: 'Z', bbox: [1, 2, 8, 9], fontName: 'YYRFFY+MuseoSans-500', textObjectIndex: 1, fontSize: 10, generated: false, unicodeMapError: false },
    { text: '0', bbox: [9, 2, 16, 9], fontName: 'YYRFFY+MuseoSans-500', textObjectIndex: 1, fontSize: 10, generated: false, unicodeMapError: false },
  ];
  bindPdfDeclarations(makeObjects(type1Font, Uint8Array.of(0x5A, 0x30), chars3), chars3, 'Z0', 500);
  assert.equal(chars3.every(c => !c.glyphFinding), true);

  // Case 4: Standard homoglyph ToUnicode refinements (/hyphen -> U+2011/U+2212, /space -> U+00A0)
  // are accepted without tounicode-encoding-disagreement, while true conflicts are still reported.
  const refineToUni = {
    stream: Buffer.from(`begincmap
1 begincodespacerange <00> <ff> endcodespacerange
3 beginbfchar <2D> <2011> <20> <00A0> <41> <0058> endbfchar
endcmap`, 'latin1'),
  };
  const refineFont = {
    id: '8 0 R', baseFont: 'T1_0', subtype: 'Type1',
    toUnicode: refineToUni, toUnicodeId: '9 0 R',
    forwardEncoding: { differences: new Map([[0x2D, 'hyphen'], [0x20, 'space'], [0x41, 'A']]) },
  };
  const chars4 = [
    { text: '\u2011', bbox: [1, 2, 5, 9], fontName: 'T1_0', textObjectIndex: 1, fontSize: 10, generated: false, unicodeMapError: false },
    { text: '\u00A0', bbox: [5, 2, 9, 9], fontName: 'T1_0', textObjectIndex: 1, fontSize: 10, generated: false, unicodeMapError: false },
    { text: 'X', bbox: [9, 2, 16, 9], fontName: 'T1_0', textObjectIndex: 1, fontSize: 10, generated: false, unicodeMapError: false },
  ];
  const bound4 = bindPdfDeclarations(makeObjects(refineFont, Uint8Array.of(0x2D, 0x20, 0x41), chars4), chars4, '\u2011\u00A0X', 500);
  const findings4 = bound4.logical.characters.map(c => c.glyphFinding?.reason);
  assert.deepEqual(findings4, [undefined, undefined, 'tounicode-encoding-disagreement']);
});

test('PDF inline graphics support leading, interior, and trailing markers while filtering repeated bullets', () => {
  const text = 'abc def';
  const chars = [...text].map((ch, i) => {
    const left = [40, 48, 56, 64, 92, 100, 108][i];
    return { text: ch, bbox: [left, 100, left + 7, 112], fontSize: 12, horizontalBaseline: 688, generated: ch === ' ' };
  });
  const rasters = [
    { placement: 'next-to-text', sourceLine: 1, bbox: [24, 100, 36, 112] },
    { placement: 'next-to-text', sourceLine: 1, bbox: [68, 100, 84, 112] },
    { placement: 'next-to-text', sourceLine: 1, bbox: [120, 100, 132, 112] },
  ];
  // The first bullet would otherwise align with the start of this line.
  const bullets = [
    { bbox: [23, 100, 31, 108], pixelWidth: 16, pixelHeight: 16 },
    { bbox: [23, 120, 31, 128], pixelWidth: 16, pixelHeight: 16 },
    { bbox: [23, 140, 31, 148], pixelWidth: 16, pixelHeight: 16 },
  ];
  const only = imageObjects => pdfInlineStyles(text, chars, [], 600, 800, new PdfInlineGraphics([], 800, { imageObjects }), [1]);
  assert.equal(only(bullets.slice(0, 1)).length, 1);
  assert.equal(only(bullets).length, 0);
  assert.equal(only([{ ...bullets[0], bbox: [35, 100, 47, 112] }]).length, 0);
  assert.equal(only([{ ...bullets[0], bbox: [10, 92, 34, 114] }]).length, 0);
  const graphics = new PdfInlineGraphics([], 800, { rasterRegions: rasters, imageObjects: bullets });
  const styles = pdfInlineStyles(text, chars, [], 600, 800, graphics, [1]);
  assert.equal(styles.length, 3);
  assert.deepEqual(styles.map(s => s.start), [0, 3, 7]);
  assert.ok(validPdfInlineStyles(styles, text));
  assert.equal(renderPdfInlineStyles(text, styles).text, '[graphic] abc [graphic] def [graphic]');
});

test('PUA policy emits deduplicated rejected candidates on ambiguous unresolved decisions', () => {
  const candidates = Array.from({ length: MAX_FONT_PUA_ALTERNATIVES + 3 }, (_, i) => ({
    rule: 'reverse-cmap-alias',
    text: String.fromCharCode(0x41 + i),
    glyphId: 10 + i,
    evidence: { glyphId: 10 + i },
  }));
  const decision = decideFontPuaCandidate(candidates);
  assert.equal(decision.selected, undefined);
  assert.equal(decision.recovery.evidenceStatus, 'ambiguous');
  assert.equal(decision.recovery.decision, 'retain-unresolved');
  assert.equal(decision.candidates?.length, MAX_FONT_PUA_ALTERNATIVES);
  assert.equal(decision.omittedCandidates, 3);
  assert.ok(isFontPuaCandidateList(decision.candidates));

  const pdfAudit = decodePdfPua('\ue001', [{
    text: '\ue001',
    textObjectIndex: 1,
    generated: false,
    sourcePua: {
      sourceText: '\ue001',
      candidates: [
        { rule: 'reverse-cmap-alias', text: 'α', glyphId: 1, evidence: {} },
        { rule: 'glyph-name', text: 'β', glyphId: 1, glyphName: 'beta', evidence: {} },
      ],
    },
  }]);
  assert.equal(pdfAudit.text, '[unknown symbol]');
  assert.equal(pdfAudit.audit.unmappedMarkers[0].candidates?.length, 2);
  assert.ok(isFontPuaCandidateList(pdfAudit.audit.unmappedMarkers[0].candidates));
});

test('additional inline graphics exclude horizontal rules and decline rows crowded with symbols', () => {
  const text = 'abcdefgh';
  const chars = [...text].map((ch, i) => ({
    text: ch, bbox: [10 + i * 24, 100, 18 + i * 24, 112], fontSize: 12, horizontalBaseline: 688,
  }));
  const images = Array.from({ length: chars.length - 1 }, (_, i) => ({
    bbox: [20 + i * 24, 100, 32 + i * 24, 112], pixelWidth: 16, pixelHeight: 16,
  }));
  const markers = extras => pdfInlineStyles(text, chars, [], 600, 800, new PdfInlineGraphics([], 800, extras), [1])
    .filter(style => style.kind === 'graphic');
  assert.equal(markers({ imageObjects: images.slice(0, 6) }).length, 6);
  assert.deepEqual(markers({ imageObjects: images }), []);
  const bbox = images[0].bbox;
  const rasterRegions = [{ placement: 'next-to-text', sourceLine: 1, bbox }];
  assert.equal(markers({ imageObjects: [images[0]], rasterRegions }).length, 1);
  assert.deepEqual(markers({ imageObjects: [images[0]], rasterRegions, horizontalStyleRules: [[19, 111, 33, 112]] }), []);
  assert.deepEqual(markers({ rasterRegions: [{ ...rasterRegions[0], sourceLine: 2 }] }), []);
});
