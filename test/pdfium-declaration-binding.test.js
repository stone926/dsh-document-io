import assert from 'node:assert/strict';
import test from 'node:test';
import { PDFDocument, PDFName, PDFString } from '@cantoo/pdf-lib';
import { openPdfiumDocument } from '../dist/pdf/pdfium-engine.js';
import { PdfDeclarationPageBudget } from '../dist/pdf/pdf-native-declaration-reading.js';
import { PdfPuaGlyphs } from '../dist/pdf/pdf-native-pua-glyph.js';
import { symbolFontTable } from '../dist/font/symbol-maps.js';

function addPage(document, commands, { form, alpha, hidden, font } = {}) {
  const { context } = document;
  const page = document.addPage();
  const resources = {};
  if (form) {
    resources.XObject = { Fm: context.register(context.flateStream(form, {
      Type: 'XObject', Subtype: 'Form', BBox: [0, 0, 100, 100], Resources: {},
    })) };
  }
  if (alpha !== undefined) resources.ExtGState = { Alpha: { Type: 'ExtGState', ca: alpha } };
  if (hidden) resources.Properties = { Hidden: hidden };
  if (font) resources.Font = { F: font };
  page.node.set(PDFName.of('Contents'), context.register(context.flateStream(commands)));
  page.node.set(PDFName.of('Resources'), context.obj(resources));
  return page;
}

function tagGraphics(document, pages) {
  const { context } = document;
  const children = pages.map(([page, text]) => context.register(context.obj({
    Type: 'StructElem', S: 'Span', Pg: page.ref, K: 0, ActualText: PDFString.of(text),
  })));
  document.catalog.set(PDFName.of('StructTreeRoot'), context.register(context.obj({ Type: 'StructTreeRoot', K: children })));
}

async function open(t, document) {
  const native = await openPdfiumDocument(await document.save());
  t.after(() => native.close());
  return native;
}

test('source PUA binding keeps invalid CID glyphs and explicit .notdef assignments unresolved', () => {
  const sourceText = '\uf061', sha256 = 'a'.repeat(64);
  const character = { fontName: 'Symbol', textObjectIndex: 1, font: { sourceFont: 'Symbol', baseFont: 'Symbol', embedded: false } };
  const objects = { embeddedFontSha256: () => sha256 };
  const glyphs = new PdfPuaGlyphs(objects, new PdfDeclarationPageBudget());
  const table = symbolFontTable('Symbol');
  const simpleEncoding = { table, base14: true, encoding: { differences: new Map([[97, '.notdef']]) } };
  assert.deepEqual(glyphs.bind({}, { baseFont: 'Symbol', simpleEncoding }, character, sourceText, { sourceCode: '61' }),
    { sourceText, reason: 'embedded-font-notdef', source: { sourceCode: '61' } });
  for (const [glyphId, reason] of [[0, 'embedded-font-notdef'], [65535, 'unverified-embedded-font-glyph']]) {
    const cidFont = { glyphSource: () => ({ glyphId }), program: () => ({ sha256, resolve: { hasGlyphId: () => false } }) };
    assert.deepEqual(glyphs.bind({}, { baseFont: 'Symbol', cidFont }, character, sourceText, { sourceCode: '002A' }),
      { sourceText, reason, source: { sourceCode: '002A' } });
  }
});

test('source PUA positions share hypotheses only for the same verified font and operand', () => {
  const sha256 = 'a'.repeat(64), otherSha256 = 'b'.repeat(64), sourceText = '\ue020';
  const objects = { embeddedFontSha256: object => object.sha256 };
  const glyphs = new PdfPuaGlyphs(objects, new PdfDeclarationPageBudget());
  const resolver = { hasGlyphId: () => true, candidatesByCode: () => ({ candidates: [] }), candidatesByGlyphId: glyphId => ({ candidates: [{
    rule: 'reverse-cmap', text: glyphId === 1 ? 'α' : 'β', glyphId,
  }] }) };
  const cidFont = { programId: '6 0 R', program: () => ({ sha256, resolve: resolver }),
    glyphSource: sourceCode => ({ glyphId: Number.parseInt(sourceCode, 16) }) };
  const font = { baseFont: 'ProofGlyphs', cidFont };
  const bind = (object, source) => glyphs.bind(object, font, { fontName: 'ProofGlyphs', textObjectIndex: 1 }, sourceText, source);
  const first = bind({ sha256 }, { sourceCode: '0001', byteRange: [0, 2] });
  const second = bind({ sha256 }, { sourceCode: '0001', byteRange: [2, 4] });
  const otherOperand = bind({ sha256 }, { sourceCode: '0002', byteRange: [4, 6] });
  const invalidFont = bind({ sha256: otherSha256 }, { sourceCode: '0001', byteRange: [6, 8] });
  assert.equal(first.candidates, second.candidates);
  assert.deepEqual(first.source.byteRange, [0, 2]);
  assert.deepEqual(second.source.byteRange, [2, 4]);
  assert.equal(otherOperand.candidates[0].text, 'β');
  assert.equal(invalidFont.reason, 'unverified-embedded-font-glyph');
});

test('graphics-only ActualText shares a native position in source paint order', async t => {
  const document = await PDFDocument.create();
  const page = addPage(document, [
    '/Span << /MCID 0 >> BDC 20 20 10 10 re f EMC',
    '/Span << /ActualText (SECOND) >> BDC 40 20 10 10 re f EMC',
  ].join('\n'));
  tagGraphics(document, [[page, 'FIRST']]);
  const result = (await open(t, document)).readPage(1);
  assert.equal(result.text, '');
  assert.equal(result.logical?.text, 'FIRSTSECOND');
  assert.deepEqual(result.logical.declarations.map(({ nativeRange, logicalRange, source }) => [
    nativeRange, logicalRange, source.type, source.objectPaths,
  ]), [
    [[0, 0], [0, 5], 'structure-tree', [[1]]],
    [[0, 0], [5, 11], 'marked-content', [[2]]],
  ]);
  assert.equal(result.declarationIssues, undefined);
});

test('graphics-only ActualText proves Form child paint and rejects overlapping claims', async t => {
  const document = await PDFDocument.create();
  const conflict = addPage(document, '/Span << /MCID 0 >> BDC /Fm Do EMC', {
    form: '/Span << /ActualText (INNER) >> BDC 40 40 15 15 re f EMC',
  });
  addPage(document, '/Span << /ActualText (CLIPPED) >> BDC /Fm Do EMC', {
    form: '0 0 20 20 re W n 40 40 15 15 re f',
  });
  addPage(document, '/Span << /ActualText (VISIBLE) >> BDC /Fm Do EMC', {
    form: '0 0 20 20 re W n 5 5 10 10 re f',
  });
  addPage(document, '/Span << /ActualText (TRANSPARENT) >> BDC /Alpha gs 10 10 10 10 re f EMC', { alpha: 0 });
  tagGraphics(document, [[conflict, 'WHOLE']]);
  const native = await open(t, document);
  for (const [page, unboundActualText] of [[1, 2], [2, 1], [4, 1]]) {
    const reading = native.readPage(page);
    assert.equal(reading.text, '');
    assert.equal(reading.logical, undefined);
    assert.deepEqual(reading.declarationIssues, { unboundActualText, unboundTextShows: 0 });
  }
  const visible = native.readPage(3);
  assert.equal(visible.logical?.text, 'VISIBLE');
  assert.deepEqual(visible.logical.declarations[0].source.objectPaths, [[1]]);
  assert.equal(visible.declarationIssues, undefined);
});

test('optional-content paint and text shows do not authorize declaration replacements', async t => {
  const document = await PDFDocument.create();
  const { context } = document;
  const hidden = context.register(context.obj({ Type: 'OCG', Name: PDFString.of('Hidden') }));
  document.catalog.set(PDFName.of('OCProperties'), context.obj({ OCGs: [hidden], D: { BaseState: 'ON', OFF: [hidden] } }));
  const cmap = context.register(context.flateStream([
    '/CIDInit /ProcSet findresource begin 12 dict begin begincmap',
    '/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def',
    '/CMapName /FixtureToUnicode def /CMapType 2 def',
    '1 begincodespacerange <00> <FF> endcodespacerange',
    '1 beginbfchar <58> <0059> endbfchar',
    'endcmap CMapName currentdict /CMap defineresource pop end end',
  ].join('\n')));
  const font = context.register(context.obj({ Type: 'Font', Subtype: 'Type1', BaseFont: 'Helvetica', ToUnicode: cmap }));
  addPage(document, [
    '/Span << /ActualText (HIDDEN) >> BDC /OC /Hidden BDC 20 20 10 10 re f EMC EMC',
    '/Span << /ActualText (VISIBLE) >> BDC 40 20 10 10 re f EMC',
  ].join('\n'), { hidden });
  addPage(document, '/OC /Hidden BDC BT /F 12 Tf 30 20 Td (X) Tj ET EMC', { hidden, font });
  const native = await open(t, document);
  const paint = native.readPage(1);
  assert.equal(paint.logical?.text, 'VISIBLE');
  assert.deepEqual(paint.declarationIssues, { unboundActualText: 1, unboundTextShows: 0 });
  const text = native.readPage(2);
  assert.equal(text.logical, undefined);
  assert.deepEqual(text.declarationIssues, { unboundActualText: 0, unboundTextShows: 1 });
});
