import assert from 'node:assert/strict';
import test from 'node:test';
import { PDFDocument, PDFHexString, PDFName, PDFString } from '@cantoo/pdf-lib';
import { openPdfDeclarationSource } from '../dist/pdf/pdf-native-declaration-source.js';

async function openDeclarationFixture(makePage) {
  const document = await PDFDocument.create({ updateMetadata: false });
  const page = document.addPage();
  const context = document.context;
  const font = context.register(context.obj({ Type: 'Font', Subtype: 'Type1', BaseFont: 'Helvetica' }));
  const resources = { Font: { F1: font } };
  const register = (value, attributes) => context.register(context.flateStream(value, attributes));
  const structure = items => {
    const root = context.register(context.obj({ Type: 'StructTreeRoot', K: items }));
    document.catalog.set(PDFName.of('StructTreeRoot'), root);
  };
  const streams = makePage({ page, resources, register, structure, context, document });
  page.node.set(PDFName.of('Contents'), context.obj(streams));
  page.node.set(PDFName.of('Resources'), context.obj(resources));
  const source = await openPdfDeclarationSource(await document.save());
  assert.ok(source);
  return source;
}

async function declarationFixture(makePage) {
  const source = await openDeclarationFixture(makePage);
  assert.equal(source.pageCount, 1);
  const declaration = source.readPage(1);
  assert.ok(declaration);
  return declaration;
}

test('PDF declaration scanner retains raw strings and contiguous structure MCIDs across page streams', async () => {
  const first = String.raw`/Span << /MCID 5 >> BDC BT /F1 12 Tf [(A\051) -10 <4>] TJ ET EMC
/Span << /MCID 6 >> BDC BT /F1 12 Tf (C)`;
  const second = 'Tj ET EMC';
  let firstId, secondId;
  const page = await declarationFixture(({ page, register, structure, context }) => {
    firstId = register(first);
    secondId = register(second);
    structure([context.register(context.obj({ Type: 'StructElem', S: 'Span', Pg: page.ref,
      ActualText: PDFHexString.of('FEFF0051000A0052'), K: [5, { Type: 'MCR', MCID: 6, Stm: firstId }] }))]);
    return [firstId, secondId];
  });
  assert.equal(page.shows[0].operator, 'TJ');
  assert.deepEqual(page.shows[0].strings.map(operand => [
    Buffer.from(operand.bytes).toString('hex'), first.slice(operand.range.start, operand.range.end),
  ]), [['4129', String.raw`(A\051)`], ['40', '<4>']]);
  assert.equal(page.shows[1].streamId, String(secondId));
  assert.equal(page.shows[1].strings[0].streamId, String(firstId));
  assert.deepEqual(page.actualText.map(span => [span.kind, span.text, span.showStart, span.showEnd, span.ambiguous]),
    [['structure-tree', 'Q\nR', 0, 2, false]]);
});

test('conditional marked paths, XObject images and Forms make covering declaration ranges ambiguous', async () => {
  const page = await declarationFixture(({ page, resources, register, structure, context }) => {
    const hidden = context.register(context.obj({ Type: 'OCG', Name: PDFString.of('Layer') }));
    resources.Properties = { Hidden: hidden };
    resources.XObject = {
      Img: register(Uint8Array.of(0), { Type: 'XObject', Subtype: 'Image', Width: 1, Height: 1,
        ColorSpace: 'DeviceGray', BitsPerComponent: 8, OC: hidden }),
      Fm: register('BT /F1 12 Tf (X) Tj ET', { Type: 'XObject', Subtype: 'Form', BBox: [0, 0, 50, 50], OC: hidden }),
    };
    structure([context.register(context.obj({ Type: 'StructElem', S: 'Span', Pg: page.ref, K: 7,
      ActualText: PDFString.of('conditional form') }))]);
    return [register([
      '/Span << /ActualText (conditional path) >> BDC /OC /Hidden BDC 1 1 5 5 re f EMC EMC',
      '/Span << /ActualText (conditional image) >> BDC /Img Do EMC',
      '/Span << /MCID 7 >> BDC /Fm Do EMC',
      '/Span << /ActualText (ordinary text) >> BDC BT /F1 12 Tf (Y) Tj ET EMC',
    ].join('\n'))];
  });
  assert.deepEqual(page.actualText.map(span => [span.text, span.nonTextPaint, span.ambiguous]), [
    ['conditional path', true, true],
    ['conditional image', true, true],
    ['ordinary text', false, false],
    ['conditional form', false, true],
  ]);
  assert.deepEqual(page.shows.map(show => show.conditional), [true, undefined]);
});

test('escaped property names are resolved once inside compressed object streams', async () => {
  const page = await declarationFixture(({ context, resources, register }) => {
    const properties = context.obj({ A: { ActualText: PDFString.of('first') } });
    properties.set(PDFName.of('#2341'), context.obj({ ActualText: PDFString.of('second') }));
    resources.Properties = properties;
    return [register([
      'BT /F1 12 Tf /Span /A BDC (X) Tj EMC /Span /#2341 BDC (Y) Tj EMC ET',
    ].join('\n'))];
  });
  assert.deepEqual(page.actualText.map(span => span.text), ['first', 'second']);
});

test('structure declarations with duplicate, missing and noncontiguous MCIDs retain per-page coverage', async () => {
  const page = await declarationFixture(({ page, register, structure, context }) => {
    const stream = register([
      'BT /F1 12 Tf',
      '/Span << /MCID 1 >> BDC (A) Tj EMC',
      '/Span << /MCID 2 >> BDC (B) Tj EMC /Span << /MCID 2 >> BDC (C) Tj EMC',
      '/Span << /MCID 3 >> BDC (D) Tj EMC (gap) Tj /Span << /MCID 4 >> BDC (E) Tj EMC',
      '/Span << /MCID 5 >> BDC (F) Tj EMC',
      'ET',
    ].join('\n'));
    const claim = (text, kids) => ({ Type: 'StructElem', S: 'Span', Pg: page.ref, K: kids, ActualText: PDFString.of(text) });
    const repeatedMcr = context.register(context.obj({ Type: 'MCR', MCID: 1 }));
    structure([
      claim('repeated anchor', [1, 1]), claim('repeated MCR', [repeatedMcr, repeatedMcr]),
      claim('duplicate marked ranges', 2), claim('paint gap', [3, 4]),
      claim('missing anchor', 66), claim('missing kids', []),
      claim('mismatched stream owner', { Type: 'MCR', Stm: stream, StmOwn: stream, MCID: 5 }), claim('located', 5),
    ]);
    return [stream];
  });
  assert.deepEqual(page.actualText.map(span => span.text), ['located']);
  assert.equal(page.unboundStructureActualText, 7);
  assert.equal(page.structureInspectionUnavailable, undefined);
});

test('a cross-page structure declaration contributes once per identified page', async () => {
  const source = await openDeclarationFixture(({ page, document, structure }) => {
    const second = document.addPage();
    document.addPage();
    structure([{
      Type: 'StructElem', S: 'Span', ActualText: PDFString.of('cross-page'), K: [page.ref, second.ref, page.ref]
        .map(Pg => ({ Type: 'MCR', MCID: 0, Pg })),
    }]);
    return [];
  });
  assert.equal(source.pageCount, 3);
  for (const number of [1, 2]) {
    const page = source.readPage(number);
    assert.deepEqual(page.actualText, []);
    assert.equal(page.unboundStructureActualText, 1);
    assert.equal(page.structureInspectionUnavailable, undefined);
  }
  assert.equal(source.readPage(3)?.unboundStructureActualText, undefined);
});

test('unassignable structure declarations report unavailable coverage alongside known declarations', async () => {
  const page = await declarationFixture(({ page, resources, register, structure }) => {
    structure([
      { Type: 'StructElem', S: 'Span', Pg: resources.Font.F1, K: 0, ActualText: PDFString.of('wrong page reference') },
      { Type: 'StructElem', S: 'Span', Pg: page.ref, K: 0, ActualText: PDFString.of('located') },
    ]);
    return [register('/Span << /MCID 0 >> BDC BT /F1 12 Tf (A) Tj ET EMC')];
  });
  assert.equal(page.structureInspectionUnavailable, true);
  assert.equal(page.unboundStructureActualText, undefined);
  assert.deepEqual(page.actualText.map(span => span.text), ['located']);
});
