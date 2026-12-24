import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { DEFAULTS } from '../dist/document-service.js';
import { MAX_EMBEDDED_OFFICE_DEPTH, parseEmbeddedOfficeManifest } from '../dist/office/embedded-office-artifacts.js';
import { parsePresentation } from '../dist/pptx/pptx-parser.js';
import { pptDrawingShapeEntries, pptSmallShapeAnchor } from '../dist/pptx/legacy-ppt-text.js';
import { matchOriginalPptSlide, samePptAnchor } from '../dist/pptx/pptx-ppt-source-text.js';
import { readXmlTree, XmlBudget } from '../dist/word/word-xml.js';
import { M, P, R } from '../dist/pptx/pptx-xml.js';
import { extractionAlert } from '../dist/reading-semantics.js';
import { axChar, axmath, embeddedStream, mathTypeOle } from './embedded-equation-fixture.js';
import { chartWorkbook, frame, namedOlePackage, object, oleDeck, olePresentation, oleRelation, ooxml, SLIDE } from './pptx-ole-fixture.js';
import { docx } from './word-docx-fixture.js';

const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const mtef = (char, partial = false) => mathTypeOle(Buffer.concat([Buffer.from([5, 1, 0, 6, 0]), Buffer.from('DSMT6\0\0'),
  Buffer.from([1, 0, 2, 0, 131, char.charCodeAt(0), 0, ...(partial ? [102, 1, 0x7a] : []), 0, 0])]));

async function parse(t, slide, relations, embeddings, depth = 0) {
  return parseDeck(t, olePresentation(slide, relations, embeddings), { depth });
}

async function parseDeck(t, bytes, { selection, depth = 0, config = DEFAULTS } = {}) {
  const dir = await mkdtemp(join(tmpdir(), 'docio-pptx-ole-math-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const source = join(dir, 'test.pptx'), output = join(dir, 'parsed');
  await writeFile(source, bytes);
  const metadata = await parsePresentation(source, output, config, 'pptx-ole-regression', selection, undefined, undefined, depth);
  const artifact = name => readFile(join(output, name), 'utf8');
  return { metadata, payload: name => readFile(join(output, name)), view: await artifact('view.txt'), document: JSON.parse(await artifact('document.json')),
    audit: metadata.artifacts.compatibilityAudit ? JSON.parse(await artifact(metadata.artifacts.compatibilityAudit)) : undefined,
    index: JSON.parse(await artifact('line-index.json')) };
}

test('PPTX extracts relationship-bound MathType, MTEF with missing ProgID, and AxMath at the frame', async t => {
  const complete = mtef('x'), unknown = mtef('y');
  const ax = embeddedStream('Contents', axmath(axChar('z'), 'Times New Roman;'.repeat(150)));
  const active = object('math', 'Equation.DSMT4', { saved: true });
  const alternate = `<mc:AlternateContent><mc:Choice Requires="v">${object('ignored', 'Equation.DSMT4')}</mc:Choice>
    <mc:Fallback>${active}</mc:Fallback></mc:AlternateContent>`;
  const { metadata, view, document, audit, index } = await parse(t,
    frame(4, object('ax', 'Equation.AxMath')) + frame(2, alternate) + frame(3, object('blank', '')),
    ['math', 'ignored', 'blank', 'ax'].map(id => oleRelation(id)), { math: complete, ignored: mtef('q'), blank: unknown, ax });

  assert.equal(view, '[Slide 1]\nBefore\n$x$\n$y$\n$z$\n');
  assert.ok(metadata.artifacts.pictures);
  assert.equal(audit.alerts, undefined);
  const math = audit.oleObjects.find(entry => entry.shapeId === '2');
  assert.equal(math.relationshipId, 'math');
  assert.equal(math.previewRelationshipId, 'image');
  assert.equal(math.disposition, 'preview-picture');
  assert.equal(math.math.status, 'decoded');
  assert.equal(math.math.relatedPart, 'deck/embeddings/math.bin');
  assert.equal(math.math.objectSha256, digest(complete));
  assert.equal(math.math.decoder.provenance.stream, 'Equation Native');
  assert.equal(math.math.decoder.provenance.streamSha256, digest(complete.subarray(-4096)));
  assert.equal(audit.oleObjects.find(entry => entry.shapeId === '3').math.decoder.typeEvidence.hasEquationNative, true);
  assert.equal(audit.oleObjects.find(entry => entry.shapeId === '4').math.decoder.provenance.stream, 'Contents');
  const formula = document.texts.find(item => item.text === '$x$');
  assert.equal(formula.sourceObject, math.sourceId);
  const location = { l: 100, t: 600, r: 1100, b: 800, coord_origin: 'TOPLEFT' };
  assert.deepEqual(formula.prov, [{ page_no: 1, bbox: location }]);
  assert.deepEqual(index.blocks.find(block => block.blockId === formula.self_ref).locations,
    [{ page: 1, bbox: location, unit: 'emu', coordinateOrigin: 'TOPLEFT' }]);
  assert.equal(document.pictures[0].sourceObject, `${SLIDE}#shape-2`);
});

test('PPTX keeps verified packaged filenames without deriving them from captions, temporary paths or part names', async t => {
  const data = docx('<w:p><w:r><w:t>child</w:t></w:r></w:p>');
  const files = {
    unicode: namedOlePackage(data, '季度 税务📄.docx'),
    ascii: namedOlePackage(data, 'ignored.docx', { unicode: false, ansiPath: 'C:\\archive\\Budget Q4.docx' }),
    bytes: namedOlePackage(data, 'ignored.docx', { unicode: false, ansiPath: Buffer.from('C:/\xe9tude.docx', 'latin1') }),
    bad: namedOlePackage(data, 'invalid:stream.docx'),
    bare: data,
  };
  const { metadata, payload, view } = await parse(t, Object.keys(files).map((id, index) =>
    frame(index + 2, object(id, 'Package', { saved: true })).replace('name="Embedded object"', 'name="Caption.docx"')).join(''),
  Object.keys(files).map(id => oleRelation(id)), files);
  const entries = parseEmbeddedOfficeManifest(await payload(metadata.artifacts.embeddedDocuments));
  assert.deepEqual(entries.map(entry => [entry.originalFilename, entry.uniqueOriginalFilename]), [
    ['季度 税务📄.docx', true], ['Budget Q4.docx', true], [undefined, undefined], [undefined, undefined], [undefined, undefined],
  ]);
  assert.ok(entries.every(entry => entry.sha256 === digest(data) && entry.bytes === data.length));
  assert.doesNotMatch(view, /Caption\.docx|source files|saved\.tmp/);
});

test('PPTX filename uniqueness counts live alternatives once and finds collisions outside selected slides', async t => {
  const first = docx('<w:p><w:r><w:t>selected child</w:t></w:r></w:p>');
  const second = docx('<w:p><w:r><w:t>unselected child</w:t></w:r></w:p>');
  const shared = object('first', 'Package');
  const fallback = object('fallback', 'Package');
  const alternate = `<mc:AlternateContent><mc:Choice Requires="p">${shared}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;
  const firstSlide = { content: frame(2, alternate) + frame(3, object('case-a', 'Package')),
    relations: ['first', 'fallback', 'case-a'].map(id => oleRelation(id)) };
  const lastSlide = { content: frame(2, object('case-b', 'Package')), relations: [oleRelation('case-b')] };
  const files = {
    first: namedOlePackage(first, 'Only Once.docx'), fallback: namedOlePackage(second, 'Only Once.docx'),
    'case-a': namedOlePackage(first, 'RéPort.docx'), 'case-b': namedOlePackage(second, 'RE\u0301PORT.DOCX'),
  };
  const { metadata, payload, view } = await parseDeck(t, oleDeck([firstSlide, lastSlide], files), { selection: { pages: [1] } });
  assert.deepEqual(metadata.selectedSlides, [1]);
  assert.doesNotMatch(view, /\[Slide 2\]/);
  const entries = parseEmbeddedOfficeManifest(await payload(metadata.artifacts.embeddedDocuments));
  assert.deepEqual(entries.map(entry => [entry.originalFilename, entry.uniqueOriginalFilename]), [['Only Once.docx', true], ['RéPort.docx', undefined]]);
});

test('PPTX keeps a selected embedded filename as evidence when other slide XML prevents a complete uniqueness scan', async t => {
  const child = namedOlePackage(docx(''), 'Verified.docx');
  const bytes = oleDeck([
    { content: frame(2, object('child', 'Package')), relations: [oleRelation('child')] },
    { raw: '<unavailable', relations: [] },
  ], { child });
  const { metadata, payload } = await parseDeck(t, bytes, { selection: { pages: [1] } });
  const [entry] = parseEmbeddedOfficeManifest(await payload(metadata.artifacts.embeddedDocuments));
  assert.equal(entry.originalFilename, 'Verified.docx');
  assert.equal(entry.uniqueOriginalFilename, undefined);
});

const officeFixture = name => readFile(new URL(`./fixtures/office/${name}`, import.meta.url));

const uint = value => {
  const buffer = Buffer.alloc(4);
  buffer.writeUInt32LE(value);
  return buffer;
};

function packager(payload, sizeDelta = 0) {
  const slot = Buffer.from('C:\\source\\record.ppt\0');
  const native = Buffer.concat([Buffer.from([2, 0]), Buffer.from('record.ppt\0'), slot, Buffer.from([0, 0, 3, 0]),
    uint(slot.length), slot, uint(payload.length), payload, Buffer.alloc(2)]);
  return embeddedStream('\x01Ole10Native', Buffer.concat([uint(native.length + sizeDelta), native]));
}

test('PPTX saves verified Office payloads from internal relationships with unique placements and original bytes', async t => {
  const [doc, ppt, xls] = await Promise.all(['simple.doc', 'basic_test_ppt_file.ppt', 'SimpleWithFormula.xls'].map(officeFixture));
  const assets = {
    docx: docx('<w:p><w:r><w:t>Embedded role</w:t></w:r></w:p>'),
    doc, ppt, xls,
    pptx: ooxml('ppt/presentation.xml', 'presentationml.presentation.main', `<p:presentation xmlns:p="${P}"/>`),
    xlsx: chartWorkbook().bytes,
  };
  const wrapped = packager(ppt);
  const other = embeddedStream('Package', xls);
  const placements = Object.keys(assets).map((format, index) =>
    frame(2 + index, object(format, 'Package', { saved: true, icon: format === 'xlsx' }))).join('');
  const rel = (id, type) => [id, `${R}/${type}`, `../embeddings/${id}.bin`];
  const rels = Object.keys(assets).map(id => rel(id, id.endsWith('x') ? 'package' : 'oleObject'));
  const { metadata, document, view, payload } = await parse(t, placements + frame(8, object('wrapped', 'Package'))
    + frame(8, object('packageStream', '', { saved: true })) + frame(9, object('external', 'Package', { saved: true, link: true }))
    + frame(10, object('malformed', 'Package', { saved: true })) + frame(11, object('wrong', 'Package', { saved: true }))
    + frame(12, object('fragment-target', 'Package', { saved: true })) + frame(13, object('false-root', 'Package', { saved: true }))
    + frame(14, object('false-cfb', 'Package', { saved: true })),
    [...rels, oleRelation('wrapped'), oleRelation('packageStream'), [...oleRelation('external', 'https://invalid.example/file'), true],
      oleRelation('malformed'), rel('wrong', 'image'), oleRelation('fragment-target', '../embeddings/ppt.bin#named-part'),
      oleRelation('false-root'), oleRelation('false-cfb')],
    { ...assets, wrapped, packageStream: other, malformed: packager(ppt, -1), wrong: xls,
      'false-root': ooxml('ppt/presentation.xml', 'presentationml.presentation.main', '<document/>'),
      'false-cfb': embeddedStream('WordDocument', Buffer.alloc(4096)) });

  const entries = parseEmbeddedOfficeManifest(await payload(metadata.artifacts.embeddedDocuments));
  assert.equal(entries.length, 8);
  assert.deepEqual(new Set(entries.map(entry => entry.format)), new Set(Object.keys(assets)));
  assert.equal(new Set(entries.map(entry => entry.sourceId)).size, 8);
  assert.equal(entries.filter(entry => entry.sourceObject.endsWith('#shape-8')).length, 2);
  assert.equal(new Set(entries.map(entry => entry.file)).size, 6);
  for (const entry of entries) {
    const expected = assets[entry.format];
    assert.deepEqual(await payload(entry.file), expected);
    assert.equal(entry.sha256, digest(expected));
    assert.equal(entry.bytes, expected.length);
    const marker = document.texts.find(item => item.sourceObject === entry.sourceId);
    assert.equal(marker.label, 'object_marker');
    assert.equal(marker.text, `[embedded ${entry.format.toUpperCase()} document]`);
    assert.equal(entry.page, 1);
  }
  const [wrappedRecord, packagedRecord] = entries.slice(-2);
  assert.equal(wrappedRecord.relatedPart, 'deck/embeddings/wrapped.bin');
  assert.equal(wrappedRecord.packageBytes, wrapped.length);
  assert.equal(wrappedRecord.packageSha256, digest(wrapped));
  assert.equal(wrappedRecord.wrapper, 'ole10native');
  assert.equal(packagedRecord.wrapper, 'package-stream');
  assert.equal(packagedRecord.packageSha256, digest(other));
  assert.match(view, /\[Figure [^\n]+\]\n\[embedded XLSX document\]/);
  assert.doesNotMatch(view, /record\.ppt|invalid\.example/);
  assert.equal(metadata.warnings.filter(warning => warning.startsWith('PPTX_EMBEDDED_DOCUMENT_UNAVAILABLE:')).length, 3);
});

test('PPTX reads exact OMML under Equation ProgIDs and retains a chart-only BIFF storage as a visual object', async t => {
  const raw = Buffer.from(`<m:oMath xmlns:m="${M}"><m:r><m:t>x</m:t></m:r></m:oMath>`);
  const inner = Buffer.concat([raw, Buffer.alloc(4096, 0x20)]);
  const wrapped = packager(inner);
  const chart = Buffer.alloc(4096);
  Buffer.from([0x09, 0x08, 16, 0, 0, 6, 0x20, 0]).copy(chart);
  chart[20] = 0x0a;
  const { metadata, view, document, audit } = await parse(t,
    frame(2, object('raw', 'Equation.3', { saved: true })) + frame(3, object('package-raw', 'Equation.DSMT4'))
    + frame(4, object('chart', 'Excel.Chart.8', { saved: true })) + frame(5, object('wrapped', 'Equation.3')),
    [oleRelation('raw'), ['package-raw', `${R}/package`, '../embeddings/raw.bin'], oleRelation('chart'), oleRelation('wrapped')],
    { raw, chart: embeddedStream('Workbook', chart), wrapped });
  assert.equal(metadata.artifacts.embeddedDocuments, undefined);
  assert.doesNotMatch(metadata.warnings.join('\n'), /MATH_OBJECT_NOT_DECODED/);
  assert.equal(audit.oleObjects.filter(entry => entry.math?.status === 'xml-fragment').length, 3);
  assert.equal(document.texts.filter(item => item.text === '$x$' && item.xmlFragment.sha256 === digest(raw)).length, 2);
  assert.deepEqual(document.texts.find(item => item.xmlFragment?.sha256 === digest(inner)).xmlFragment.container,
    { wrapper: 'ole10native', packageSha256: digest(wrapped), packageBytes: wrapped.length });
  assert.match(view, /\[embedded Excel chart/);
  assert.equal(document.pictures.length, 2);
});

test('PPTX projects XLSX chartsheet values at the embedded object from the linked standard chart cache', async t => {
  const valid = chartWorkbook(), unbound = chartWorkbook({ chartRelationship: 'image' }), uncached = chartWorkbook({ includeCache: false });
  const { metadata, view, document, payload } = await parse(t,
    frame(2, object('valid', 'Excel.Chart.8', { saved: true })) + frame(3, object('unbound', 'Excel.Chart.8', { saved: true }))
    + frame(4, object('uncached', 'Excel.Chart.8')),
    ['valid', 'unbound', 'uncached'].map(id => oleRelation(id)), { valid: valid.bytes, unbound: unbound.bytes, uncached: uncached.bytes });
  assert.equal(document.tables[0].chart.title, 'Quarterly revenue');
  assert.deepEqual(document.tables[0].chart.chartTypes, ['bar']);
  assert.match(view, /\[Table #\/tables\/0\]\n\[Figure #\/pictures\/0\]\n\[embedded XLSX document\]/);
  assert.equal(document.tables.length, 1);
  const table = document.tables[0];
  assert.deepEqual(table.data.table_cells.map(cell => cell.text), ['', 'Revenue', 'Q1', '5', 'Q2', '8']);
  assert.equal(table.relatedPart, 'deck/embeddings/valid.bin!/xl/charts/chart1.xml');
  assert.equal(table.xmlFragment.chartSheet, valid.sheet);
  assert.equal(table.xmlFragment.sha256, digest(valid.chart));
  const entries = parseEmbeddedOfficeManifest(await payload(metadata.artifacts.embeddedDocuments));
  assert.equal(entries.length, 3);
  assert.deepEqual(await payload(entries[0].file), valid.bytes);
  assert.ok(metadata.warnings.some(warning => warning.includes('unavailable chartsheet sources: 1')));
  assert.ok(metadata.warnings.some(warning => warning.includes('deck/embeddings/uncached.bin!/xl/charts/chart1.xml')
    && warning.includes('chart cache has no readable values')));
});

test('PPTX retains previews and equations when nested Office reading reaches the depth limit', async t => {
  const { metadata, view } = await parse(t,
    frame(2, object('child', 'Package', { saved: true })) + frame(3, object('m', 'Equation.DSMT4')),
    [oleRelation('child'), oleRelation('m')], { child: docx(''), m: mtef('n') }, MAX_EMBEDDED_OFFICE_DEPTH);
  assert.equal(metadata.artifacts.embeddedDocuments, undefined);
  assert.match(view, /\[Figure [^\n]+\]\n\$n\$/);
  assert.doesNotMatch(view, /\[embedded DOCX document\]/);
});

test('PPTX preserves partial formula diagnostics and leaves linked, mislabeled and icon content visual', async t => {
  const active = object('partial', 'Equation.DSMT4', { saved: true });
  const external = [ ...oleRelation('external', 'https://invalid.example/equation.bin'), true ];
  const { metadata, view, document, audit } = await parse(t, frame(2, active)
    + frame(3, object('external', 'Equation.3', { saved: true })) + frame(4, object('icon', 'Equation.3', { icon: true, saved: true }))
    + frame(5, object('foreign', 'Visio.Drawing.11', { saved: true })) + frame(6, object('link', 'Equation.3', { link: true, saved: true }))
    + frame(7, object('broken', 'Equation.DSMT4')) + frame(8, object('wrong-kind', 'Equation.3', { saved: true }))
    + frame(9, object('unknown', '', { saved: true })), [oleRelation('partial'), external, oleRelation('icon'), oleRelation('foreign'),
    oleRelation('link'), oleRelation('broken'), ['wrong-kind', `${R}/package`, '../embeddings/wrong-kind.bin'], oleRelation('unknown')],
    { partial: mtef('p', true), icon: mtef('i'), foreign: mtef('v'), link: mtef('l'),
      broken: Buffer.from('invalid CFB'), 'wrong-kind': mtef('w'), unknown: embeddedStream('Unknown', Buffer.alloc(4096)) });

  assert.match(view, /^\[Slide 1\]\nBefore\n\$p\\text\{\[unreadable part\]\}\$\n\[EquationPreview #\/pictures\/0\]/m);
  assert.match(view, /\[equation object not decoded\]/);
  assert.equal(document.texts.filter(item => item.text.startsWith('$')).length, 1);
  assert.equal(document.pictures.length, 7);
  const byShape = id => audit.oleObjects.find(entry => entry.shapeId === id);
  assert.equal(byShape('2').math.status, 'partial');
  assert.equal(byShape('2').math.decoder.diagnostics[0].streamOffset > 28, true);
  assert.equal(byShape('3').math.reason, 'external-relationship');
  assert.equal(byShape('3').math.objectSha256, undefined);
  assert.equal(byShape('4').displayMode, 'icon');
  assert.equal(byShape('4').math, undefined);
  assert.equal(byShape('5').math, undefined);
  assert.equal(byShape('6').displayMode, 'link');
  assert.equal(byShape('6').math, undefined);
  assert.equal(byShape('7').math.decoder.code, 'MTEF_DECODE_FAILED');
  assert.equal(byShape('8').math.reason, 'missing-ole-relationship');
  assert.equal(byShape('9').math.status, 'unrecognized');
  const alert = extractionAlert(metadata.warnings.find(value => value.startsWith('MATH_OBJECT_PARTIAL:')));
  assert.deepEqual(alert.unit, { kind: 'slide', index: 1 });
  assert.equal(alert.impact, 'degraded');
});

test('PPTX empty-source MathType OLE equations do not emit MATH_OBJECT_NOT_DECODED', async t => {
  const emptyMtef = Buffer.from([3, 1, 1, 3, 1, 10, 0]);
  const hdr = Buffer.alloc(28);
  hdr.writeUInt16LE(28, 0);
  hdr.writeUInt32LE(emptyMtef.length, 8);
  const emptyOle = embeddedStream('Equation Native', Buffer.concat([hdr, emptyMtef]));
  const { metadata, view, audit } = await parse(t,
    frame(2, object('emptyEq', 'Equation.3')),
    [oleRelation('emptyEq')],
    { emptyEq: emptyOle });
  assert.doesNotMatch(metadata.warnings.join('\n'), /MATH_OBJECT_NOT_DECODED/);
  assert.doesNotMatch(view, /\[equation object not decoded\]/);
  const entry = audit.oleObjects.find(item => item.shapeId === '2');
  assert.equal(entry.disposition, 'empty-equation');
  assert.equal(entry.math.status, 'empty');
});

test('PPT MS-ODRAW group ChildAnchor affine mapping, 16-byte ClientAnchor, and LibreOffice rounding match deterministically', async () => {
  const atom = (flags, kind, payload) => {
    const header = Buffer.alloc(8);
    header.writeUInt16LE(flags, 0);
    header.writeUInt16LE(kind, 2);
    header.writeUInt32LE(payload.length, 4);
    return Buffer.concat([header, payload]);
  };
  const fsp = (id, flags) => {
    const body = Buffer.alloc(8);
    body.writeUInt32LE(id, 0);
    body.writeUInt32LE(flags, 4);
    return atom(2, 0xf00a, body);
  };
  const fspgr = (l, t, r, b) => {
    const body = Buffer.alloc(16);
    body.writeInt32LE(l, 0); body.writeInt32LE(t, 4); body.writeInt32LE(r, 8); body.writeInt32LE(b, 12);
    return atom(1, 0xf009, body);
  };
  const client8 = (t, l, r, b) => {
    const body = Buffer.alloc(8);
    body.writeInt16LE(t, 0); body.writeInt16LE(l, 2); body.writeInt16LE(r, 4); body.writeInt16LE(b, 6);
    return atom(0, 0xf010, body);
  };
  const client16 = (t, l, r, b) => {
    const body = Buffer.alloc(16);
    body.writeInt32LE(t, 0); body.writeInt32LE(l, 4); body.writeInt32LE(r, 8); body.writeInt32LE(b, 12);
    return atom(0, 0xf010, body);
  };
  const childAnchor = (l, t, r, b) => {
    const body = Buffer.alloc(16);
    body.writeInt32LE(l, 0); body.writeInt32LE(t, 4); body.writeInt32LE(r, 8); body.writeInt32LE(b, 12);
    return atom(0, 0xf00f, body);
  };
  const groupHeader = atom(0xf, 0xf004, Buffer.concat([fspgr(100, 200, 300, 600), fsp(2000, 0x201), client8(1000, 500, 1500, 3000)]));
  const childShape = atom(0xf, 0xf004, Buffer.concat([fsp(2001, 0xa12), childAnchor(150, 300, 250, 500)]));
  const nestedGroup = atom(0xf, 0xf003, Buffer.concat([groupHeader, childShape]));
  const largeTopShape = atom(0xf, 0xf004, Buffer.concat([fsp(2002, 0xa10), client16(384, 288, 5184, 1104)]));
  const patriarch = atom(0xf, 0xf004, fsp(1024, 0x005));
  const rootGroup = atom(0xf, 0xf003, Buffer.concat([patriarch, nestedGroup, largeTopShape]));
  const drawing = atom(0xf, 0xf002, rootGroup);
  const stream = { read: (offset, length) => drawing.subarray(offset, offset + length) };
  const children = function* (parent) {
    for (let offset = parent.body; offset < parent.end;) {
      const flags = drawing.readUInt16LE(offset);
      const kind = drawing.readUInt16LE(offset + 2);
      const len = drawing.readUInt32LE(offset + 4);
      const body = offset + 8;
      const end = body + len;
      yield { flags, kind, body, end };
      offset = end;
    }
  };
  const rootRecord = { flags: 0xf, kind: 0xf002, body: 8, end: drawing.length };
  const resolved = [];
  for (const { shape, transform } of pptDrawingShapeEntries(stream, rootRecord, children, () => {})) {
    const fspRec = [...children(shape)].find(r => r.kind === 0xf00a);
    const id = drawing.readUInt32LE(fspRec.body), flags = drawing.readUInt32LE(fspRec.body + 4);
    const anchor = pptSmallShapeAnchor(stream, shape, children, flags, transform);
    if (anchor) resolved.push([id, anchor.bounds]);
  }
  assert.deepEqual(resolved, [
    [2001, [750, 1500, 1250, 2500]],
    [2002, [288, 384, 5184, 1104]],
  ]);
  assert.equal(samePptAnchor([288, 384, 5184, 1104], [457200, 609120, 8229600, 1752120]), true);

  const xmlText = `<p:sld xmlns:p="${P}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree>`
    + `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>`
    + `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="10" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>`
    + `<p:grpSpPr><a:xfrm><a:off x="1000000" y="2000000"/><a:ext cx="6000000" cy="1000000"/><a:chOff x="0" y="0"/><a:chExt cx="6000000" cy="1000000"/></a:xfrm></p:grpSpPr>`
    + `<p:sp><p:nvSpPr><p:cNvPr id="11" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>`
    + `<p:spPr><a:xfrm><a:off x="99440" y="925720"/><a:ext cx="5000000" cy="581400"/></a:xfrm></p:spPr>`
    + `<p:txBody><a:bodyPr/><a:p><a:r><a:t>的一组观察值（Observation or data）,</a:t></a:r></a:p></p:txBody></p:sp>`
    + `</p:grpSp></p:spTree></p:cSld></p:sld>`;
  const failures = { corrupt: m => { throw new Error(m); }, tooLarge: m => { throw new Error(m); } };
  const rootXml = await readXmlTree((async function* () { yield Buffer.from(xmlText); })(), new XmlBudget(failures, 1000, 32, 10000));
  const paired = matchOriginalPptSlide(rootXml, {
    order: 3, slideId: 262, persistId: 206, hidden: false, record: { offset: 0, bytes: 10 },
    bodies: [{
      text: '的一组观察值（Observation or data）,', textType: 0, storage: 'TextCharsAtom', record: { offset: 10, bytes: 20 },
      shape: { id: 11, record: { offset: 0, bytes: 10 }, anchor: { bounds: [1056, 1843, 5489, 2208], record: { offset: 0, bytes: 8 } } },
    }],
  });
  assert.equal(paired?.normalizedShapeId, 11);
});
