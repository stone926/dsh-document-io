import assert from 'node:assert/strict';
import { mkdtemp, readdir, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { crc32, deflateSync } from 'node:zlib';
import { strToU8, unzipSync, zipSync } from 'fflate';
import { DEFAULTS } from '../dist/document-service.js';
import { inspectOfficeImageInput } from '../dist/office/office-image-inspection.js';
import { parsePresentation } from '../dist/pptx/pptx-parser.js';
import { withRecoveryMode } from '../dist/recovery-policy.js';
import { validateResult } from '../dist/validate-result.js';
import { readXmlTree, XmlBudget } from '../dist/word/word-xml.js';
import { fontWithCmap } from './word-embedded-font-fixture.js';

const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const D = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
const CX = 'http://schemas.microsoft.com/office/drawing/2014/chartex';
const XMLNS = `xmlns:p="${P}" xmlns:r="${R}" xmlns:a="${A}" xmlns:c="${C}" xmlns:d="${D}" xmlns:cx="${CX}"`;
const relationships = (...entries) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${entries.map(([id, kind, target]) =>
    `<Relationship Id="${id}" Type="${R}/${kind}" Target="${target}"/>`).join('')}</Relationships>`;
const paragraph = text => `<a:p><a:r><a:t>${text}</a:t></a:r></a:p>`;
const frame = (x, y, cx, cy) => `<a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/>`;
const textShape = (id, paragraphs, bounds, placeholder, index) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Text ${id}"/><p:cNvSpPr/><p:nvPr>${placeholder
    ? `<p:ph type="${placeholder}"${index === undefined ? '' : ` idx="${index}"`}/>` : ''}</p:nvPr></p:nvSpPr>
    <p:spPr>${bounds ? `<a:xfrm>${frame(...bounds)}</a:xfrm>` : ''}</p:spPr><p:txBody>${paragraphs}</p:txBody></p:sp>`;
const shape = (id, text, bounds, placeholder) => textShape(id, paragraph(text), bounds, placeholder);
const graphic = (id, y, payload) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Drawing ${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
    <p:xfrm>${frame(100000, y, 500000, 100000)}</p:xfrm><a:graphic><a:graphicData>${payload}</a:graphicData></a:graphic></p:graphicFrame>`;
const shapeTree = content => `<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${content}</p:spTree></p:cSld>`;
const slide = (content, hidden = false) => `<p:sld ${XMLNS}${hidden ? ' show="false"' : ''}>${shapeTree(content)}</p:sld>`;
const longText = '🚀'.repeat(90);

function slideFixture({ poison = false, selectedContent = '', presentationDefaults = '', extraRelationships = [], extraParts = {} } = {}) {
  const presentation = `<p:presentation ${XMLNS} firstSlideNum="12">
    <p:sldIdLst><p:sldId id="256" r:id="last-looking"/><p:sldId id="257" r:id="first-looking"/><p:sldId id="258" r:id="other"/></p:sldIdLst>
    <p:sldSz cx="9144000" cy="6858000"/>${presentationDefaults}</p:presentation>`;
  const chart = `<c:chartSpace ${XMLNS}><c:chart><c:title><c:tx><c:rich>${paragraph('Quarterly results')}</c:rich></c:tx></c:title><c:plotArea><c:barChart>
    <c:ser><c:tx><c:v>Revenue</c:v></c:tx><c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt></c:strLit></c:cat>
      <c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>1.250</c:v></c:pt><c:pt idx="1"><c:v>41</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
  const diagram = `<d:dataModel ${XMLNS}><d:ptLst><d:pt modelId="root" type="doc"/><d:pt modelId="last"><d:t>${paragraph('Child level')}</d:t></d:pt>
    <d:pt modelId="first"><d:t>${paragraph('Parent level')}</d:t></d:pt></d:ptLst><d:cxnLst>
    <d:cxn srcId="root" destId="first" srcOrd="0"/><d:cxn srcId="first" destId="last" srcOrd="0"/></d:cxnLst></d:dataModel>`;
  const files = {
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="xml" ContentType="application/xml"/><Override PartName="/deck/source.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/></Types>`,
    '_rels/.rels': relationships(['deck', 'officeDocument', './deck/source.xml']),
    'deck/source.xml': presentation,
    'deck/_rels/source.xml.rels': relationships(['first-looking', 'slide', 'slides/First.xml'], ['other', 'slide', 'slides/skipped.xml'],
      ['last-looking', 'slide', 'slides/Last.xml'], ['authors', 'commentAuthors', 'comments/authors.xml']),
    'deck/slides/Last.xml': slide(shape(2, 'First source slide', [100000, 100000, 400000, 100000]) + shape(3, '[Slide 99]', [100000, 400000, 400000, 100000])),
    'deck/slides/First.xml': slide(shape(9, 'Geometric lower', [100000, 1100000, 400000, 100000])
      + shape(3, 'Hidden title', null, 'title') + graphic(4, 300000, '<c:chart r:id="chart"/>')
      + graphic(5, 600000, '<d:relIds r:dm="diagram"/>') + shape(6, longText, [100000, 900000, 500000, 100000]) + selectedContent, true),
    'deck/slides/skipped.xml': poison ? '<!DOCTYPE p:sld [<!ENTITY x "not readable">]>' + slide('') : slide(''),
    'deck/slides/_rels/First.xml.rels': relationships(['layout', 'slideLayout', '../layout.xml'], ['notes', 'notesSlide', '../notes.xml'],
      ['comments', 'comments', '../comments/page.xml'], ['chart', 'chart', '../chart.xml'], ['diagram', 'diagramData', '../diagram.xml'],
      ...extraRelationships),
    'deck/layout.xml': `<p:sldLayout ${XMLNS}>${shapeTree(shape(2, 'Inherited prompt', [100, 200, 100000, 300000], 'title'))}</p:sldLayout>`,
    'deck/notes.xml': `<p:notes ${XMLNS}>${shapeTree(shape(2, 'Speaker text', null, 'body') + shape(3, 'Not a note', null, 'sldImg'))}</p:notes>`,
    'deck/comments/authors.xml': `<p:cmAuthorLst ${XMLNS}><p:cmAuthor id="7" name="Editor"/></p:cmAuthorLst>`,
    'deck/comments/page.xml': `<p:cmLst ${XMLNS}><p:cm authorId="7" dt="2025-01-04T06:15:00Z"><p:text>Comment text</p:text></p:cm></p:cmLst>`,
    'deck/chart.xml': chart, 'deck/diagram.xml': diagram, ...extraParts,
  };
  return Buffer.from(zipSync(Object.fromEntries(Object.entries(files).map(([path, value]) => [path,
    typeof value === 'string' ? strToU8(value) : value]))));
}

function paragraphPreviewPng(bands) {
  const chunk = (type, data) => {
    const bytes = Buffer.alloc(data.length + 12);
    bytes.writeUInt32BE(data.length);
    bytes.write(type, 4);
    data.copy(bytes, 8);
    bytes.writeUInt32BE(crc32(bytes.subarray(4, -4)), bytes.length - 4);
    return bytes;
  };
  const width = 20, height = 20;
  const header = Buffer.alloc(13);
  header.writeUInt32BE(width);
  header.writeUInt32BE(height, 4);
  header.set([8, 6], 8);
  const stride = 1 + 4 * width, pixels = Buffer.alloc(stride * height);
  for (let row = 0; row < height; row++) {
    const ink = bands.some(([top, bottom]) => row >= top && row < bottom);
    if (ink) for (let x = 2; x < 18; x++) pixels[row * stride + (x + 1) * 4] = 255;
  }
  return Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk('IHDR', header),
    chunk('IDAT', deflateSync(pixels)), chunk('IEND', Buffer.alloc(0))]);
}

async function workspace(t, bytes) {
  const dir = await mkdtemp(join(tmpdir(), 'docio-pptx-native-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const source = join(dir, 'deck.pptx');
  await writeFile(source, bytes);
  return { dir, source };
}

async function parse(source, output, config, selection) {
  const metadata = await parsePresentation(source, output, config, 'pptx-test', selection);
  const files = Object.fromEntries(await Promise.all(Object.values(metadata.artifacts).map(async part =>
    [part, await readFile(join(output, part))])));
  validateResult('parse', metadata, files, config, 'pptx');
  return { metadata, files, view: files['view.txt'].toString(),
    document: JSON.parse(files['document.json']), index: JSON.parse(files['line-index.json']) };
}

test('PowerPoint joins split highlight runs without swallowing adjacent answers or interpreting literal tags', async t => {
  const marked = text => `<a:r><a:rPr><a:highlight><a:srgbClr val="FFFF00"/></a:highlight></a:rPr><a:t>${text}</a:t></a:r>`;
  const rows = '<a:p>' + marked('B. ') + marked('text') + '<a:r><a:t> C. next</a:t></a:r></a:p>'
    + paragraph('&lt;mark&gt;literal&lt;/mark&gt;');
  const { dir, source } = await workspace(t, slideFixture({ selectedContent: textShape(31, rows, [1000, 2000, 900000, 350000]) }));
  const { view, document } = await parse(source, join(dir, 'marked'), DEFAULTS, { start: 2 });
  assert.match(view, /<mark>B\. text<\/mark> C\. next/u);
  assert.match(view, /&lt;mark&gt;literal&lt;\/mark&gt;/u);
  const sourceText = document.texts.find(t => t.highlights);
  assert.equal(sourceText.text, 'B. text C. next');
  assert.deepEqual(sourceText.highlights, [{ start: 0, end: 7, rgb: '#FFFF00' }]);
});

test('PowerPoint marks a distinct whole paragraph and escapes authored colors separately from slide metadata', async t => {
  const blue = text => `<a:r><a:rPr><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:rPr><a:t>${text}</a:t></a:r>`;
  const rows = paragraph('[blue] literal') + paragraph('B. two') + '<a:p>' + blue('C. ') + blue('three') + '</a:p>'
    + '<a:p>' + blue('D.') + '<a:r><a:t> four</a:t></a:r></a:p>';
  const { dir, source } = await workspace(t, slideFixture({ selectedContent: textShape(31, rows, [5000, 25000, 860000, 300000]) }));
  const { view } = await parse(source, join(dir, 'colored'), DEFAULTS, { start: 2 });
  assert.match(view, /\\\[blue\] literal/u);
  assert.match(view, /\[blue\] C\. three/u);
  assert.doesNotMatch(view, /\[blue\] D\./u);
});

test('PPTX orders blank-separated placeholder paragraphs around sibling tables with matching fallback evidence', async t => {
  const mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
  const first = 'First heading', second = 'Second heading';
  const contents = textShape(30, `${paragraph(first)}<a:p/>${paragraph(second)}`, null, 'obj', 5);
  const placeholder = textShape(30, '<a:p/>', null, 'obj', 5);
  const fill = rect => `<a:blipFill><a:blip r:embed="preview"/><a:stretch><a:fillRect ${rect}/></a:stretch></a:blipFill>`;
  const table = (id, y, text) => graphic(id, y, `<a:tbl><a:tblGrid><a:gridCol w="500000"/></a:tblGrid>
    <a:tr h="100000"><a:tc><a:txBody>${paragraph(text)}</a:txBody></a:tc></a:tr></a:tbl>`);
  const cases = [
    { name: 'aligned', interleave: true },
    { name: 'unlocked', unlocked: true },
    { name: 'ambiguous', bands: [[1, 3], [8, 10], [14, 16]] },
    { name: 'substantial stretch', rect: 't="15000"' },
    { name: 'no sibling in the gap', y: 1_400_000 },
  ];
  for (const { name, interleave, unlocked, rect = 't="-4" b="5"', bands = [[1, 3], [14, 16]], y = 1_550_000 } of cases) await t.test(name, async t => {
    const fallback = placeholder.replace('<p:spPr></p:spPr>', `<p:spPr>${fill(rect)}</p:spPr>`)
      .replace('<p:cNvSpPr/>', unlocked ? '<p:cNvSpPr/>' : '<p:cNvSpPr><a:spLocks noMove="1" noResize="1" noTextEdit="1"/></p:cNvSpPr>');
    const selectedContent = `<mc:AlternateContent xmlns:mc="${mc}"><mc:Choice Requires="a">${contents}</mc:Choice>
      <mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>` + table(31, 1_900_000, 'Second table') + table(32, y, 'First table');
    const layout = textShape(33, '<a:p/>', null, 'obj', 5);
    const master = textShape(34, '<a:p/>', [100_000, 1_350_000, 600_000, 600_000], 'body', 5);
    const bytes = slideFixture({ selectedContent, extraRelationships: [['preview', 'image', '../image.png']], extraParts: {
      'deck/layout.xml': `<p:sldLayout ${XMLNS}>${shapeTree(layout)}</p:sldLayout>`,
      'deck/_rels/layout.xml.rels': relationships(['master', 'slideMaster', 'master.xml']),
      'deck/master.xml': `<p:sldMaster ${XMLNS}>${shapeTree(master)}</p:sldMaster>`,
      'deck/image.png': paragraphPreviewPng(bands),
    } });
    const { dir, source } = await workspace(t, bytes);
    const { view, document } = await parse(source, join(dir, 'positioned'), DEFAULTS, { start: 2 });
    const tableIndices = Object.fromEntries(document.tables.filter(table => table.data.num_rows === 1)
      .map(table => [table.data.table_cells[0].text, `[Table ${table.self_ref}]`]));
    const between = tableIndices['First table'];
    const sequence = [first, second, between, tableIndices['Second table']].map(text => view.indexOf(text));
    assert.ok(sequence.every(index => index >= 0));
    assert.ok(interleave ? sequence[0] < sequence[2] && sequence[2] < sequence[1] && sequence[1] < sequence[3]
      : sequence[1] > sequence[0] && !view.slice(sequence[0], sequence[1]).includes(between));
    const paragraphs = document.texts.filter(item => item.sourceObject?.includes('#shape-30/paragraph-'));
    assert.deepEqual(paragraphs.map(item => item.sourceObject.split('/').at(-1)), ['paragraph-1', 'paragraph-3']);
    assert.deepEqual(paragraphs.map(item => item.prov[0].readingPosition?.rows), interleave ? bands : [undefined, undefined]);
    assert.ok(paragraphs.every(item => item.prov[0].bbox.t === 1_350_000));
    assert.deepEqual(document.pictures, []);
  });
});

test('selected PPTX slide preserves source numbering and follows only its related structural parts', async t => {
  const { dir, source } = await workspace(t, slideFixture({ poison: true })), out = join(dir, 'selected');
  const { metadata, document, index, view } = await parse(source, out, { ...DEFAULTS, readMaxLineLength: 64 }, { start: 2 });
  assert.equal(metadata.page, 2);
  assert.equal(metadata.pageCount, 3);
  assert.deepEqual(metadata.hiddenSlides, [2]);
  assert.deepEqual(Object.keys(document.pages), ['2']);
  assert.equal(document.pages['2'].sourcePart, 'deck/slides/First.xml');
  assert.equal(document.pages['2'].hidden, true);
  assert.deepEqual(document.pages['2'].size, { width: 9144000, height: 6858000 });
  assert.match(view, /^\[Slide 2\]\n# Hidden title\n\[Table #\/tables\/0\]/);
  assert.equal(document.tables[0].chart.title, 'Quarterly results');
  assert.deepEqual(document.tables[0].chart.chartTypes, ['bar']);
  assert.match(view, /\[diagram\]\n- Parent level\n  - Child level/);
  assert.match(view, /Geometric lower\n\[notes\] Speaker text\n\[comment\] Editor: Comment text/);
  assert.doesNotMatch(view, /Not a note|First source slide|Inherited prompt/);
  assert.equal(view.match(/🚀/gu).length, 90);
  assert.ok(view.split('\n').every(line => line.length <= 64 && Buffer.from(line).toString() === line));
  assert.equal(index.blocks.find(block => block.label === 'title').locations[0].bbox.l, 100);
  assert.ok(index.blocks.every(block => block.locations.every(location => location.page === 2)));
  const table = document.tables[0];
  assert.equal(table.sourceOrdinal, 1);
  assert.equal(table.sourceObject, 'deck/slides/First.xml#shape-4/chart');
  assert.equal(table.relatedPart, 'deck/chart.xml');
  assert.deepEqual(table.data.table_cells.map(cell => cell.text), ['', 'Revenue', 'Q1', '1.250', 'Q2', '41']);
  assert.equal(document.texts.find(item => item.text === 'Child level').sourceObject, 'deck/diagram.xml#point-2');
  assert.equal(document.texts.find(item => item.label === 'comment').created, '2025-01-04T06:15:00Z');
  assert.deepEqual((await readdir(out)).sort(), ['document.json', 'line-index.json', 'view.txt']);
  await assert.rejects(parse(source, join(dir, 'all'), DEFAULTS), { code: 'DOCUMENT_CORRUPT' });
});

test('PPTX source order and slide limit are shared with image inspection', async t => {
  const bytes = slideFixture();
  const { dir, source } = await workspace(t, bytes);
  const config = { ...DEFAULTS, maxDocumentPages: 2 };
  const { metadata, document, view } = await parse(source, join(dir, 'limited'), config);
  assert.equal(metadata.liveSlideCount, 3);
  assert.equal(metadata.truncatedSlideCount, 1);
  assert.equal(metadata.pageMapping, 'truncated');
  assert.equal(document.pages['1'].sourcePart, 'deck/slides/Last.xml');
  assert.match(view, /^\[Slide 1\]\nFirst source slide\n\\\[Slide 99\]\n\[Slide 2\]/);
  await assert.rejects(parse(source, join(dir, 'out-of-range'), config, { start: 3 }), { code: 'DOCUMENT_PAGE_OUT_OF_RANGE' });
  await assert.rejects(parse(source, join(dir, 'view-limit'), { ...config, maxArtifactBytes: 20 }), { code: 'DOCUMENT_TOO_LARGE' });
  const inspected = await inspectOfficeImageInput(bytes, 'pptx', config, false, true);
  assert.equal(inspected.metadata.pageCount, 3);
  assert.deepEqual(inspected.metadata.hiddenSlides, [2]);
  const revealed = await inspectOfficeImageInput(inspected.prepared, 'pptx', config, false);
  assert.deepEqual(revealed.metadata.hiddenSlides, []);
});

test('live PPTX frames project exact inline and related chart, table and math XML roots', async t => {
  const chart = `<c:chartSpace ${XMLNS}><c:chart><c:title><c:tx><c:rich>${paragraph('Local cache')}</c:rich></c:tx></c:title>
    <c:plotArea><c:barChart><c:ser><c:tx><c:v>Costs</c:v></c:tx>
    <c:cat><c:strLit><c:ptCount val="1"/><c:pt idx="0"><c:v>March</c:v></c:pt></c:strLit></c:cat>
    <c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>21.50</c:v></c:pt></c:numLit></c:val>
    </c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
  const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const math = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
  const xmlFrame = (id, namespace, payload) => graphic(id, id * 100000, payload)
    .replace('<a:graphicData>', `<a:graphicData uri="${namespace}">`);
  const embedded = id => `<p:oleObj progId="Excel.Chart.8" r:id="${id}"><p:embed/></p:oleObj>`;
  const inlineWord = xmlFrame(33, word, `<w:tbl xmlns:w="${word}"><w:tblGrid><w:gridCol w:w="500"/></w:tblGrid>
    <w:tr><w:tc><w:p><w:r><w:t>Inline Word cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`);
  const selectedContent = graphic(30, 1300000, embedded('raw-chart'))
    + xmlFrame(31, C, chart)
    + graphic(32, 1500000, `<a:tbl><a:tblGrid><a:gridCol w="500000"/></a:tblGrid>
      <a:tr h="100000"><a:tc><a:txBody>${paragraph('Native cell')}</a:txBody></a:tc></a:tr></a:tbl>`)
    + `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="a">${inlineWord}</mc:Choice></mc:AlternateContent>`
    + xmlFrame(34, math, `<m:oMath xmlns:m="${math}"><m:r><m:t>f+1</m:t></m:r></m:oMath>`)
    + xmlFrame(35, 'urn:wrong-declared-type', chart)
    + graphic(36, 3600000, embedded('wrong-kind'))
    + graphic(37, 3700000, embedded('invalid'));
  const bytes = slideFixture({ selectedContent, extraRelationships: [
    ['raw-chart', 'oleObject', '../cache.bin'], ['wrong-kind', 'image', '../cache.bin'], ['invalid', 'oleObject', '../invalid.xml'],
  ], extraParts: { 'deck/cache.bin': chart, 'deck/invalid.xml': `<!DOCTYPE c:chartSpace>${chart}` } });
  const { dir, source } = await workspace(t, bytes);
  const { metadata, document, view } = await parse(source, join(dir, 'fragments'), DEFAULTS, { start: 2 });
  assert.equal(document.tables[0].chart.title, 'Quarterly results');
  assert.deepEqual(document.tables[0].chart.chartTypes, ['bar']);
  assert.equal(document.tables.length, 5);
  const [nativeChart, related, inline, nativeTable, wordTable] = document.tables;
  assert.equal(nativeChart.relatedPart, 'deck/chart.xml');
  assert.equal(nativeChart.xmlFragment, undefined);
  assert.match(related.sourceObject, /#shape-30\/chart$/u);
  assert.equal(related.relatedPart, 'deck/cache.bin');
  assert.deepEqual(related.xmlFragment, { part: 'deck/cache.bin', relationshipId: 'raw-chart', nodePath: [], sha256: related.xmlFragment.sha256 });
  assert.match(related.xmlFragment.sha256, /^[a-f0-9]{64}$/u);
  assert.match(inline.sourceObject, /#shape-31\/chart$/u);
  assert.ok(inline.xmlFragment.nodePath.length > 0);
  assert.deepEqual(related.data.table_cells.map(cell => cell.text), ['', 'Costs', 'March', '21.50']);
  assert.deepEqual(inline.data.table_cells.map(cell => cell.text), ['', 'Costs', 'March', '21.50']);
  assert.deepEqual(nativeTable.data.table_cells.map(cell => cell.text), ['Native cell']);
  assert.deepEqual(wordTable.data.table_cells.map(cell => cell.text), ['Inline Word cell']);
  assert.deepEqual(wordTable.xmlFragment.nodePath, wordTable.embeddedWord.sourceObject.split('#node-')[1].split('.').map(Number));
  async function* originalBytes() { yield unzipSync(bytes)['deck/slides/First.xml']; }
  const fail = message => { throw new Error(message); };
  const original = await readXmlTree(originalBytes(), new XmlBudget({ corrupt: fail, tooLarge: fail }, 50_000, 100, 50_000));
  const atPath = path => path.reduce((parent, index) => parent.children[index], original);
  assert.equal(atPath(wordTable.xmlFragment.nodePath).local, 'tbl');
  const cellPath = wordTable.data.table_cells[0].sourceObject.split('#node-')[1].split('.').map(Number);
  assert.equal(atPath(cellPath).local, 'tc');
  assert.match(view, /\$f\+1\$/u);
  assert.equal(document.texts.find(item => item.text === '$f+1$').xmlFragment.part, 'deck/slides/First.xml');
  assert.equal(document.texts.filter(item => item.text.startsWith('[embedded Excel chart')).length, 2);
  assert.ok(metadata.warnings.some(value => value.includes('could not read embedded Excel chart data')));
  assert.equal(metadata.artifacts.embeddedDocuments, undefined);
});

test('PPTX resolves DrawingML symbol fonts through list, layout, master, theme and related text styles', async t => {
  const symbol = '&#xF0AE;', sym = typeface => `<a:sym typeface="${typeface}"/>`;
  const defaults = face => `<a:defRPr>${sym(face)}</a:defRPr>`;
  const level = (number, contents) => `<a:lvl${number}pPr>${contents}</a:lvl${number}pPr>`;
  const list = contents => `<a:lstStyle>${contents}</a:lstStyle>`;
  const run = (text, properties) => `<a:r><a:rPr>${properties}</a:rPr><a:t>${text}</a:t></a:r>`;
  const placeholder = (id, label, idx) => textShape(id, paragraph(label + symbol), null, 'obj', idx);
  const theme = (major, minor) => `<a:fontScheme name="Evidence">
    <a:majorFont><a:latin typeface="${major}"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
    <a:minorFont><a:latin typeface="${minor}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
  </a:fontScheme>`;
  const selectedContent = textShape(20, list(level(1, defaults('Wingdings'))
    + level(2, '<a:buFont typeface="+mj-lt"/><a:buChar char="&#xF0AE;"/>' + defaults('Symbol')))
    + `<a:p><a:pPr lvl="1"/><a:r><a:t>list ${symbol}</a:t></a:r>${run(symbol, sym('Arial'))}</a:p>`)
    + placeholder(21, 'layout ', 4) + placeholder(22, 'master ', 5)
    + textShape(23, paragraph('theme ' + symbol), null, 'title', 8)
    + textShape(24, `<a:p><a:pPr lvl="2"/><a:r><a:t>presentation ${symbol}</a:t></a:r></a:p>`)
    + textShape(25, paragraph(symbol)).replace('<p:txBody>', '<p:style><a:fontRef idx="major"/></p:style><p:txBody>')
    + graphic(26, 800000, '<cx:chart r:id="extended-chart"/>');
  const layout = textShape(30, list(level(1, defaults('Symbol'))), null, 'obj', 4)
    + textShape(31, '<a:p/>', null, 'obj', 5) + textShape(32, '<a:p/>', null, 'title', 8);
  const master = textShape(33, list(level(1, defaults('Wingdings'))), null, 'body', 0);
  const extraParts = {
    'deck/layout.xml': `<p:sldLayout ${XMLNS}>${shapeTree(layout)}</p:sldLayout>`,
    'deck/_rels/layout.xml.rels': relationships(['master', 'slideMaster', 'styles/master.xml'],
      ['color', 'themeOverride', 'styles/color.xml']),
    'deck/styles/master.xml': `<p:sldMaster ${XMLNS}>${shapeTree(master)}<p:txStyles>
      <p:titleStyle>${level(1, defaults('+mj-lt'))}</p:titleStyle>
    </p:txStyles></p:sldMaster>`,
    'deck/styles/_rels/master.xml.rels': relationships(['theme', 'theme', 'used.xml']),
    'deck/styles/used.xml': `<a:theme ${XMLNS}><a:themeElements>${theme('Symbol', 'Arial')}</a:themeElements></a:theme>`,
    'deck/styles/color.xml': `<a:themeOverride ${XMLNS}><a:clrScheme name="Color only"/></a:themeOverride>`,
    'deck/chart.xml': `<c:chartSpace ${XMLNS}><c:chart><c:title>
      <c:tx><c:rich>${paragraph('chart ' + symbol)}</c:rich></c:tx>
      <c:txPr><a:p><a:pPr>${defaults('+mj-lt')}</a:pPr></a:p></c:txPr>
    </c:title></c:chart></c:chartSpace>`,
    'deck/_rels/chart.xml.rels': relationships(['override', 'themeOverride', 'styles/chart-theme.xml']),
    'deck/styles/chart-theme.xml': `<a:themeOverride ${XMLNS}>${theme('Wingdings', 'Arial')}</a:themeOverride>`,
    'deck/extended-chart.xml': `<cx:chartSpace ${XMLNS}><cx:chart><cx:title>
      <cx:tx><cx:rich>${paragraph('extended chart ' + symbol)}</cx:rich></cx:tx>
    </cx:title></cx:chart><cx:txPr><a:p><a:pPr>${defaults('+mj-lt')}</a:pPr></a:p></cx:txPr></cx:chartSpace>`,
    'deck/diagram.xml': `<d:dataModel ${XMLNS}><d:ptLst>
      <d:pt modelId="x"><d:t>${list(`<a:defPPr>${defaults('+mj-lt')}</a:defPPr>`)}${paragraph('diagram ' + symbol)}</d:t></d:pt>
      <d:pt modelId="y"><d:t><a:p>${run('unknown ' + symbol, '<a:ea typeface="Symbol"/>')}</a:p></d:t></d:pt>
    </d:ptLst></d:dataModel>`,
  };
  const presentationDefaults = `<p:defaultTextStyle>${level(3, defaults('Symbol'))}</p:defaultTextStyle>`;
  const extraRelationships = [['extended-chart', 'chartEx', '../extended-chart.xml']];
  const { dir, source } = await workspace(t, slideFixture({ selectedContent, presentationDefaults, extraRelationships, extraParts }));
  const { view, files, document } = await parse(source, join(dir, 'font-output'), DEFAULTS, { start: 2 });
  assert.equal(document.texts.find(text => text.sourceObject === 'deck/slides/First.xml#shape-25/paragraph-1').text, '→');
  for (const reading of ['theme →', '→ list →[unknown symbol]', 'layout →', 'master 🟓', 'presentation →',
    '[chart: chart 🟓; values unavailable]', '[chart: extended chart →; values unavailable]', 'diagram →', 'unknown [unknown symbol]']) assert.ok(view.includes(reading), reading);
  const { mappings, unmapped } = JSON.parse(files['compatibility-audit.json']);
  assert.deepEqual(mappings.filter(item => item.sourceKind !== 'drawingml-bullet').map(({ part, decoded, fontSource }) =>
    [part, decoded, fontSource.scope, fontSource.part, fontSource.themePart]), [
    ['deck/slides/First.xml', '→', 'list-style', 'deck/slides/First.xml', undefined],
    ['deck/slides/First.xml', '→', 'layout-placeholder', 'deck/layout.xml', undefined],
    ['deck/slides/First.xml', '🟓', 'master-placeholder', 'deck/styles/master.xml', undefined],
    ['deck/slides/First.xml', '→', 'master-text-style', 'deck/styles/master.xml', 'deck/styles/used.xml'],
    ['deck/slides/First.xml', '→', 'presentation-default', 'deck/source.xml', undefined],
    ['deck/slides/First.xml', '→', 'shape-style', 'deck/slides/First.xml', 'deck/styles/used.xml'],
    ['deck/chart.xml', '🟓', 'chart-text-style', 'deck/chart.xml', 'deck/styles/chart-theme.xml'],
    ['deck/diagram.xml', '→', 'list-style', 'deck/diagram.xml', 'deck/styles/used.xml'],
    ['deck/extended-chart.xml', '→', 'chart-text-style', 'deck/extended-chart.xml', 'deck/styles/used.xml'],
  ]);
  assert.deepEqual(mappings.filter(item => item.sourceKind === 'drawingml-bullet').map(({ font, decoded }) => [font, decoded]), [['Symbol', '→']]);
  assert.deepEqual(unmapped.map(({ font, marker }) => [font, marker]), [['Arial', '[U+F0AE]'], [null, '[U+F0AE]']]);
});

test('PPTX applies the selected embedded face and reports the unresolved source of structural bullets', async t => {
  const regular = fontWithCmap([[0x34, 1], [0xf034, 1], [0xe100, 2]], ['.notdef', 'four', 'alpha']);
  const bold = fontWithCmap([[0x03b2, 1], [0xf034, 1]]);
  const eot = font => {
    const header = Buffer.alloc(96);
    header.writeUInt32LE(header.length + font.length);
    header.writeUInt32LE(font.length, 4);
    header.writeUInt32LE(0x00010000, 8);
    header.writeUInt16LE(0x504c, 34);
    return Buffer.concat([header, font]);
  };
  const label = (body, attributes = '') =>
    `<a:p><a:r><a:rPr ${attributes}><a:latin typeface="Wingdings"/></a:rPr><a:t>${body}</a:t></a:r></a:p>`;
  const bullet = (face, code, caption, charset = '') =>
    `<a:p><a:pPr><a:buFont typeface="${face}" ${charset}/><a:buChar char="${code}"/></a:pPr><a:r><a:t>${caption}</a:t></a:r></a:p>`;
  const selectedContent = textShape(20, label('Public 4 ⾃ [U+E100]') + label('Regular &#xF034;') + label('Bold &#xF034;', 'b="1"')
    + label('Unknown &#xF034;', 'i="1"') + label('Named &#xE100;')
    + bullet('Wingdings', '4', 'Bound bullet') + bullet('Mystery', 'n', 'Unknown byte bullet', 'charset="2"')
    + bullet('Mystery', '&#xF034;', 'Unknown PUA bullet'));
  const presentationDefaults = `<p:embeddedFontLst><p:embeddedFont><p:font typeface="Wingdings"/><p:regular r:id="regular"/>
    <p:bold r:id="bold"/></p:embeddedFont></p:embeddedFontLst>`;
  const parts = unzipSync(slideFixture({ selectedContent, presentationDefaults }));
  parts['deck/_rels/source.xml.rels'] = strToU8(relationships(['first-looking', 'slide', 'slides/First.xml'], ['other', 'slide', 'slides/skipped.xml'],
    ['last-looking', 'slide', 'slides/Last.xml'], ['regular', 'font', 'regular.fntdata'], ['bold', 'font', 'bold.fntdata']));
  parts['[Content_Types].xml'] = strToU8(Buffer.from(parts['[Content_Types].xml']).toString().replace('</Types>',
    '<Default Extension="fntdata" ContentType="application/x-fontdata"/></Types>'));
  parts['deck/regular.fntdata'] = eot(regular);
  parts['deck/bold.fntdata'] = eot(bold);
  const { dir, source } = await workspace(t, zipSync(parts));
  const [strict, heuristic] = await Promise.all(['strict', 'heuristic'].map(mode =>
    withRecoveryMode(mode, () => parse(source, join(dir, mode), DEFAULTS, { start: 2 }))));
  for (const result of [strict, heuristic]) {
    for (const text of ['Public 4 ⾃ [U+E100]', 'Regular 4', 'Bold β', 'Unknown [unknown symbol]', '4 Bound bullet',
      '- Unknown byte bullet', '- Unknown PUA bullet']) assert.ok(result.view.includes(text), text);
    const audit = JSON.parse(result.files['compatibility-audit.json']);
    assert.deepEqual(audit.unmapped.filter(item => item.sourceKind === 'drawingml-bullet')
      .map(({ sourceBullet, marker }) => [sourceBullet, marker]), [['n', '[U+006E]'], ['\uf034', '[U+F034]']]);
    assert.ok(audit.mappings.some(item => item.fontPart === 'deck/bold.fntdata' && item.fontFace === 'bold'));
  }
  assert.ok(strict.view.includes('Named [unknown symbol]'));
  assert.ok(heuristic.view.includes('Named α'));
  const audit = JSON.parse(heuristic.files['compatibility-audit.json']);
  const name = audit.mappings.find(item => item.recovery.derivation === 'heuristic');
  assert.equal(name.sourceCodepoint, 'U+E100');
  assert.ok(!audit.alerts.some(alert => alert.code === 'SYMBOL_PUA_DECODED' && alert.sourceIds.includes(name.sourceId)));
});

test('PPTX replaces slide-number fields inline without replacing cached dates or ordinary runs', async t => {
  const date = '<a:fld type="datetime2"><a:t>2011年12月3日 星期六</a:t></a:fld>';
  const number = '<a:fld type="slidenum"><a:t>&lt;number&gt;</a:t></a:fld>';
  const mixed = `<a:p>${date}<a:r><a:t>  page  </a:t></a:r>${number}<a:r><a:t> / &lt;number&gt; </a:t></a:r>
    <a:fld type="SLIDENUM"><a:rPr baseline="30000"/></a:fld></a:p>`;
  const selectedContent = textShape(20, mixed) + textShape(21, mixed, null, 'sldNum')
    + textShape(22, `<a:p>${number}</a:p>`) + shape(23, '99', null, 'sldNum');
  const { dir, source } = await workspace(t, slideFixture({ selectedContent }));
  const { document, index, view } = await parse(source, join(dir, 'fields'), DEFAULTS, { start: 2 });
  const expected = '2011年12月3日 星期六  page  13 / <number> <sup>13</sup>';
  assert.ok(view.split('\n').includes(expected));
  assert.ok(view.split('\n').includes(`[slide-number] ${expected}`));
  assert.equal(view.split('\n').filter(line => line === '[slide-number] 13').length, 1);
  const numberBlock = index.blocks.find(block => view.split('\n')[block.startLine - 1] === '[slide-number] 13');
  assert.equal(numberBlock.mergedBlockIds.length, 1);
  assert.equal(numberBlock.locations.length, 2);
  assert.equal(document.texts.filter(row => row.furniture?.role === 'slide-number' && row.text === '13').length, 2);
  const sourceObject = 'deck/slides/First.xml#shape-20/paragraph-1';
  const mixedParagraph = document.texts.find(item => item.sourceObject === sourceObject);
  assert.equal(mixedParagraph.text, expected);
  assert.deepEqual(index.blocks.find(block => block.blockId === mixedParagraph.self_ref).locations, [{ page: 2 }]);
});

test('PPTX folds consecutive identical drawing markers on the same slide while preserving all source block ids and bounds', async t => {
  const unknown = '<a:extLst/>';
  const selectedContent = graphic(30, 1250000, unknown)
    + graphic(31, 1400000, unknown)
    + graphic(32, 1550000, unknown)
    + shape(33, 'Between drawings', [100000, 1750000, 400000, 100000])
    + graphic(34, 1950000, unknown);
  const { dir, source } = await workspace(t, slideFixture({ selectedContent }));
  const { index, view } = await parse(source, join(dir, 'drawings'), DEFAULTS, { start: 2 });
  const lines = view.split('\n');
  assert.ok(lines.includes('[3 drawings]'));
  assert.equal(lines.filter(line => line === '[drawing]').length, 1);
  const folded = index.blocks.find(block => Array.isArray(block.mergedBlockIds));
  assert.ok(folded);
  assert.equal(folded.mergedBlockIds.length, 3);
  assert.equal(folded.locations.length, 3);
  assert.deepEqual(folded.locations.map(location => location.bbox.t), [1250000, 1400000, 1550000]);
});

test('PPTX projects deterministic stCxn/endCxn connector edges without guessing unbound arrows', async t => {
  const connector = (id, startId, endId, lnBody = '') =>
    `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="Conn ${id}"/><p:cNvCxnSpPr>`
    + `${startId ? `<a:stCxn id="${startId}" idx="0"/>` : ''}${endId ? `<a:endCxn id="${endId}" idx="0"/>` : ''}`
    + `</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm>${frame(100000, 1400000, 300000, 50000)}</a:xfrm>`
    + `<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:ln>${lnBody}</a:ln></p:spPr></p:cxnSp>`;
  const selectedContent = shape(40, 'Input Source', [100000, 1250000, 300000, 100000])
    + shape(41, 'Parser Stage', [500000, 1250000, 300000, 100000])
    + shape(42, 'Output IR', [900000, 1250000, 300000, 100000])
    + connector(43, 40, 41, '<a:tailEnd type="triangle"/>')
    + connector(44, 41, 42, '<a:headEnd type="triangle"/><a:tailEnd type="triangle"/>')
    + connector(45, 42, 40, '')
    + connector(46, 0, 0, '<a:tailEnd type="triangle"/>')
    + connector(47, 41, 42, '<a:noFill/>');
  const { dir, source } = await workspace(t, slideFixture({ selectedContent }));
  const { document, view, metadata } = await parse(source, join(dir, 'connections'), DEFAULTS, { start: 2 });
  const lines = view.split('\n');
  assert.ok(!lines.includes('[connections]'));
  assert.ok(lines.includes('```mermaid'));
  assert.ok(lines.includes('  n1["Input Source"] --> n2["Parser Stage"]'));
  assert.ok(lines.includes('  n2 <--> n3["Output IR"]'));
  assert.ok(lines.includes('  n3 --- n1'));
  const { nodes, edges } = document.pages[2].shapeGraph;
  const labels = new Map(nodes.map(node => [node.id, node.text]));
  assert.deepEqual(edges.map(edge => [labels.get(edge.fromShape), edge.relation, labels.get(edge.toShape)]), [
    ['Input Source', '->', 'Parser Stage'],
    ['Parser Stage', '<->', 'Output IR'],
    ['Output IR', '--', 'Input Source'],
  ]);
  assert.ok(metadata.warnings.some(warning => warning.startsWith('PPTX_DIAGRAM_LAYOUT:')));
});

test('diagram borders and fills follow the effective colour map and ignore partial transparency', async () => {
  const { diagramColors } = await import('../dist/pptx/pptx-diagram-colors.js');
  const attr = (name, value) => [name, value];
  const element = (ns, local, attrs, ...children) => ({ ns, local, attrs: attrs.flat(), children });
  const clrMap = name => element(P, 'sldMaster', [], element(P, 'clrMap', [attr('tx2', name)]));
  const override = mapping => element(P, 'sld', [], element(P, 'clrMapOvr', [], mapping));
  const palette = new Map([['dk2', '330066'], ['accent2', 'FFCF01']]);
  const color = (name, ...tints) => element(A, 'solidFill', [], element(A, 'schemeClr', [attr('val', name)], ...tints));
  const drawing = fill => element(P, 'spPr', [], fill, element(A, 'ln', [], color('tx2'),
    element(A, 'prstDash', [attr('val', 'sysDot')])));
  const map = override(element(A, 'overrideClrMapping', [attr('tx2', 'accent2')]));
  const master = clrMap('dk2');
  const paint = diagramColors(palette, map, undefined, master);
  assert.equal(paint(drawing(color('tx2'))).border, 'dotted yellow');
  const inherited = diagramColors(palette, override(element(A, 'masterClrMapping', [])), map, master);
  const shaded = color('tx2', element(A, 'lumMod', [attr('val', '20000')]), element(A, 'lumOff', [attr('val', '80000')]));
  assert.equal(inherited(drawing(shaded)).fill, 'purple');
  assert.equal(paint(drawing(color('tx2', element(A, 'alpha', [attr('val', '0')])))).fill, undefined);
});

test('theme line and fill references follow the effective matrix and individual shape overrides', async t => {
  const ph = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
  const ln = '<a:ln>' + ph + '<a:prstDash val="dash"/><a:tailEnd type="triangle"/></a:ln>';
  const matrix = `<a:fmtScheme name="colours"><a:fillStyleLst>${ph}<a:gradFill/></a:fillStyleLst>
    <a:lnStyleLst>${ln}<a:ln><a:noFill/></a:ln></a:lnStyleLst>
    <a:bgFillStyleLst><a:solidFill><a:srgbClr val="008800"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>`;
  const style = (line, fill) => `<p:style><a:lnRef idx="${line}"><a:schemeClr val="dk2"/></a:lnRef>
    <a:fillRef idx="${fill}"><a:srgbClr val="FF0000"/></a:fillRef></p:style>`;
  const connector = (id, start, end, index, local = '') => `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="wire"/>
    <p:cNvCxnSpPr><a:stCxn id="${start}"/><a:endCxn id="${end}"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>
    <p:spPr><a:xfrm>${frame(100000, 1400000, 300000, 50000)}</a:xfrm><a:prstGeom prst="line"/>
    <a:ln>${local}</a:ln></p:spPr>${style(index, 0)}</p:cxnSp>`;
  const item = (id, fill, local = '') => shape(id, 'Item ' + id, [(id - 40) * 400000, 1250000, 300000, 100000])
    .replace('</p:spPr>', local + '</p:spPr>' + style(1, fill));
  const selectedContent = item(41, 1) + item(42, 2) + item(43, 1001) + item(44, 1, '<a:noFill/><a:ln><a:noFill/></a:ln>')
    + connector(51, 41, 42, 1) + connector(52, 42, 43, 1, '<a:prstDash val="solid"/><a:tailEnd type="none"/>')
    + connector(53, 43, 41, 2) + connector(54, 43, 44, 1, '<a:noFill/>');
  const extraParts = {
    'deck/theme.xml': `<a:theme ${XMLNS}><a:themeElements><a:clrScheme name="original">
       <a:dk2><a:srgbClr val="0000FF"/></a:dk2></a:clrScheme><a:fmtScheme name="empty"/></a:themeElements></a:theme>`,
    'deck/override.xml': `<a:themeOverride ${XMLNS}>${matrix}</a:themeOverride>`,
  };
  const extraRelationships = [['parts', 'theme', '../theme.xml'], ['changes', 'themeOverride', '../override.xml']];
  const { dir, source } = await workspace(t, slideFixture({ selectedContent, extraRelationships, extraParts }));
  const { document } = await parse(source, join(dir, 'theme-graph'), DEFAULTS, { start: 2 });
  const { edges, nodes } = document.pages[2].shapeGraph;
  assert.deepEqual(edges.map(e => [e.relation, e.stroke, e.dash]), [['->', 'blue', 'dash'], ['--', 'blue', 'solid']]);
  assert.deepEqual(nodes.filter(n => n.id >= 41 && n.id <= 44).map(n => [n.fill, n.border]),
    [['red', 'dashed blue'], [undefined, 'dashed blue'], ['green', 'dashed blue'], [undefined, undefined]]);
});

test('PPTX table image cells register embedded blip pictures and expose their slide figure route', async t => {
  const tableXml = `<a:tbl><a:tblGrid><a:gridCol w="2000000"/><a:gridCol w="2000000"/></a:tblGrid>`
    + `<a:tr h="400000"><a:tc><a:txBody><a:bodyPr/>${paragraph('Header')}</a:txBody></a:tc>`
    + `<a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody><a:tcPr><a:blipFill><a:blip r:embed="cellImg"/></a:blipFill></a:tcPr></a:tc></a:tr></a:tbl>`;
  const selectedContent = graphic(50, 1250000, tableXml);
  const pngBytes = paragraphPreviewPng([[4, 16]]);
  const { dir, source } = await workspace(t, slideFixture({
    selectedContent,
    extraRelationships: [['cellImg', 'image', '../media/cell.png']],
    extraParts: { 'deck/media/cell.png': pngBytes },
  }));
  const { document } = await parse(source, join(dir, 'table-img'), DEFAULTS, { start: 2 });
  const tbl = document.tables.find(item => item.sourceObject?.includes('shape-50'));
  assert.ok(tbl);
  const imgCell = tbl.data.table_cells.find(cell => cell.imageSources?.length);
  assert.ok(imgCell);
  assert.equal(typeof imgCell.imageSources[0].picture, 'string');
  assert.ok(document.pictures.some(pic => pic.self_ref === imgCell.imageSources[0].picture));
});

test('shape graph preserves repeated edges past the diagnostic sample, excludes ambiguous IDs and keeps self-loops', async () => {
  const { shapeGraph } = await import('../dist/office/shape-graph.js');
  const { relationLines } = await import('../dist/office/shape-reading.js');
  const nodes = [1, 2, 3, 3].map(id => ({ id, sourceObject: String(id) }));
  const graph = shapeGraph(nodes, Array.from({ length: 68 }, (_, i) => ({
    sourceObject: String(i), start: { id: 1 }, end: { id: i === 67 ? 3 : i === 66 ? 1 : 2 }, head: 'arrow',
  })));
  assert.equal(graph.edges.length, 67);
  assert.equal(graph.edges[66].toShape, 1);
  assert.equal(graph.edges[0].relation, '<-');
  assert.equal(graph.unresolved.length, 1);
  assert.ok(relationLines(graph).includes('? (ambiguous) -> n1'));
  assert.ok(relationLines(graph).includes('n2 -> n1 ×66'));
  assert.ok(relationLines(graph).includes('n1 -> n1'));
  const long = 'Long node '.repeat(20);
  const detailed = shapeGraph([{ id: 314159265, sourceObject: 'a', text: long }, nodes[1]],
    [{ start: { id: 314159265 }, end: { id: 2 }, tail: 'triangle', sourceObject: 'b' }]);
  assert.ok(relationLines(detailed).some(line => line.includes('n1 ' + JSON.stringify(long.trim()))));
  assert.ok(relationLines(detailed).includes('n1 -> n2'));
  assert.doesNotMatch(relationLines(detailed).join('\n'), /314159265|#2/);
});
