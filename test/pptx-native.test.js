import assert from 'node:assert/strict';
import { mkdtemp, readdir, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { strToU8, zipSync } from 'fflate';
import { DEFAULTS } from '../dist/document-service.js';
import { inspectOfficeImageInput } from '../dist/office-image-inspection.js';
import { parsePresentation } from '../dist/pptx-parser.js';
import { validateResult } from '../dist/validate-result.js';

const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const D = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
const XMLNS = `xmlns:p="${P}" xmlns:r="${R}" xmlns:a="${A}" xmlns:c="${C}" xmlns:d="${D}"`;
const relationships = (...entries) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${entries.map(([id, kind, target]) =>
    `<Relationship Id="${id}" Type="${R}/${kind}" Target="${target}"/>`).join('')}</Relationships>`;
const paragraph = text => `<a:p><a:r><a:t>${text}</a:t></a:r></a:p>`;
const frame = (x, y, cx, cy) => `<a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/>`;
const textShape = (id, paragraphs, bounds, placeholder) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Text ${id}"/><p:cNvSpPr/><p:nvPr>${placeholder ? `<p:ph type="${placeholder}"/>` : ''}</p:nvPr></p:nvSpPr>
    <p:spPr>${bounds ? `<a:xfrm>${frame(...bounds)}</a:xfrm>` : ''}</p:spPr><p:txBody>${paragraphs}</p:txBody></p:sp>`;
const shape = (id, text, bounds, placeholder) => textShape(id, paragraph(text), bounds, placeholder);
const graphic = (id, y, payload) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Drawing ${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
    <p:xfrm>${frame(100000, y, 500000, 100000)}</p:xfrm><a:graphic><a:graphicData>${payload}</a:graphicData></a:graphic></p:graphicFrame>`;
const shapeTree = content => `<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${content}</p:spTree></p:cSld>`;
const slide = (content, hidden = false) => `<p:sld ${XMLNS}${hidden ? ' show="false"' : ''}>${shapeTree(content)}</p:sld>`;
const longText = '🚀'.repeat(90);

function slideFixture({ poison = false, selectedContent = '' } = {}) {
  const presentation = `<p:presentation ${XMLNS} firstSlideNum="12">
    <p:sldIdLst><p:sldId id="256" r:id="last-looking"/><p:sldId id="257" r:id="first-looking"/><p:sldId id="258" r:id="other"/></p:sldIdLst>
    <p:sldSz cx="9144000" cy="6858000"/></p:presentation>`;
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
      ['comments', 'comments', '../comments/page.xml'], ['chart', 'chart', '../chart.xml'], ['diagram', 'diagramData', '../diagram.xml']),
    'deck/layout.xml': `<p:sldLayout ${XMLNS}>${shapeTree(shape(2, 'Inherited prompt', [100, 200, 100000, 300000], 'title'))}</p:sldLayout>`,
    'deck/notes.xml': `<p:notes ${XMLNS}>${shapeTree(shape(2, 'Speaker text', null, 'body') + shape(3, 'Not a note', null, 'sldImg'))}</p:notes>`,
    'deck/comments/authors.xml': `<p:cmAuthorLst ${XMLNS}><p:cmAuthor id="7" name="Editor"/></p:cmAuthorLst>`,
    'deck/comments/page.xml': `<p:cmLst ${XMLNS}><p:cm authorId="7" dt="2025-01-04T06:15:00Z"><p:text>Comment text</p:text></p:cm></p:cmLst>`,
    'deck/chart.xml': chart, 'deck/diagram.xml': diagram,
  };
  return Buffer.from(zipSync(Object.fromEntries(Object.entries(files).map(([path, xml]) => [path, strToU8(xml)]))));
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

test('selected PPTX slide preserves source numbering and follows only its related structural parts', async t => {
  const { dir, source } = await workspace(t, slideFixture({ poison: true })), out = join(dir, 'selected');
  const { metadata, document, index, view } = await parse(source, out, { ...DEFAULTS, maxLineChars: 64 }, { start: 2 });
  assert.equal(metadata.page, 2);
  assert.equal(metadata.pageCount, 3);
  assert.deepEqual(metadata.hiddenSlides, [2]);
  assert.deepEqual(Object.keys(document.pages), ['2']);
  assert.equal(document.pages['2'].sourcePart, 'deck/slides/First.xml');
  assert.equal(document.pages['2'].hidden, true);
  assert.deepEqual(document.pages['2'].size, { width: 9144000, height: 6858000 });
  assert.match(view, /^\[Slide 2\]\n# Hidden title\n\[chart: Quarterly results;/);
  assert.match(view, /\[diagram: text only; view="image" page=2\]\n- Parent level\n  - Child level/);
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
  await assert.rejects(parse(source, join(dir, 'view-limit'), { ...config, maxViewBytes: 20 }), { code: 'DOCUMENT_TOO_LARGE' });
  const inspected = await inspectOfficeImageInput(bytes, 'pptx', config, false, true);
  assert.equal(inspected.metadata.pageCount, 3);
  assert.deepEqual(inspected.metadata.hiddenSlides, [2]);
  const revealed = await inspectOfficeImageInput(inspected.prepared, 'pptx', config, false);
  assert.deepEqual(revealed.metadata.hiddenSlides, []);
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
  assert.ok(view.split('\n').includes(`[furniture: slide-number] ${expected}`));
  assert.equal(view.split('\n').filter(line => line === '[furniture: slide-number] 13').length, 2);
  const sourceObject = 'deck/slides/First.xml#shape-20/paragraph-1';
  const mixedParagraph = document.texts.find(item => item.sourceObject === sourceObject);
  assert.equal(mixedParagraph.text, expected);
  assert.deepEqual(index.blocks.find(block => block.blockId === mixedParagraph.self_ref).locations, [{ page: 2 }]);
});
