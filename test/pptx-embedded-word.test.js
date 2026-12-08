import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { DEFAULTS } from '../dist/document-service.js';
import { projectTable } from '../dist/grid.js';
import { parsePresentation } from '../dist/pptx-parser.js';
import { A, MC, P, R } from '../dist/pptx-xml.js';
import { extractionAlert } from '../dist/reading-semantics.js';
import { docx, relationships, zip } from './word-docx-fixture.js';

const MAIN = 'deck/source.xml', SLIDE = 'deck/slides/first.xml';
const EMBEDDED = 'deck/embeddings/object.package', WORD = 'data/saved.xml';
const NS = `xmlns:p="${P}" xmlns:r="${R}" xmlns:a="${A}" xmlns:mc="${MC}"`;
const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAMAAAACCAIAAAASFvFNAAAACXBIWXMAAAPoAAAD6AG1e1JrAAAAEklEQVQImWP4z8AAQVDqPwMDAEHSBfsYFwTiAAAAAElFTkSuQmCC', 'base64');
const transform = y => `<a:off x="100" y="${y}"/><a:ext cx="1000" cy="200"/>`;

function shape(id, y, text) {
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Text"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
    <p:spPr><a:xfrm>${transform(y)}</a:xfrm></p:spPr><p:txBody><a:p><a:r><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`;
}

function embedded(id, y, relationship, preview = '', icon = false) {
  return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Embedded Word"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
    <p:xfrm>${transform(y)}</p:xfrm><a:graphic><a:graphicData><p:oleObj progId="Word.Document.12" r:id="${relationship}"${icon ? ' showAsIcon="1"' : ''}><p:embed/>
      ${preview ? `<p:pic><p:nvPicPr><p:cNvPr id="99" name="Preview"/></p:nvPicPr><p:blipFill><a:blip r:embed="${preview}"/></p:blipFill></p:pic>` : ''}
    </p:oleObj></a:graphicData></a:graphic></p:graphicFrame>`;
}

const cell = (value, properties = '') => `<w:tc><w:tcPr>${properties}</w:tcPr><w:p>${value}</w:p></w:tc>`;
const run = (value, properties = '') => `<w:r>${properties}<w:t>${value}</w:t></w:r>`;
const math = '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>';

function tableXml({ partial = false, rowProperties = '', cellProperties = '' } = {}) {
  return `<w:tbl><w:tblGrid><w:gridCol w:w="300"/><w:gridCol w:w="300"/><w:gridCol w:w="300"/></w:tblGrid>
    <w:tr>${rowProperties}
      ${cell(run('阶段'), '<w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>')}${cell(run('成本'))}</w:tr>
    <w:tr>${cell('', '<w:gridSpan w:val="2"/><w:vMerge/>')}${cell(math, cellProperties)}</w:tr>
    <w:tr>${cell(run('s') + run('2', '<w:rPr><w:vertAlign w:val="subscript"/></w:rPr>'))}
      ${cell(run('12'), partial ? '<w:hMerge w:val="restart"/>' : '')}${cell(run('321'))}</w:tr>
    </w:tbl>`;
}

const tablePackage = (table = tableXml()) => docx(table + '<w:sectPr/>', { main: WORD });

async function fixture(t, { relation = 'package', external = false, bytes = tablePackage(), second = false, icon = false } = {}) {
  const dir = await mkdtemp(join(tmpdir(), 'docio-pptx-embedded-word-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const source = join(dir, 'test.pptx');
  const output = join(dir, 'parsed');
  const choice = `<mc:AlternateContent><mc:Choice Requires="p">${embedded(4, 500, 'object', 'image', icon)}</mc:Choice>
    <mc:Fallback>${embedded(9, 500, 'ignored')}</mc:Fallback></mc:AlternateContent>`;
  const files = {
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Override PartName="/${MAIN}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/></Types>`,
    '_rels/.rels': relationships([['main', `${R}/officeDocument`, MAIN]]),
    [MAIN]: `<p:presentation ${NS}><p:sldIdLst><p:sldId id="256" r:id="slide"/></p:sldIdLst></p:presentation>`,
    'deck/_rels/source.xml.rels': relationships([['slide', `${R}/slide`, 'slides/first.xml']]),
    [SLIDE]: `<p:sld ${NS}><p:cSld><p:spTree>${shape(6, 1100, 'After')}${choice}${shape(3, 100, 'Before')}
      ${second ? embedded(7, 1500, 'object') : ''}</p:spTree></p:cSld></p:sld>`,
    'deck/slides/_rels/first.xml.rels': relationships([
      ['object', `${R}/${relation}`, external ? 'https://invalid.example/not-fetched.docx' : '../embeddings/object.package', external],
      ['image', `${R}/image`, '../media/saved.png'],
    ]),
    [EMBEDDED]: bytes,
    'deck/media/saved.png': PNG,
  };
  await writeFile(source, zip(files));
  return async (config = DEFAULTS) => {
    const metadata = await parsePresentation(source, output, config, 'pptx-embedding-regression');
    const artifact = name => readFile(join(output, name), 'utf8');
    return { metadata, view: await artifact('view.txt'), document: JSON.parse(await artifact('document.json')) };
  };
}

test('PPTX projects embedded Word grids at the live frame, preserving available previews and source cells', async t => {
  const read = await fixture(t, { second: true });
  const { metadata, view, document } = await read();
  assert.match(view, /^\[Slide 1\]\nBefore\n\[Table #\/tables\/0\]\n\[Figure #\/pictures\/0\]\n\[embedded DOCX document\]\nAfter\n\[Table #\/tables\/1\]\n\[embedded Word layout — inspect slides\/1\/image\.png\]\n\[embedded DOCX document\]/m);
  assert.ok(metadata.artifacts.pictures);
  assert.equal(document.pictures[0].sourceObject, `${SLIDE}#shape-4`);
  assert.equal(document.tables.length, 2);
  const [table, repeated] = document.tables;
  assert.equal(table.sourceObject, `${SLIDE}#shape-4/embedded-word/table-1`);
  assert.equal(repeated.sourceObject, `${SLIDE}#shape-7/embedded-word/table-1`);
  assert.equal(table.relatedPart, EMBEDDED);
  assert.deepEqual(table.embeddedWord, { relationshipId: 'object', sourceObject: `${EMBEDDED}!/${WORD}#node-0.0` });
  assert.equal(table.geometryTrusted, false);
  assert.deepEqual(table.prov, [{ page_no: 1, bbox: { l: 100, t: 500, r: 1100, b: 700, coord_origin: 'TOPLEFT' } }]);
  const { num_rows, num_cols, table_cells } = table.data;
  assert.deepEqual([num_rows, num_cols], [3, 3]);
  assert.deepEqual(table_cells.map(cell => cell.text), ['阶段', '成本', '$x$', 's_{2}', '12', '321']);
  assert.deepEqual([table_cells[0].row_span, table_cells[0].col_span], [2, 2]);
  assert.match(table_cells[2].formulaSource, /saved\.xml#node-/);
  assert.match(table_cells[2].sourceObject, /saved\.xml#node-/);
  assert.match(projectTable(table).text, /r1c1:r2c2="阶段"/);
  assert.doesNotMatch(metadata.warnings.join('\n'), /PPTX_EMBEDDED_WORD_/);
});

test('PPTX retains the displayed icon for embedded Word packages marked to show as an icon', async t => {
  const read = await fixture(t, { icon: true });
  const { metadata, view, document } = await read();
  assert.match(view, /Before\n\[Figure #\/pictures\/0\]\n\[embedded DOCX document\]\nAfter/);
  assert.ok(metadata.artifacts.pictures);
  assert.equal(document.tables.length, 0);
  assert.doesNotMatch(metadata.warnings.join('\n'), /PPTX_EMBEDDED_WORD_/);
});

test('PPTX flags partially interpreted Word table structure alongside readable cells and its saved preview', async t => {
  const read = await fixture(t, { bytes: tablePackage(tableXml({ partial: true })) });
  const { metadata, view, document } = await read();
  const table = document.tables[0];
  assert.equal(table.embeddedWord.partial, true);
  assert.ok(table.data.table_cells.some(cell => cell.text === '321'));
  assert.doesNotMatch(table.data.table_cells.map(cell => cell.text).join('\n'), /review\/reading\.txt|body\/.*\/data\.json/);
  assert.match(view, /\[Table #\/tables\/0\]\n\[Figure #\/pictures\/0\]/);
  const warning = metadata.warnings.find(value => value.startsWith('PPTX_EMBEDDED_WORD_PARTIAL:'));
  assert.match(warning, /shape-4\/embedded-word\/table-1/);
  const alert = extractionAlert(warning);
  assert.deepEqual(alert.unit, { kind: 'slide', index: 1 });
  assert.equal(alert.impact, 'degraded');
});

test('PPTX retains the preview when Word table visibility or tracked table structure is unresolved', async t => {
  const table = tableXml();
  for (const [label, body] of [
    ['two tables across explicit pages', table + '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' + table],
    ['two tables without a saved page boundary', table + table],
    ['explicit page break before the only table', '<w:p><w:pPr><w:pageBreakBefore/></w:pPr></w:p>' + table],
    ['rendered page break before the only table', '<w:p><w:r><w:lastRenderedPageBreak/></w:r></w:p>' + table],
    ['section break before the only table', '<w:p><w:pPr><w:sectPr/></w:pPr></w:p>' + table],
    ['tracked row deletion', tableXml({ rowProperties: '<w:trPr><w:del w:id="1"/></w:trPr>' })],
    ['tracked cell deletion', tableXml({ cellProperties: '<w:cellDel w:id="1"/>' })],
  ]) await t.test(label, async t => {
    const read = await fixture(t, { bytes: tablePackage(body) });
    const { metadata, view, document } = await read();
    assert.match(view, /Before\n\[Figure #\/pictures\/0\]\n\[embedded DOCX document\]\nAfter/);
    assert.equal(document.tables.length, 0);
    assert.ok(metadata.warnings.some(value => value.startsWith('PPTX_EMBEDDED_WORD_PARTIAL:')));
  });
});

test('PPTX keeps the preview when a Word target is malformed, external, or outside the Word object budget', async t => {
  for (const [label, options, overrides, reason] of [
    ['malformed', { bytes: Buffer.from('invalid zip') }, {}, /DOCUMENT_CORRUPT/],
    ['external', { external: true }, {}, /package unavailable/],
    ['non-package', { relation: 'image' }, {}, /package unavailable/],
    ['object limit', {}, { maxWordObjects: 1 }, /DOCUMENT_TOO_LARGE/],
  ]) await t.test(label, async t => {
    const read = await fixture(t, { ...options, second: label === 'object limit' });
    const { metadata, view, document } = await read({ ...DEFAULTS, ...overrides });
    const expected = label === 'object limit' ? /Before\n\[Figure #\/pictures\/0\]\n\[embedded DOCX document\]\nAfter/
      : /Before\n\[Figure #\/pictures\/0\]\nAfter/;
    assert.match(view, expected);
    assert.equal(document.tables.length, 0);
    const warning = metadata.warnings.find(value => value.startsWith('PPTX_EMBEDDED_WORD_UNAVAILABLE:'));
    assert.match(warning, reason);
    if (label === 'object limit') {
      assert.equal(metadata.warnings.filter(value => value.startsWith('PPTX_EMBEDDED_WORD_UNAVAILABLE:')).length, 1);
      assert.ok(metadata.warnings.some(value => value.startsWith('PPTX_EMBEDDED_WORD_LIMIT:')));
    }
  });
});

test('PPTX projects related Word table XML through the same merged-cell and formula reader', async t => {
  const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const math = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
  const bytes = Buffer.from(tableXml().replace('<w:tbl>', `<w:tbl xmlns:w="${word}" xmlns:m="${math}">`));
  const read = await fixture(t, { bytes });
  const { metadata, view, document } = await read();
  assert.match(view, /Before\n\[Table #\/tables\/0\]\n\[Figure #\/pictures\/0\]\nAfter/);
  assert.equal(document.tables.length, 1);
  const [table] = document.tables;
  assert.deepEqual(table.embeddedWord, { relationshipId: 'object', sourceObject: `${EMBEDDED}#root`, fragment: true });
  assert.deepEqual({ ...table.xmlFragment, sha256: Boolean(table.xmlFragment.sha256) },
    { part: EMBEDDED, relationshipId: 'object', nodePath: [], sha256: true });
  assert.match(table.xmlFragment.sha256, /^[a-f0-9]{64}$/u);
  assert.equal(table.prov[0].bbox.t, 500);
  assert.deepEqual(table.data.table_cells.map(cell => cell.text), ['阶段', '成本', '$x$', 's_{2}', '12', '321']);
  assert.deepEqual([table.data.table_cells[0].row_span, table.data.table_cells[0].col_span], [2, 2]);
  assert.match(table.data.table_cells[2].formulaSource, /object\.package#node-/u);
  assert.equal(metadata.artifacts.embeddedDocuments, undefined);
  assert.doesNotMatch(metadata.warnings.join('\n'), /PPTX_EMBEDDED_WORD_UNAVAILABLE/);
});
