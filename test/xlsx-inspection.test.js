import assert from 'node:assert/strict';
import { rm } from 'node:fs/promises';
import test from 'node:test';
import { unzipSync, zipSync } from 'fflate';
import { DocumentService } from '../dist/document-service.js';
import { projectWorkbook } from '../dist/grid.js';
import { gridCoverageAlert } from '../dist/reading-semantics.js';
import { resourceUri } from '../dist/resource-uri.js';
import { inspectXlsx, prepareXlsxRange, readXlsxWorkbook } from '../dist/xlsx-package.js';
import { memorySource } from './core-facts-fixtures.js';
import { workspaceTemporary } from './workspace-temporary.js';

const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packageRels = 'http://schemas.openxmlformats.org/package/2006/relationships';
const sheet = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

function workbookMetadataFixture(cells, links = [], parts = {}) {
  const contentTypes = Object.entries(parts).map(([name, [kind]]) =>
    `<Override PartName="/${name}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.${kind}+xml"/>`).join('');
  const relationships = links.map(([kind, target, mode], index) =>
    `<Relationship Id="meta${index}" Type="${office}/${kind}" Target="${target}"${mode ? ` TargetMode="${mode}"` : ''}/>`).join('');
  const files = {
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
      <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
      ${contentTypes}</Types>`,
    '_rels/.rels': `<Relationships xmlns="${packageRels}"><Relationship Id="book" Type="${office}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `<workbook xmlns="${sheet}" xmlns:r="${office}"><sheets><sheet name="Data" sheetId="1" r:id="tab"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${packageRels}"><Relationship Id="tab" Type="${office}/worksheet" Target="worksheets/sheet1.xml"/>${relationships}</Relationships>`,
    'xl/worksheets/sheet1.xml': `<worksheet xmlns="${sheet}"><sheetData><row r="1">${cells}</row></sheetData></worksheet>`,
    ...Object.fromEntries(Object.entries(parts).map(([name, [, contents]]) => [name, contents])),
  };
  return Buffer.from(zipSync(Object.fromEntries(Object.entries(files).map(([name, contents]) => [name, Buffer.from(contents)]))));
}

const dateStyles = ['styles', `<styleSheet xmlns="${sheet}"><cellXfs count="1"><xf numFmtId="14"/></cellXfs></styleSheet>`];
const strings = ['sharedStrings', `<sst xmlns="${sheet}"><si><t>Linked text</t></si></sst>`];
const storedNumber = '<c r="A1"><v>44562</v></c>';

test('worksheet comments follow cell records and recover from frozen workbook and range URIs', async t => {
  const threadNamespace = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
  const threadRel = 'http://schemas.microsoft.com/office/2017/10/relationships';
  const threadId = '{515DFE85-C86D-4EA3-BE8A-78C83E25B548}';
  const replyId = '{4A50DC5A-3F51-4131-BA9D-9D04AEE8DAFC}';
  const authorId = '{5D906A1D-33F2-478C-B180-594FEFEE6B58}';
  const text = '说明\n' + '👩‍🔬'.repeat(28) + '尾';
  const files = unzipSync(workbookMetadataFixture(storedNumber + '<c r="B1"/>', [], {
    'xl/metadata/notes.data': ['comments', `<comments xmlns="${sheet}"><authors>
      <author>作者</author><author>tc=${threadId}</author></authors><commentList>
      <comment ref="A1" authorId="0"><text><r><t>说明</t></r><r><t>_x000A_${text.slice(3)}</t></r></text></comment>
      <comment ref="B1" authorId="0"><text><t>合并覆盖格</t></text></comment>
      <comment ref="C3" authorId="1"><text><t>Thread compatibility text</t></text></comment>
      </commentList></comments>`],
    'xl/metadata/thread.data': ['comments', `<ThreadedComments xmlns="${threadNamespace}">
      <threadedComment parentId="${threadId}" id="${replyId}" personId="${authorId}"><text>Reply</text></threadedComment>
      <threadedComment ref="C2" id="${threadId}" personId="${authorId}" dT="2026-01-05T01:02:03Z" done="1"><text>Main</text></threadedComment>
      </ThreadedComments>`],
    'xl/metadata/authors.data': ['comments', `<personList xmlns="${threadNamespace}">
      <person id="${authorId}" displayName="Tutor"/></personList>`],
  }));
  files['xl/_rels/workbook.xml.rels'] = Buffer.from(Buffer.from(files['xl/_rels/workbook.xml.rels']).toString()
    .replace('</Relationships>', `<Relationship Id="authors" Type="${threadRel}/person" Target="metadata/authors.data"/></Relationships>`));
  files['xl/worksheets/_rels/sheet1.xml.rels'] = Buffer.from(`<Relationships xmlns="${packageRels}">
    <Relationship Id="notes" Type="${office}/comments" Target="../metadata/notes.data"/>
    <Relationship Id="thread" Type="${threadRel}/threadedComment" Target="../metadata/thread.data"/></Relationships>`);
  files['xl/worksheets/sheet1.xml'] = Buffer.from(Buffer.from(files['xl/worksheets/sheet1.xml']).toString()
    .replace('</worksheet>', '<mergeCells><mergeCell ref="A1:B1"/></mergeCells></worksheet>'));
  const bytes = Buffer.from(zipSync(files));
  const projected = projectWorkbook((await readXlsxWorkbook(bytes, {})).book, { maxCellCharacters: 100 });
  assert.ok(projected.warnings.some(warning => gridCoverageAlert(warning).code === 'GRID_CELL_PREVIEWS'));
  const workspace = await workspaceTemporary('docio-xlsx-comments-');
  const service = new DocumentService({ grid: { maxCellCharacters: 100 } }, { workspace });
  t.after(async () => {
    await service.close();
    await rm(workspace, { recursive: true, force: true });
  });
  const source = memorySource('notes.xlsx', bytes);
  const args = { source, format: 'xlsx' };
  const root = await service.readResource(args);
  for (const selection of [undefined, { sheet: 'Data' }, { sheet: 'Data', range: 'A1:C3' }]) {
    const reading = selection ? await service.readResource({ ...args, selection }) : root;
    const body = reading.lines.map(line => line.text).join('\n');
    assert.match(body, /A1:B1=44562\[comment "作者: 说明\\n(?:👩‍🔬)+"\]…\[\+\d+ chars sheets\/s1\/cells\/A1\.json\]/u);
    assert.ok(body.includes('B1[comment "作者: 合并覆盖格"]'));
    assert.ok(body.includes('C3[comments "Tutor: Main\\nTutor: Reply"]'));
    assert.doesNotMatch(body, /C2\[|Thread compatibility text/);
    const uri = resourceUri(reading.source.mount, 'sheets/s1/cells/A1.json');
    const read = await service.readResource({ ...args, resourceUri: uri });
    assert.deepEqual(JSON.parse(read.lines.map(line => line.text).join('\n')).comments,
      [{ kind: 'note', text, author: '作者' }]);
  }
  const selected = await service.readResource({ ...args, selection: { sheet: 'Data', range: 'C3' } });
  const uri = resourceUri(selected.source.mount, 'sheets/s1/cells/C3.json');
  const read = await service.readResource({ ...args, resourceUri: uri });
  const cell = JSON.parse(read.lines.map(line => line.text).join('\n'));
  assert.equal(cell.kind, 'missing');
  assert.deepEqual(cell.comments.map(({ kind, text, id, parentId, resolved }) => ({ kind, text, id, parentId, resolved })), [
    { kind: 'threaded', text: 'Main', id: threadId, parentId: undefined, resolved: true },
    { kind: 'threaded', text: 'Reply', id: replyId, parentId: threadId, resolved: undefined },
  ]);
  await assert.rejects(service.readResource({ ...args, resourceUri: resourceUri(selected.source.mount, 'sheets/s1/cells/A1.json') }),
    { code: 'DOCUMENT_RESOURCE_NOT_FOUND' });

  const oversized = '"'.repeat(2200);
  files['xl/metadata/notes.data'] = Buffer.from(Buffer.from(files['xl/metadata/notes.data']).toString()
    .replace('Thread compatibility text', '"'.repeat(3200))
    .replace('</commentList>', '<comment ref="D4" authorId="0"><text><t>' + '"'.repeat(1800) + '</t></text></comment></commentList>'));
  files['xl/metadata/thread.data'] = Buffer.from(Buffer.from(files['xl/metadata/thread.data']).toString()
    .replace('<text>Reply</text>', '<text>' + oversized + '</text>'));
  const withOversizedComments = Buffer.from(zipSync(files));
  const config = { maxArtifactBytes: 6144 };
  await assert.rejects(readXlsxWorkbook(withOversizedComments, config), { code: 'DOCUMENT_TOO_LARGE', message: /Worksheet comments/ });
  const narrowed = await readXlsxWorkbook(withOversizedComments, config, { sheet: 'Data', range: 'A1' });
  assert.deepEqual(narrowed.book.sheets[0].cells.map(cell => cell.comments?.[0]?.text), [text]);
  const compatible = await readXlsxWorkbook(withOversizedComments, config, { sheet: 'Data', range: 'C3' });
  assert.deepEqual(compatible.book.sheets[0].cells[0].comments.map(comment => comment.text), ['Main', oversized]);
});

test('an unlinked conventional styles part cannot reinterpret stored workbook numbers', async t => {
  const workspace = await workspaceTemporary('docio-metadata-links-');
  const service = new DocumentService({}, { workspace });
  t.after(async () => {
    await service.close();
    await rm(workspace, { recursive: true, force: true });
  });
  const plain = workbookMetadataFixture(storedNumber);
  const orphan = workbookMetadataFixture(storedNumber, [], { 'xl/styles.xml': dateStyles });
  const read = bytes => readXlsxWorkbook(bytes, {});
  const baseline = (await read(plain)).book.sheets[0].cells[0];
  const unlinked = (await read(orphan)).book.sheets[0].cells[0];
  assert.deepEqual(unlinked, baseline);
  assert.deepEqual({ kind: unlinked.kind, format: unlinked.numberFormat, value: unlinked.rawNumericText },
    { kind: 'number', format: 'General', value: '44562' });
  assert.equal((await inspectXlsx(orphan, {})).format, 'xlsx');
  const reading = await service.readResource({ source: memorySource('orphan-style.xlsx', orphan), format: 'xlsx', offset: 1, limit: 30 });
  assert.ok(reading.lines.some(line => line.text === 'A1=44562'));
});

test('a nondefault style index requires the linked workbook styles part', async () => {
  const styles = `<styleSheet xmlns="${sheet}"><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="14"/></cellXfs></styleSheet>`;
  const bytes = workbookMetadataFixture('<c r="A1" s="1"><v>44562</v></c>', [], { 'xl/styles.xml': ['styles', styles] });
  await assert.rejects(readXlsxWorkbook(bytes, {}), { code: 'DOCUMENT_CORRUPT', message: 'Cell style index is invalid.' });
});

test('an unlinked shared strings part cannot supply referenced text', async () => {
  const bytes = workbookMetadataFixture('<c r="A1" t="s"><v>0</v></c>', [], { 'xl/sharedStrings.xml': strings });
  await assert.rejects(readXlsxWorkbook(bytes, {}), { code: 'DOCUMENT_CORRUPT', message: 'Shared string index is invalid.' });
});

test('linked styles and strings use their OPC targets and preserve legal dates', async () => {
  const bytes = workbookMetadataFixture(`${storedNumber}<c r="B1" t="s"><v>0</v></c><c r="C1" t="d"><v>2024-01-31</v></c>`,
    [['styles', 'meta/saved.xml'], ['sharedStrings', 'strings/data.xml']], {
      'xl/styles.xml': ['styles', `<styleSheet xmlns="${sheet}"><cellXfs count="1"><xf numFmtId="0"/></cellXfs></styleSheet>`],
      'xl/sharedStrings.xml': ['sharedStrings', `<sst xmlns="${sheet}"><si><t>Unlinked text</t></si></sst>`],
      'xl/meta/saved.xml': dateStyles,
      'xl/strings/data.xml': strings,
    });
  const { book } = await readXlsxWorkbook(bytes, {});
  const { cells } = book.sheets[0];
  assert.deepEqual(cells.map(({ kind, value }) => [kind, value]), [['date', '44562'], ['string', 'Linked text'], ['date', '2024-01-31']]);
  assert.equal(cells[0].normalizedValue, '2022-01-01T00:00:00');
  assert.equal(projectWorkbook(book).lines.at(-1), 'A1=2022-01-01 B1="Linked text" C1=2024-01-31');
});

test('invalid explicit metadata relationships fail instead of selecting conventional names', async () => {
  const parts = { 'xl/styles.xml': dateStyles, 'xl/sharedStrings.xml': strings };
  for (const links of [
    [['styles', 'missing.xml']],
    [['styles', 'https://example.test/styles.xml', 'External']],
    [['styles', 'styles.xml'], ['styles', 'styles.xml']],
    [['sharedStrings', 'missing.xml']],
  ]) {
    const bytes = workbookMetadataFixture(storedNumber, links, parts);
    await assert.rejects(readXlsxWorkbook(bytes, {}), { code: 'DOCUMENT_CORRUPT' });
    await assert.rejects(inspectXlsx(bytes, {}), { code: 'DOCUMENT_CORRUPT' });
  }
  const wrongRoot = workbookMetadataFixture(storedNumber, [['styles', 'sharedStrings.xml']], parts);
  await assert.rejects(readXlsxWorkbook(wrongRoot, {}), { code: 'DOCUMENT_CORRUPT', message: 'Workbook styles part has an invalid root element.' });
});

test('Kit inspection counts XML from workbook relationships and OPC content types once per physical member', async () => {
  const xml = {
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="bin" ContentType="application/octet-stream"/>
      <Default Extension="meta" ContentType="application/xml"/>
      <Default Extension="data" ContentType="text/xml"/>
      <Override PartName="/parts/book%20list.bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
      <Override PartName="/parts/side%20car.bin" ContentType="application/vnd.example+xml"/>
      <Override PartName="/parts/thumbnail.data" ContentType="application/octet-stream"/>
    </Types>`,
    '_rels/.rels': `<Relationships xmlns="${packageRels}">
      <Relationship Id="book" Type="${office}/officeDocument" Target="parts/book%20list.bin"/>
    </Relationships>`,
    'parts/book%20list.bin': `<workbook xmlns="${sheet}" xmlns:r="${office}"><sheets>
      <sheet name="Data" sheetId="1" r:id="sheet"/><sheet name="Chart" sheetId="2" r:id="chart"/>
    </sheets></workbook>`,
    'parts/_rels/book%20list.bin.rels': `<Relationships xmlns="${packageRels}">
      <Relationship Id="sheet" Type="${office}/worksheet" Target="sheet%20one.bin"/>
      <Relationship Id="chart" Type="${office}/chartsheet" Target="chart.bin"/>
      <Relationship Id="style" Type="${office}/styles" Target="styles.bin"/>
      <Relationship Id="sst" Type="${office}/sharedStrings" Target="shared.bin"/>
    </Relationships>`,
    'parts/sheet%20one.bin': `<worksheet xmlns="${sheet}"><sheetData/></worksheet>`,
    'parts/chart.bin': `<chartsheet xmlns="${sheet}"/>`,
    'parts/styles.bin': `<styleSheet xmlns="${sheet}"/>`,
    'parts/shared.bin': `<sst xmlns="${sheet}"/>`,
    'parts/side%20car.bin': '<metadata/>',
    'parts/custom.META': '<metadata/>',
    'parts/publisher.data': '<metadata/>',
  };
  const files = Object.fromEntries(Object.entries(xml).map(([name, markup]) => [name, Buffer.from(markup)]));
  const xmlBytes = Object.values(files).reduce((sum, data) => sum + data.length, 0);
  files['parts/thumbnail.data'] = Buffer.from([0xff, 0xa0, 0x52]);
  const bytes = Buffer.from(zipSync(files));

  assert.equal((await inspectXlsx(bytes, { maxXmlBytes: xmlBytes })).format, 'xlsx');
  await assert.rejects(inspectXlsx(bytes, { maxXmlBytes: xmlBytes - 1 }), { code: 'DOCUMENT_TOO_LARGE' });
});

test('explicit worksheet view rewrites only selected hidden dimensions and preserves other package parts', async () => {
  const visible = `<worksheet xmlns="${sheet}"><sheetData/></worksheet>`;
  const hidden = `<s:worksheet xmlns:s="${sheet}">\r\n<s:sheetPr filterMode="1"/>\r\n<s:sheetFormatPr defaultRowHeight="15" zeroHeight="1"/>` +
    `<s:cols><s:col hidden="1" width="12" min="2" max="4"></s:col></s:cols>` +
    `<s:sheetData><s:row r="2" hidden="true"/><s:row r="3" hidden="1" ht="0"><s:c r="C3"><s:v>42</s:v></s:c></s:row></s:sheetData>` +
    `<s:autoFilter ref="C2:C4"><s:filterColumn colId="0"><s:filters><s:filter val="1"/></s:filters></s:filterColumn></s:autoFilter></s:worksheet>`;
  const files = Object.fromEntries(Object.entries({
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>`,
    '_rels/.rels': `<Relationships xmlns="${packageRels}"><Relationship Id="book" Type="${office}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `<s:workbook xmlns:s="${sheet}" xmlns:r="${office}"><s:bookViews/><s:sheets><s:sheet name="Visible" sheetId="1" r:id="a"/><s:sheet name="Evidence &amp; data" state="veryHidden" sheetId="2" r:id="b"/></s:sheets></s:workbook>`,
    'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${packageRels}"><Relationship Id="a" Type="${office}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="b" Type="${office}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>`,
    'xl/worksheets/sheet1.xml': visible,
  }).map(([name, content]) => [name, Buffer.from(content)]));
  files['xl/worksheets/sheet2.xml'] = Buffer.from(`\ufeff${hidden}`, 'utf16le');
  const bytes = Buffer.from(zipSync(files)), config = { maxInputBytes: 1048576, maxArtifactBytes: 1048576 };
  const { metadata, prepared } = await prepareXlsxRange(bytes, config, { sheet: 'Evidence & data', range: 'C3' });
  assert.deepEqual(metadata.worksheet, { name: 'Evidence & data', order: 2, type: 'worksheet', state: 'veryHidden' });
  assert.equal(metadata.worksheetRenderPreparation.revealedRowRecords, 1);
  assert.equal(metadata.worksheetRenderPreparation.revealedColumnSpans, 1);
  assert.equal(metadata.worksheetRenderPreparation.worksheetFilterRemoved, true);
  assert.equal((await inspectXlsx(prepared, config, undefined, 'Evidence & data')).worksheet.state, 'visible');
  const output = unzipSync(prepared);
  assert.equal(Buffer.from(output['xl/worksheets/sheet1.xml']).toString(), visible);
  assert.match(Buffer.from(output['xl/workbook.xml']).toString(), /<s:bookViews><s:workbookView activeTab="1"\/><\/s:bookViews>/);
  const sheetView = Buffer.from(output['xl/worksheets/sheet2.xml']).toString('utf16le');
  assert.match(sheetView, /<s:col hidden="1" width="12" min="2" max="2"\/><s:col hidden="0" width="12" min="3" max="3"\/><s:col hidden="1" width="12" min="4" max="4"\/>/);
  assert.match(sheetView, /<s:row r="2" hidden="true"\/><s:row r="3" hidden="0" ht="15" customHeight="1">/);
  assert.match(sheetView, /<s:c r="C3"><s:v>42<\/s:v><\/s:c>/);
  assert.doesNotMatch(sheetView, /autoFilter/);
  assert.deepEqual(Buffer.from(unzipSync(bytes)['xl/worksheets/sheet2.xml']), files['xl/worksheets/sheet2.xml']);
});
