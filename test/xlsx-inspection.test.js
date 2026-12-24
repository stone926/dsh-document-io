import assert from 'node:assert/strict';
import { readFile, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import test from 'node:test';
import { strToU8, unzipSync, zipSync } from 'fflate';
import { docPicfPngFixture } from './doc-fields-fixture.js';
import { DEFAULT_CONFIG } from '../dist/config.js';
import { DocumentService } from '../dist/document-service.js';
import { columnName, exportWorkbookPortable, projectWorkbook, workbookAudit } from '../dist/grid.js';
import { gridCoverageAlert } from '../dist/reading-semantics.js';
import { resourceUri } from '../dist/resource-uri.js';
import { inspectXlsx, prepareXlsxRange, readXlsxWorkbook } from '../dist/xlsx/xlsx-package.js';
import { XlsxReader } from '../dist/xlsx/xlsx-reader.js';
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
const drawingPart = 'xl/metadata/drawing.data';
const drawingXml = content => `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${content}</xdr:wsDr>`;

function reorderedWorkbook(name, value) {
  const files = unzipSync(workbookMetadataFixture(storedNumber + '<c r="B1"><v>42</v></c>'));
  const replace = (part, target, replacement) => {
    files[part] = Buffer.from(Buffer.from(files[part]).toString().replace(target, replacement));
  };
  replace('[Content_Types].xml', '</Types>', '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
  replace('xl/workbook.xml', '<sheets>', `<sheets><sheet name="${name}" sheetId="2" r:id="newTab"/>`);
  replace('xl/_rels/workbook.xml.rels', '</Relationships>', `<Relationship Id="newTab" Type="${office}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>`);
  files['xl/worksheets/sheet2.xml'] = Buffer.from(`<worksheet xmlns="${sheet}"><sheetData><row r="1"><c r="A1"><v>${value}</v></c></row></sheetData></worksheet>`);
  return Buffer.from(zipSync(files));
}

test('current workbook ordinal routes refresh from package inventory before parsing selected cells', async t => {
  const workspace = await workspaceTemporary('docio-xlsx-ordinal-refresh-');
  const service = new DocumentService({}, { workspace });
  t.after(async () => {
    await service.close();
    await rm(workspace, { recursive: true, force: true });
  });
  const source = memorySource('ordinals.xlsx', workbookMetadataFixture(storedNumber));
  const args = { source, format: 'xlsx' };
  const initial = await service.readResource({ ...args, selection: { sheet: 'Data', range: 'A1' } });
  const rangeUri = 'docio://ordinals.xlsx/' + 'sheets/1/ranges/A1:A1/reading.txt';
  const cellUri = 'docio://ordinals.xlsx/' + 'meta/sheets/1/cells/A1.json';
  source.replace(reorderedWorkbook('Inserted', 170));
  const revisited = await service.readResource({ ...args, resourceUri: rangeUri });
  assert.equal(revisited.part.label, 'Inserted');
  assert.equal(revisited.lines[0].text, 'A1=170');
  assert.equal(revisited.resourceUri, revisited.root + '/sheets/1/ranges/A1:A1/reading.txt');
  assert.notEqual(revisited.source.version, initial.source.version);
  assert.deepEqual((await service.readResource({ ...args, resourceUri: initial.resourceUri })).lines, initial.lines);

  source.replace(reorderedWorkbook('Renamed', 270));
  const bundle = await service.exportResource({ ...args, resourceUri: cellUri, exportFormat: 'json' });
  assert.equal(JSON.parse(bundle.mainFiles[0].data).value, '270');
  const cell = await service.readResource({ ...args, resourceUri: cellUri });
  assert.equal(JSON.parse(cell.lines.map(line => line.text).join('\n')).value, '270');
});

test('workbook worker writes the same compact JSON across batches and oversized cells', async () => {
  const root = await workspaceTemporary('docio-workbook-json-');
  const reader = new XlsxReader(DEFAULT_CONFIG);
  const textCell = (address, text) => `<c r="${address}" t="inlineStr"><is><t>${text}</t></is></c>`;
  const cells = Array.from({ length: 610 }, (_, index) => textCell(`${columnName(index + 1)}1`, `中文😀 &amp; "${index}"`)).join('');
  const longText = Array.from({ length: 4500 }, (_, index) => `中文😀 &amp; "${index}"\n`).join('');
  try {
    for (const [label, xml] of [['batches', cells], ['large', `${textCell('A1', longText)}<c r="B1"><f>LEN(A1)</f><v>1</v></c>`]]) {
      const input = workbookMetadataFixture(xml);
      const source = join(root, `${label}.xlsx`), outputDir = join(root, label);
      await writeFile(source, input);
      const { book, maxCellJsonBytes } = await readXlsxWorkbook(input, DEFAULT_CONFIG);
      assert.equal(maxCellJsonBytes > 65536, label === 'large');
      const result = await reader.request('parse', { source, outputDir, format: 'xlsx' });
      assert.equal(await readFile(join(outputDir, result.artifacts.document), 'utf8'), JSON.stringify(book));
    }
  } finally {
    await reader.dispose();
    await rm(root, { recursive: true, force: true });
  }
});

function drawingFixture(anchors, cells = storedNumber) {
  const files = unzipSync(workbookMetadataFixture(cells, [], { [drawingPart]: ['drawing', drawingXml(anchors)] }));
  files['xl/worksheets/_rels/sheet1.xml.rels'] = Buffer.from(`<Relationships xmlns="${packageRels}">
    <Relationship Id="draw" Type="${office}/drawing" Target="../metadata/drawing.data"/></Relationships>`);
  files['xl/worksheets/sheet1.xml'] = Buffer.from(Buffer.from(files['xl/worksheets/sheet1.xml']).toString()
    .replace('</worksheet>', `<drawing xmlns:r="${office}" r:id="draw"/></worksheet>`));
  return files;
}

test('worksheet drawing text uses package relationships, anchor ranges and saved text order', async () => {
  const longText = '长'.repeat(220);
  const shape = `<xdr:sp><xdr:nvSpPr><xdr:cNvPr name="Plan"/></xdr:nvSpPr>
    <xdr:txBody><a:p><a:r><a:t>工作</a:t></a:r><a:br/><a:fld><a:t>plan</a:t></a:fld></a:p>
    <a:p/><a:p><a:r><a:t>${longText}</a:t></a:r></a:p></xdr:txBody></xdr:sp>`;
  const marker = (tag, col, row) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff>
    <xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
  const files = drawingFixture(`<xdr:twoCellAnchor>${marker('from', 1, 1)}${marker('to', 4, 7)}
      <xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr hidden="1"/></xdr:nvGrpSpPr><xdr:grpSp>${shape}</xdr:grpSp></xdr:grpSp></xdr:twoCellAnchor>
    <xdr:absoluteAnchor><xdr:pos x="-5" y="100"/><xdr:ext cx="600000" cy="70000"/><xdr:sp><xdr:txBody><a:p><a:r><a:t>Absolute note</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:absoluteAnchor>
    <xdr:oneCellAnchor>${marker('from', 0, 8)}<xdr:pic/></xdr:oneCellAnchor>`);
  const bytes = Buffer.from(zipSync(files));
  const { book } = await readXlsxWorkbook(bytes, {});
  const [object] = book.sheets[0].objects;
  assert.equal(object.coverage, 'partial-shape-text');
  assert.equal(object.drawing.part, drawingPart);
  assert.deepEqual(object.drawing.textShapes, [
    { anchor: 'two-cell', range: 'B2:D7', sourceOrder: 3,
      sourceAnchor: { from: { col: 2, colOff: 0, row: 2, rowOff: 0 }, to: { col: 5, colOff: 0, row: 8, rowOff: 0 } }, name: 'Plan', hidden: true, paragraphs: ['工作\nplan', '', longText] },
    { anchor: 'absolute', range: undefined, sourceOrder: 4, sourceAnchor: { from: {}, to: {}, position: { x: -5, y: 100 },
      extent: { width: 600000, height: 70000 } }, paragraphs: ['Absolute note'] },
  ]);
  const { lines: visibleLines } = projectWorkbook(book, { maxLineChars: 170 });
  assert.doesNotMatch(visibleLines.join('\n'), /工作\\nplan/);
  assert.ok(visibleLines.includes('[Drawing text 1 (absolute anchor)] "Absolute note"'));
  const { lines } = projectWorkbook(book, { maxLineChars: 170, content: 'all' });
  assert.match(lines[0], /objects with uninterpreted content: 1 drawing/);
  assert.equal(lines[1], '[Drawing text 1 B2:D7; hidden]');
  assert.equal(lines[2], '  "工作\\nplan"');
  assert.match(lines[3], /^  "长+"…\[\+\d+ chars meta\/sheets\/1\/ir\.json\]$/u);
  assert.equal(lines[4], '[Drawing text 2 (absolute anchor)] "Absolute note"');
  assert.equal(lines[5], '[image · A9]');
  assert.equal(lines[6], 'A1=44562');
  const selection = { sheet: 'Data', range: 'D7' };
  const { book: selected } = await readXlsxWorkbook(bytes, {}, selection);
  const scoped = workbookAudit(book, { selection });
  assert.deepEqual(selected.sheets[0].objects, scoped.sheets[0].objects);
  assert.equal(selected.sheets[0].objects[0].drawing.textShapes.length, 1);
  assert.equal(projectWorkbook(selected).lines[0], lines[1]);
  assert.equal(projectWorkbook(selected).lines[1], lines[2]);
  for (const range of ['A1', 'E7', 'D8']) {
    const unrelated = await readXlsxWorkbook(bytes, {}, { sheet: 'Data', range });
    assert.deepEqual(unrelated.book.sheets[0].objects[0].drawing.textShapes, []);
  }
  const oversizedParagraph = '<a:r><a:t>' + '"'.repeat(800) + '</a:t></a:r>';
  files[drawingPart] = Buffer.from(Buffer.from(files[drawingPart]).toString().replace(`<a:r><a:t>${longText}</a:t></a:r>`,
    oversizedParagraph.repeat(5)));
  const oversized = Buffer.from(zipSync(files));
  await assert.rejects(readXlsxWorkbook(oversized, { maxArtifactBytes: 6000 }), { code: 'DOCUMENT_TOO_LARGE', message: /Worksheet drawing text/ });
  const bounded = await readXlsxWorkbook(oversized, { maxArtifactBytes: 6000 }, { sheet: 'Data', range: 'A1' });
  assert.equal(bounded.book.sheets[0].objects[0].drawing.textShapes.length, 0);
  files[drawingPart] = Buffer.from('<broken');
  const unavailable = await readXlsxWorkbook(Buffer.from(zipSync(files)), {});
  assert.deepEqual(projectWorkbook(unavailable.book).lines, ['[Sheet 1/1 "Data" A1:A1; objects not interpreted: 1 drawing]', 'A1=44562']);
});

test('worksheet drawing evidence preserves visual notices and accepts anchored ranges beyond stored cells', async t => {
  const text = '<xdr:txBody><a:p><a:r><a:t>Map</a:t></a:r></a:p></xdr:txBody>';
  const geometry = '<xdr:spPr><a:prstGeom prst="ellipse"/></xdr:spPr>';
  const picture = '<xdr:spPr><a:blipFill><a:blip/></a:blipFill></xdr:spPr>';
  for (const properties of [geometry, picture]) {
    for (const body of ['', text]) {
      const files = drawingFixture(`<xdr:absoluteAnchor><xdr:sp>${properties}${body}</xdr:sp></xdr:absoluteAnchor>`, '');
      const { book } = await readXlsxWorkbook(Buffer.from(zipSync(files)), {});
      const { lines } = projectWorkbook(book);
      assert.match(lines[0], body ? /no cell records; objects with uninterpreted content: 1 drawing/ : /no cell records; objects not interpreted: 1 drawing/);
      assert.equal(lines.length, body ? 2 : 1);
    }
  }
  const files = drawingFixture(`<xdr:oneCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:row>5</xdr:row></xdr:from>
    <xdr:sp>${text}</xdr:sp></xdr:oneCellAnchor>`, '');
  const workspace = await workspaceTemporary('docio-xlsx-drawing-');
  const service = new DocumentService({}, { workspace });
  t.after(async () => {
    await service.close();
    await rm(workspace, { recursive: true, force: true });
  });
  const args = { source: memorySource('drawing.xlsx', Buffer.from(zipSync(files))), format: 'xlsx' };
  const root = await service.readResource(args);
  assert.ok(root.lines.some(line => line.text === '[Drawing text 1 F6] "Map"'));
  const audit = await service.readResource({ ...args, resourceUri: resourceUri(root.source.mount, 'meta/sheets/1/ranges/F6:F6/ir.json') });
  assert.deepEqual(JSON.parse(audit.lines.map(line => line.text).join('\n')).sheets[0].objects[0].drawing.textShapes,
    [{ anchor: 'one-cell', range: 'F6', sourceOrder: 1, sourceAnchor: { from: { col: 6, row: 6 }, to: {} }, paragraphs: ['Map'] }]);
});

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
  const selected = await service.readResource({ ...args, selection: { sheet: 'Data', range: 'C3' } });
  const noteUri = resourceUri(selected.source.mount, 'meta/sheets/1/cells/A1.json');
  await assert.rejects(service.readResource({ ...args, resourceUri: noteUri }), { code: 'DOCUMENT_RESOURCE_NOT_FOUND' });
  const root = await service.readResource(args);
  assert.equal(root.root, selected.root);
  for (const selection of [undefined, { sheet: 'Data' }, { sheet: 'Data', range: 'A1:C3' }]) {
    const reading = selection ? await service.readResource({ ...args, selection }) : root;
    const body = reading.lines.map(line => line.text).join('\n');
    assert.match(body, /A1:B1=44562\[comment "作者: 说明\\n(?:👩‍🔬)+"\]…\[\+\d+ chars meta\/sheets\/1\/cells\/A1\.json\]/u);
    assert.ok(body.includes('B1[comment "作者: 合并覆盖格"]'));
    assert.ok(body.includes('C3[comments "Tutor: Main\\nTutor: Reply"]'));
    assert.doesNotMatch(body, /C2\[|Thread compatibility text/);
    const uri = resourceUri(reading.source.mount, 'meta/sheets/1/cells/A1.json');
    const read = await service.readResource({ ...args, resourceUri: uri });
    assert.deepEqual(JSON.parse(read.lines.map(line => line.text).join('\n')).comments,
      [{ kind: 'note', text, author: '作者' }]);
  }
  const uri = resourceUri(selected.source.mount, 'meta/sheets/1/cells/C3.json');
  const read = await service.readResource({ ...args, resourceUri: uri });
  const cell = JSON.parse(read.lines.map(line => line.text).join('\n'));
  assert.equal(cell.kind, 'missing');
  assert.deepEqual(cell.comments.map(({ kind, text, id, parentId, resolved }) => ({ kind, text, id, parentId, resolved })), [
    { kind: 'threaded', text: 'Main', id: threadId, parentId: undefined, resolved: true },
    { kind: 'threaded', text: 'Reply', id: replyId, parentId: threadId, resolved: undefined },
  ]);
  const note = await service.readResource({ ...args, resourceUri: noteUri });
  assert.deepEqual(JSON.parse(note.lines.map(line => line.text).join('\n')).comments, [{ kind: 'note', text, author: '作者' }]);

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

test('workbooks emit conditional warnings, verify comment-only VML and empty drawings, extend merge bounds, and preserve fills and anchored images', async t => {
  const plainBytes = workbookMetadataFixture('<c r="A1" t="inlineStr"><is><t>Hello</t></is></c>');
  const plain = await readXlsxWorkbook(plainBytes, {});
  assert.deepEqual(plain.warnings, []);

  const emptyDrawingFiles = drawingFixture('');
  const emptyRes = await readXlsxWorkbook(Buffer.from(zipSync(emptyDrawingFiles)), {});
  assert.equal(emptyRes.book.sheets[0].objects[0].coverage, 'empty');
  assert.deepEqual(emptyRes.warnings, []);
  assert.doesNotMatch(projectWorkbook(emptyRes.book).lines[0], /objects not interpreted/);

  const stylesXml = `<styleSheet xmlns="${sheet}">
    <fills count="3">
      <fill><patternFill patternType="none"/></fill>
      <fill><patternFill patternType="gray125"/></fill>
      <fill><patternFill patternType="solid"><fgColor rgb="FFFFCC00"/></patternFill></fill>
    </fills>
    <cellXfs count="2">
      <xf numFmtId="0" fontId="0" fillId="0"/>
      <xf numFmtId="0" fontId="0" fillId="2" applyFill="1"/>
    </cellXfs>
  </styleSheet>`;
  const longComment = 'C'.repeat(240);
  const vmlXml = `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">
    <v:shape id="s1"><x:ClientData ObjectType="Note"><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape>
  </xml>`;
  const richFiles = unzipSync(workbookMetadataFixture(
    '<c r="A1" s="1" t="inlineStr"><is><t>Booth</t></is></c><c r="B1" t="inlineStr"><is><t>Right</t></is></c>',
    [['styles', 'styles.xml']],
    {
      'xl/styles.xml': ['styles', stylesXml],
      'xl/comments1.xml': ['comments', `<comments xmlns="${sheet}"><authors><author>Ed</author></authors><commentList><comment ref="A1" authorId="0"><text><t>${longComment}</t></text></comment></commentList></comments>`],
    },
  ));
  richFiles['xl/drawings/vmlDrawing1.vml'] = Buffer.from(vmlXml);
  richFiles['xl/drawings/drawing1.xml'] = Buffer.from(`<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${office}">
    <xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:row>0</xdr:row></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:row>1</xdr:row></xdr:to>
      <xdr:sp><xdr:txBody><a:p><a:r><a:t>Banner note</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:twoCellAnchor>
    <xdr:oneCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:row>7</xdr:row></xdr:from>
      <xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Signature"/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rImg1"/></xdr:blipFill></xdr:pic></xdr:oneCellAnchor>
  </xdr:wsDr>`);
  richFiles['xl/drawings/_rels/drawing1.xml.rels'] = Buffer.from(`<Relationships xmlns="${packageRels}"><Relationship Id="rImg1" Type="${office}/image" Target="../media/sig.png"/></Relationships>`);
  richFiles['xl/worksheets/_rels/sheet1.xml.rels'] = Buffer.from(`<Relationships xmlns="${packageRels}">
    <Relationship Id="rCmt" Type="${office}/comments" Target="../comments1.xml"/>
    <Relationship Id="rVml" Type="${office}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>
    <Relationship Id="rDrw" Type="${office}/drawing" Target="../drawings/drawing1.xml"/>
  </Relationships>`);
  richFiles['xl/worksheets/sheet1.xml'] = Buffer.from(Buffer.from(richFiles['xl/worksheets/sheet1.xml']).toString()
    .replace('</worksheet>', '<mergeCells><mergeCell ref="B1:D2"/></mergeCells><drawing r:id="rDrw"/><legacyDrawing r:id="rVml"/></worksheet>')
    .replace('<worksheet ', `<worksheet xmlns:r="${office}" `));

  const richBytes = Buffer.from(zipSync(richFiles));
  const rich = await readXlsxWorkbook(richBytes, {});
  const ws = rich.book.sheets[0];
  assert.equal(ws.contentRange, 'A1:D2');
  assert.equal(ws.cells.find(c => c.address === 'A1').fill, '#FFCC00');
  assert.equal(ws.objects.find(o => o.type === 'legacyDrawing').coverage, 'interpreted-via-comments');
  assert.equal(ws.objects.find(o => o.type === 'drawing').coverage, 'shape-text-and-picture-anchors');
  assert.equal(ws.objects.find(o => o.type === 'drawing').drawing.pictures[0].range, 'F8');
  assert.equal(ws.objects.find(o => o.type === 'drawing').drawing.pictures[0].target, 'xl/media/sig.png');
  assert.ok(!rich.warnings.some(w => w.includes('Formula caches')));

  const projected = projectWorkbook(rich.book);
  assert.doesNotMatch(projected.lines[0], /legacyDrawing/);
  assert.doesNotMatch(projected.lines[0], /objects.*interpreted/);
  assert.match(projected.lines[0], /A1:D2/);
  assert.ok(projected.lines.some(line => line.includes(' · F8 · name "Signature"]')));
  assert.ok(projected.lines.some(line => line.includes('…[+124 chars meta/sheets/1/cells/A1.json]')));
  assert.ok(projected.warnings.some(warning => warning.startsWith('Long cells')));

  const md = exportWorkbookPortable(rich.book, {}, 'markdown');
  const html = exportWorkbookPortable(rich.book, {}, 'html');
  assert.match(md, /Banner note/);
  assert.match(html, /Banner note/);
  assert.match(html, /background-color:#FFCC00/);

  const workspace = await workspaceTemporary('docio-xlsx-step5-');
  const service = new DocumentService({}, { workspace });
  t.after(async () => {
    await service.close();
    await rm(workspace, { recursive: true, force: true });
  });
  const args = { source: memorySource('rich.xlsx', richBytes), format: 'xlsx' };
  const root = await service.readResource(args);
  const f8 = await service.readResource({ ...args, resourceUri: resourceUri(root.source.mount, 'meta/sheets/1/cells/F8.json') });
  const f8Data = JSON.parse(f8.lines.map(l => l.text).join('\n'));
  assert.equal(f8Data.kind, 'missing');
  assert.equal(f8Data.anchoredImages.length, 1);
  assert.equal(f8Data.anchoredImages[0].name, 'Signature');
});

test('XLSX embedded charts project cached OOXML series data and preserve no-cache diagnostics', async () => {
  const xdr = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
  const a = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const c = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
  const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const cachedChart = `<c:chartSpace xmlns:c="${c}" xmlns:a="${a}"><c:chart>`
    + `<c:title><c:tx><c:rich><a:p><a:r><a:t>Quarterly Revenue</a:t></a:r></a:p></c:rich></c:tx></c:title>`
    + `<c:plotArea><c:barChart><c:ser><c:tx><c:v>North</c:v></c:tx>`
    + `<c:cat><c:strRef><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt></c:strCache></c:strRef></c:cat>`
    + `<c:val><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>100</c:v></c:pt><c:pt idx="1"><c:v>150</c:v></c:pt></c:numCache></c:numRef></c:val>`
    + `</c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
  const uncachedChart = `<c:chartSpace xmlns:c="${c}" xmlns:a="${a}"><c:chart>`
    + `<c:title><c:tx><c:rich><a:p><a:r><a:t>Empty Cache Chart</a:t></a:r></a:p></c:rich></c:tx></c:title>`
    + `<c:plotArea><c:barChart><c:ser><c:tx><c:v>South</c:v></c:tx><c:val><c:numRef><c:f>Sheet1!B2:B3</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
  const drawing = `<xdr:wsDr xmlns:xdr="${xdr}" xmlns:a="${a}" xmlns:c="${c}" xmlns:r="${r}">`
    + `<xdr:twoCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>`
    + `<xdr:to><xdr:col>11</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>14</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>`
    + `<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>`
    + `<xdr:xfrm/><a:graphic><a:graphicData><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`
    + `<xdr:oneCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>16</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>`
    + `<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="Chart 2"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>`
    + `<xdr:xfrm/><a:graphic><a:graphicData><c:chart r:id="rId2"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>`
    + `</xdr:wsDr>`;
  const drawingRels = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
    + `<Relationship Id="rId1" Type="${r}/chart" Target="../charts/chart1.xml"/>`
    + `<Relationship Id="rId2" Type="${r}/chart" Target="../charts/chart2.xml"/>`
    + `</Relationships>`;
  const sheetRels = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
    + `<Relationship Id="rId1" Type="${r}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`;
  const sheetXml = `<worksheet xmlns="${sheet}" xmlns:r="${r}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><drawing r:id="rId1"/></worksheet>`;
  const bytes = Buffer.from(zipSync({
    '[Content_Types].xml': strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
      + `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`
      + `<Default Extension="xml" ContentType="application/xml"/>`
      + `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>`
      + `</Types>`),
    '_rels/.rels': strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${r}/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
    'xl/workbook.xml': strToU8(`<workbook xmlns="${sheet}" xmlns:r="${r}"><sheets><sheet name="Summary" sheetId="1" r:id="rId1"/></sheets></workbook>`),
    'xl/_rels/workbook.xml.rels': strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${r}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`),
    'xl/worksheets/sheet1.xml': strToU8(sheetXml),
    'xl/worksheets/_rels/sheet1.xml.rels': strToU8(sheetRels),
    'xl/drawings/drawing1.xml': strToU8(drawing),
    'xl/drawings/_rels/drawing1.xml.rels': strToU8(drawingRels),
    'xl/charts/chart1.xml': strToU8(cachedChart),
    'xl/charts/chart2.xml': strToU8(uncachedChart),
  }));
  const parsed = await readXlsxWorkbook(bytes, {});
  const drawingObj = parsed.book.sheets[0].objects[0];
  assert.equal(drawingObj.coverage, 'partial-drawing');
  assert.equal(drawingObj.drawing.charts.length, 2);
  assert.deepEqual(drawingObj.drawing.charts[0].columns, ['', 'North']);
  assert.deepEqual(drawingObj.drawing.charts[0].rows, [['Q1', '100'], ['Q2', '150']]);
  assert.equal(drawingObj.drawing.charts[1].rows, undefined);
  const projected = projectWorkbook(parsed.book);
  assert.ok(projected.lines.includes('[Chart 1 E2:K14 "Quarterly Revenue"; bar; cached values]'));
  assert.ok(projected.lines.includes('| Category | North |'));
  assert.ok(projected.lines.includes('| Q1 | 100 |'));
  assert.ok(projected.lines.includes('[Chart 2 E17 "Empty Cache Chart"; no cached chart values; refs: Sheet1!B2:B3]'));
  const withSize = unzipSync(bytes);
  withSize['xl/drawings/drawing1.xml'] = strToU8(drawing.replace('</xdr:from><xdr:graphicFrame>',
    '</xdr:from><xdr:ext cx="5400000" cy="2700000"/><xdr:graphicFrame>'));
  const sized = (await readXlsxWorkbook(Buffer.from(zipSync(withSize)), {})).book;
  const other = { ...withSize, 'xl/charts/chart1.xml': strToU8('<chart>' + 'x'.repeat(4_200_000) + '</chart>') };
  const sub = await readXlsxWorkbook(Buffer.from(zipSync(other)), {}, { sheet: 'Summary', range: 'E17:E18' });
  const subset = sub.book.sheets[0].objects[0].drawing;
  assert.equal(subset.inventory.outsideSelection, 1);
  assert.deepEqual(subset.charts.map(item => [item.sourceOrder, item.range]), [[2, 'E17']]);
  await assert.rejects(readXlsxWorkbook(Buffer.from(zipSync(other)), {}), { code: 'DOCUMENT_TOO_LARGE' });
  const second = sized.sheets[0].objects[0].drawing.charts[1];
  assert.equal(second.range, 'E17');
  assert.equal(second.previewRange, 'E17:N32');
  const projection = projectWorkbook(sized);
  assert.doesNotMatch(projection.text, /image\.png/u);
  const [preview] = projection.sheets[0].drawingPreviews;
  assert.deepEqual(preview, { estimated: true, route: 'sheets/1/ranges/E17:N32/image.png', line: preview.line });
  assert.match(projection.lines[preview.line - 1], /Chart 2/u);
  assert.equal(projectWorkbook(sized, { maxRangeCells: 10 }).sheets[0].drawingPreviews, undefined);
  const md = exportWorkbookPortable(parsed.book, {}, 'markdown');
  const html = exportWorkbookPortable(parsed.book, {}, 'html');
  assert.match(md, /### Quarterly Revenue \(E2:K14\)/);
  assert.match(md, /\| Q2 \| 150 \|/);
  assert.match(html, /<figcaption>Quarterly Revenue<\/figcaption>/);
});

test('worksheet connections resolve explicit sites in one drawing scope and suppress hidden endpoints', async () => {
  const anchor = body => `<xdr:absoluteAnchor>${body}</xdr:absoluteAnchor>`;
  const node = (id, hidden = 0) => anchor(`<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="${id}" hidden="${hidden}"/></xdr:nvSpPr>
    <xdr:txBody><a:p><a:r><a:t>Title${id}</a:t></a:r></a:p></xdr:txBody></xdr:sp>`);
  const link = anchor(`<xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="3"/><xdr:cNvCxnSpPr>
    <a:stCxn id="1" idx="2"/><a:endCxn id="2" idx="0"/></xdr:cNvCxnSpPr></xdr:nvCxnSpPr>
    <xdr:spPr><a:ln><a:tailEnd type="triangle"/></a:ln></xdr:spPr></xdr:cxnSp>`);
  const { book } = await readXlsxWorkbook(Buffer.from(zipSync(drawingFixture(node(1) + link + node(2, 1)))), {});
  const visible = projectWorkbook(book).text;
  assert.match(visible, /unresolved connectors/u);
  assert.doesNotMatch(visible, /Title2/u);
  const all = projectWorkbook(book, { content: 'all' }).text;
  assert.match(all, /n1\["Title1"\] --> n2\["Title2 · hidden"\]/u);
  assert.doesNotMatch(all, /#1|#2/u);
  assert.match(all, /Title2/u);
});

test('drawing targets retain the same worksheet-level figure number on cropped XLSX reads', async () => {
  const pic = (id, col) => `<xdr:oneCellAnchor>
    <xdr:from><xdr:col>${col}</xdr:col><xdr:row>0</xdr:row></xdr:from>
    <xdr:ext cx="40000" cy="50000"/>
    <xdr:pic><xdr:blipFill><a:blip xmlns:r="${office}" r:embed="p${id}"/></xdr:blipFill></xdr:pic>
    </xdr:oneCellAnchor>`;
  const files = drawingFixture(pic(1, 0) + pic(2, 2) + pic(1, 3));
  const png = id => docPicfPngFixture({ width: id + 1 }).payload;
  files['xl/metadata/_rels/drawing.data.rels'] = Buffer.from(`<Relationships xmlns="${packageRels}">
    <Relationship Id="p1" Type="${office}/image" Target="../images/a.png"/>
    <Relationship Id="p2" Type="${office}/image" Target="../images/b.png"/></Relationships>`);
  files['xl/images/a.png'] = png(1);
  files['xl/images/b.png'] = png(2);
  const bytes = Buffer.from(zipSync(files));
  for (const [range, expected] of [['C1', [2]], ['A1', [1]], ['D1', [1]], ['A1:D1', [1, 2]]]) {
    const { mediaImages, mediaImageFiles } = await readXlsxWorkbook(bytes, DEFAULT_CONFIG, { sheet: 'Data', range });
    assert.deepEqual(mediaImages.map(entry => entry.figureId), expected);
    for (const entry of mediaImages) assert.deepEqual(mediaImageFiles.get(entry.file), png(entry.figureId));
  }
});

test('drawing mc:AlternateContent selects fallback pictures including EMF metafiles, and comment VML ignores empty v:imagedata placeholders', async () => {
  const packageRels = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const xdr = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
  const a = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
  const xdr14 = 'http://schemas.microsoft.com/office/excel/2010/spreadsheetDrawing';
  const ss = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

  // Minimal valid EMF (EMR_HEADER 108 bytes + EMR_EOF 20 bytes = 128 bytes)
  const emf = Buffer.alloc(128);
  emf.writeUInt32LE(1, 0);          // EMR_HEADER
  emf.writeUInt32LE(108, 4);        // nSize
  emf.writeInt32LE(0, 8);           // rclBounds.left
  emf.writeInt32LE(0, 12);          // rclBounds.top
  emf.writeInt32LE(64, 16);         // rclBounds.right
  emf.writeInt32LE(32, 20);         // rclBounds.bottom
  emf.writeInt32LE(0, 24);          // rclFrame.left
  emf.writeInt32LE(0, 28);          // rclFrame.top
  emf.writeInt32LE(1693, 32);       // rclFrame.right (0.01mm)
  emf.writeInt32LE(847, 36);        // rclFrame.bottom
  emf.write(' EMF', 40, 'latin1');  // dSignature
  emf.writeUInt32LE(0x00010000, 44);// nVersion
  emf.writeUInt32LE(128, 48);       // nBytes
  emf.writeUInt32LE(2, 52);         // nRecords
  emf.writeUInt16LE(1, 56);         // nHandles
  emf.writeUInt32LE(1024, 72);      // szlDevice.cx
  emf.writeUInt32LE(768, 76);       // szlDevice.cy
  emf.writeUInt32LE(320, 80);       // szlMillimeters.cx
  emf.writeUInt32LE(240, 84);       // szlMillimeters.cy
  emf.writeUInt32LE(14, 108);       // EMR_EOF
  emf.writeUInt32LE(20, 112);       // nSize
  emf.writeUInt32LE(20, 124);       // nSizeLast

  const files = unzipSync(workbookMetadataFixture(
    '<c r="A1" t="inlineStr"><is><t>Signer</t></is></c><c r="B1" t="inlineStr"><is><t/></is></c>',
    [],
    {
      'xl/comments1.xml': ['comments', `<comments xmlns="${ss}"><authors><author>Reviewer</author></authors>`
        + '<commentList><comment ref="A1" authorId="0"><text><t>Check signature</t></text></comment></commentList></comments>'],
    },
  ));
  files['xl/worksheets/sheet1.xml'] = Buffer.from(Buffer.from(files['xl/worksheets/sheet1.xml']).toString()
    .replace('</worksheet>', '<mergeCells><mergeCell ref="A1:B1"/></mergeCells><drawing r:id="rDrw"/><legacyDrawing r:id="rVml"/></worksheet>')
    .replace('<worksheet ', `<worksheet xmlns:r="${office}" `));
  files['xl/drawings/vmlDrawing1.vml'] = Buffer.from(
    '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">'
    + '<v:shape id="_x0000_s1025" type="#_x0000_t202"><v:imagedata o:title=""/>'
    + '<x:ClientData ObjectType="Note"><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>',
  );
  files['xl/drawings/drawing1.xml'] = Buffer.from(
    `<xdr:wsDr xmlns:xdr="${xdr}" xmlns:a="${a}" xmlns:r="${office}"><xdr:twoCellAnchor>`
    + '<xdr:from><xdr:col>1</xdr:col><xdr:row>1</xdr:row></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:row>1</xdr:row></xdr:to>'
    + `<mc:AlternateContent xmlns:mc="${mc}"><mc:Choice xmlns:xdr14="${xdr14}" Requires="xdr14">`
    + '<xdr:contentPart r:id="rInk1"/></mc:Choice><mc:Fallback>'
    + '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="6" name="Ink 1"/><xdr:cNvPicPr/></xdr:nvPicPr>'
    + '<xdr:blipFill><a:blip r:embed="rEmf1"/></xdr:blipFill><xdr:spPr/></xdr:pic>'
    + '</mc:Fallback></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>',
  );
  files['xl/drawings/_rels/drawing1.xml.rels'] = Buffer.from(
    `<Relationships xmlns="${packageRels}">`
    + `<Relationship Id="rInk1" Type="${office}/customXml" Target="../ink/ink1.xml"/>`
    + `<Relationship Id="rEmf1" Type="${office}/image" Target="../media/ink1.emf"/></Relationships>`,
  );
  files['xl/media/ink1.emf'] = emf;
  files['xl/ink/ink1.xml'] = Buffer.from('<ink/>');
  files['xl/worksheets/_rels/sheet1.xml.rels'] = Buffer.from(
    `<Relationships xmlns="${packageRels}">`
    + `<Relationship Id="rCmt" Type="${office}/comments" Target="../comments1.xml"/>`
    + `<Relationship Id="rVml" Type="${office}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>`
    + `<Relationship Id="rDrw" Type="${office}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
  );

  const parsed = await readXlsxWorkbook(Buffer.from(zipSync(files)), DEFAULT_CONFIG);
  const ws = parsed.book.sheets[0];
  assert.equal(ws.objects.find(o => o.type === 'legacyDrawing').coverage, 'interpreted-via-comments');
  assert.equal(ws.objects.find(o => o.type === 'drawing').coverage, 'picture-anchors');
  assert.equal(ws.objects.find(o => o.type === 'drawing').drawing.pictures.length, 1);
  assert.equal(ws.objects.find(o => o.type === 'drawing').drawing.pictures[0].range, 'B2');
  assert.equal(ws.objects.find(o => o.type === 'drawing').drawing.pictures[0].figureRoute, 'sheets/1/figures/1/image.png');
  assert.equal(parsed.mediaImages.length, 1);
  assert.equal(parsed.mediaImages[0].mimeType, 'image/png');
  assert.equal(ws.cells.find(c => c.address === 'B1').mergeWarning, undefined);
  const projected = projectWorkbook(parsed.book);
  assert.equal(projected.alerts.find(a => a.code === 'GRID_MERGED_FOLLOWERS'), undefined);
  assert.doesNotMatch(projected.lines[0], /legacyDrawing|uninterpreted/);
});
