import assert from 'node:assert/strict';
import { utimes, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import test, { suite } from 'node:test';
import { assertSupportedJsonSchema, validateJsonSchemaValue } from '@deepseek-ai/dsh-tools';
import { ToolExecutionPipeline } from '@deepseek-ai/dsh-tools/pipeline';
import { strToU8, zipSync } from 'fflate';
import { assertDocioRead } from '../dist/contracts.js';
import { hostHarness, makePdf, makeXlsx, sessionHostHarness } from './host-document-fixture.js';
import { pdfDocumentBytes } from './pdf-native-fixture.js';
import { suiteConcurrency } from './helpers/worker-pool.js';

function makeRichXlsx({ rowCount = 4 } = {}) {
  const rows = [];
  for (let r = 1; r <= rowCount; r++) {
    const label = r === 1 ? 'Alpha, "quoted" {=literal}' : `Row ${r}`;
    rows.push(
      `<row r="${r}">`
      + `<c r="A${r}" t="inlineStr"><is><t>${label.replaceAll('&', '&amp;').replaceAll('"', '&quot;')}</t></is></c>`
      + `<c r="B${r}"><v>${r * 10}</v></c>`
      + `<c r="C${r}"><f>B${r}*2.5</f><v>${r * 25}</v></c>`
      + `<c r="D${r}" t="b"><v>${r % 2}</v></c>`
      + `</row>`,
    );
  }
  return Buffer.from(zipSync({
    '[Content_Types].xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
      + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
      + '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
      + '</Types>',
    ),
    '_rels/.rels': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
      + '</Relationships>',
    ),
    'xl/workbook.xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
      + '<sheets><sheet name="Sales" sheetId="1" r:id="rId1"/><sheet name="Lookup" sheetId="2" r:id="rId2"/></sheets></workbook>',
    ),
    'xl/_rels/workbook.xml.rels': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
      + '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'
      + '</Relationships>',
    ),
    'xl/worksheets/sheet1.xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
      + `<sheetData>${rows.join('')}</sheetData>`
      + '<mergeCells count="1"><mergeCell ref="E1:F1"/></mergeCells>'
      + '</worksheet>',
    ),
    'xl/worksheets/sheet2.xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
      + '<row r="1"><c r="A1" t="inlineStr"><is><t>Key</t></is></c><c r="B1"><v>42</v></c></row>'
      + '</sheetData></worksheet>',
    ),
  }));
}

function makeDocxWithTable() {
  const relsNs = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const docRel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const tableRows = [['Metric', 'Q1'], ['Revenue', '125']].map(
    row => `<w:tr>${row.map(c => `<w:tc><w:p><w:r><w:t>${c}</w:t></w:r></w:p></w:tc>`).join('')}</w:tr>`,
  ).join('');
  return Buffer.from(zipSync({
    '[Content_Types].xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'
      + '</Types>',
    ),
    '_rels/.rels': strToU8(
      `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${relsNs}">`
      + `<Relationship Id="rId1" Type="${docRel}/officeDocument" Target="word/document.xml"/></Relationships>`,
    ),
    'word/_rels/document.xml.rels': strToU8(
      `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${relsNs}">`
      + `<Relationship Id="rIdHdr" Type="${docRel}/header" Target="header1.xml"/></Relationships>`,
    ),
    'word/header1.xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Confidential Header</w:t></w:r></w:p></w:hdr>',
    ),
    'word/document.xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${docRel}">`
      + `<w:body><w:p><w:r><w:t>Summary</w:t></w:r></w:p><w:tbl>${tableRows}</w:tbl>`
      + '<w:sectPr><w:headerReference w:type="default" r:id="rIdHdr"/></w:sectPr></w:body></w:document>',
    ),
  }));
}

suite('PTC ergonomics, session safety, and SDK contracts', { concurrency: suiteConcurrency(3) }, () => {

test('all three tools expose flat, compact output schemas without top-level oneOf', async t => {
  const h = await hostHarness(t);
  let totalOutBytes = 0;
  for (const name of ['read', 'read_image', 'export']) {
    const tool = h.ctx.tools.get(name, h.agent);
    assert.ok(tool, `missing tool ${name}`);
    assertSupportedJsonSchema(tool.parameters);
    assertSupportedJsonSchema(tool.output.schema);
    assert.equal('oneOf' in tool.output.schema, false, `${name} output.schema must not use top-level oneOf`);
    totalOutBytes += Buffer.byteLength(JSON.stringify(tool.output.schema));
  }
  assert.ok(totalOutBytes < 11000, `combined output.schema JSON too large: ${totalOutBytes} bytes`);

  // Verify ordinary image & document image both validate against flat read_image output.schema
  await writeFile(join(h.directory, 'pixel.png'), await makePdf(['One']).then(async () => {
    const sharp = (await import('sharp')).default;
    return sharp({ create: { width: 8, height: 8, channels: 3, background: '#336699' } }).png().toBuffer();
  }));
  await writeFile(join(h.directory, 'page.pdf'), await makePdf(['Visual']));
  const imageSchema = h.ctx.tools.get('read_image', h.agent).output.schema;
  const ordinaryImg = await h.programCall('read_image', { file_path: 'pixel.png' });
  assert.equal(ordinaryImg.isError, false, JSON.stringify(ordinaryImg.error));
  assert.deepEqual(validateJsonSchemaValue(imageSchema, ordinaryImg.value), []);
  const docImg = await h.programCall('read_image', { file_path: 'page.pdf', pages: '1' });
  assert.equal(docImg.isError, false, JSON.stringify(docImg.error));
  assert.deepEqual(validateJsonSchemaValue(imageSchema, docImg.value), []);
});

test('all document read shapes, read_image, and export expose root URI, unit coordinates, and note.message', async t => {
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'plain.txt'), 'first\nsecond\n');
  await writeFile(join(h.directory, 'deck.pdf'), pdfDocumentBytes([['Heading One', 'Alpha'], [], ['Heading Three', 'Gamma']]));
  await writeFile(join(h.directory, 'memo.docx'), makeDocxWithTable());

  const plain = await h.programCall('read', { file_path: 'plain.txt' });
  assert.equal(plain.value.root, undefined);

  for (const args of [
    { file_path: 'deck.pdf' },
    { file_path: 'deck.pdf', pages: '1' },
    { file_path: 'deck.pdf', pages: '1,3' },
    { file_path: 'deck.pdf', lines: '1-2' },
    { file_path: 'deck.pdf', lines: '1-', limit: 2 },
    { file_path: 'deck.pdf', find: 'Alpha' },
    { file_path: 'deck.pdf', find: { regex: 'Alpha|Gamma' } },
    { file_path: 'deck.pdf', view: 'outline' },
  ]) {
    const res = await h.programCall('read', args);
    assert.equal(res.isError, false, `${JSON.stringify(args)}: ${JSON.stringify(res.error)}`);
    assertDocioRead(res.value);
    assert.match(res.value.root, /^docio:\/\/deck\.pdf(?:\/versions\/\d+)?$/u, JSON.stringify(args));
    assert.ok(res.value.lines.length >= 1, JSON.stringify(args));
    for (const line of res.value.lines) {
      assert.equal(line.unit?.kind, 'page', `${JSON.stringify(args)} line ${line.number}`);
      assert.ok(Number.isInteger(line.unit?.index) && line.unit.index >= 1);
    }
    const indexRes = await h.programCall('read', { file_path: `${res.value.root}/index.txt` });
    assert.equal(indexRes.isError, false, JSON.stringify(indexRes.error));
  }

  // Single-leaf and multi-leaf notes carry actionable message text
  const docxRead = await h.programCall('read', { file_path: 'memo.docx' });
  assert.equal(docxRead.isError, false);
  const storyNote = docxRead.value.notes.find(n => n.code === 'WORD_EXTERNAL_STORIES');
  assert.ok(storyNote?.message && storyNote.message.length > 10, JSON.stringify(docxRead.value.notes));

  const pdfScanNotes = await h.programCall('read', { file_path: 'deck.pdf' });
  const noTextNote = pdfScanNotes.value.notes.find(n => n.code === 'PDF_NO_NATIVE_TEXT');
  assert.match(noTextNote?.message ?? '', /No extractable text.*read_image/u);

  const exported = await h.programCall('export', { file_path: 'deck.pdf', format: 'markdown', output: 'out.md' });
  assert.equal(exported.isError, false, JSON.stringify(exported.error));
  assert.match(exported.value.root, /^docio:\/\/deck\.pdf\/versions\/\d+$/u);
  const exportNoText = exported.value.notes.find(n => n.code === 'PDF_NO_NATIVE_TEXT');
  assert.match(exportNoText?.message ?? '', /No extractable text/u);
});

test('PTC inner calls do not swallow workspace disk change notices or emit spurious notices in fresh live sessions', async t => {
  const s = await sessionHostHarness(t, { logged: true });
  const nestedFor = agent => new ToolExecutionPipeline(s.ctx, { get: name => s.ctx.tools.get(name, agent) });
  let seq = 0;
  const programRead = async (agent, file_path) => {
    const pipe = nestedFor(agent);
    const p = await pipe.prepare({
      name: 'read', arguments: { file_path }, agent,
      callId: `ptc:${++seq}`, rootCallId: 'run', parent: { token: {}, host: undefined },
      signal: new AbortController().signal,
    });
    const out = p.kind === 'dispatch' ? await pipe.dispatch(p.exec) : p;
    return pipe.complete(p.exec, out);
  };

  // Case 1a: Resumed session with prior logged v1 read: PTC inner read on v2 does not suppress later Native change notice
  const fileA = join(s.workspace, 'changing-a.xlsx');
  await writeFile(fileA, makeXlsx({ cachedB1: '10' }));
  const resumed = s.makeAgent('resumed-session');
  await s.callTool(resumed, 'read', { file_path: 'changing-a.xlsx' });

  await writeFile(fileA, makeXlsx({ cachedB1: '555' }));
  const later = new Date(Date.now() + 5000);
  await utimes(fileA, later, later);

  const ptcV2 = await programRead(resumed, 'changing-a.xlsx');
  assert.equal(ptcV2.isError, false);
  assert.equal(ptcV2.value.sourceChanged, true);
  assert.equal(ptcV2.value.versionHistoryHelp, true);

  const nativeAfterPtc = await s.execute(resumed, 'read', { file_path: 'changing-a.xlsx' });
  assert.equal(nativeAfterPtc.res.isError, false);
  assert.equal(nativeAfterPtc.res.value.sourceChanged, true);
  assert.match(nativeAfterPtc.text, /\(Note: The document content has changed\)/u);

  // Case 1b: Workspace registry notice must NOT be consumed by a PTC sub-call
  const fileReg = join(s.workspace, 'changing-reg.xlsx');
  await writeFile(fileReg, makeXlsx({ cachedB1: '1' }));
  const writer = s.makeAgent('writer-session');
  await s.callTool(writer, 'read', { file_path: 'changing-reg.xlsx' });
  await writeFile(fileReg, makeXlsx({ cachedB1: '2' }));
  await utimes(fileReg, later, later);

  const memorySession = {
    header: { id: 'memory-session', cwd: s.workspace },
    requestHeader: () => ({ config: { provider: 'test', model: 'vision' } }),
  };
  const memoryAgent = s.makeAgent('memory-session', memorySession);
  const ptcReg = await programRead(memoryAgent, 'changing-reg.xlsx');
  assert.equal(ptcReg.isError, false);
  assert.equal(ptcReg.value.sourceChanged, true);
  const nativeAfterReg = await s.execute(memoryAgent, 'read', { file_path: 'changing-reg.xlsx' });
  assert.equal(nativeAfterReg.res.isError, false);
  assert.equal(nativeAfterReg.res.value.sourceChanged, true);
  assert.match(nativeAfterReg.text, /\(Note: The document content has changed\)/u);

  // Case 2: Brand-new live session (with logged user message) suppresses stale cross-session change notice in PTC too
  const fileB = join(s.workspace, 'changing-b.xlsx');
  await writeFile(fileB, makeXlsx({ cachedB1: '10' }));
  await s.callTool(writer, 'read', { file_path: 'changing-b.xlsx' });
  await writeFile(fileB, makeXlsx({ cachedB1: '777' }));
  await utimes(fileB, later, later);

  const freshLive = s.makeAgent('fresh-live-session');
  await writeFile(join(s.workspace, 'readme.txt'), 'hello\n');
  await s.callTool(freshLive, 'read', { file_path: 'readme.txt' });

  const ptcInFreshLive = await programRead(freshLive, 'changing-b.xlsx');
  assert.equal(ptcInFreshLive.isError, false);
  assert.equal(ptcInFreshLive.value.sourceChanged, undefined);
});

test('default reads follow DSH readMaxBytes (50 KiB) while explicit documentReadBytes paginates both modes', async t => {
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'wide.xlsx'), makeRichXlsx({ rowCount: 450 }));

  const nativeRes = await h.call('read', { file_path: 'wide.xlsx' });
  assert.equal(nativeRes.isError, false);
  assert.equal(nativeRes.value.window.next, null, 'Default read should follow DSH 50 KiB readMaxBytes without artificial 16 KiB split');
  assert.ok(nativeRes.value.lines.length >= 450);

  const ptcRes = await h.programCall('read', { file_path: 'wide.xlsx' });
  assert.equal(ptcRes.isError, false);
  assert.equal(ptcRes.value.window.next, null);
  assert.ok(ptcRes.value.lines.length >= 450);

  // An explicitly configured documentReadBytes budget is respected.
  const cappedHost = await hostHarness(t, { config: { documentReadBytes: 8192 } });
  await writeFile(join(cappedHost.directory, 'wide.xlsx'), makeRichXlsx({ rowCount: 450 }));
  const cappedPtc = await cappedHost.programCall('read', { file_path: 'wide.xlsx' });
  assert.equal(cappedPtc.isError, false);
  assert.notEqual(cappedPtc.value.window.next, null, 'Explicitly lowered documentReadBytes must be preserved');
});

test('cells=true attaches typed StructuredCell records across workbooks, searches, continuations, and Word tables', async t => {
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'data.xlsx'), makeRichXlsx({ rowCount: 3 }));
  await writeFile(join(h.directory, 'table.docx'), makeDocxWithTable());

  const outlineConflict = await h.programCall('read', { file_path: 'data.xlsx', view: 'outline', cells: true });
  assert.equal(outlineConflict.isError, true);
  assert.equal(outlineConflict.error.info.code, 'INVALID_ARGS');

  const sheet = await h.programCall('read', { file_path: 'data.xlsx', range: 'Sales!A1:F3', cells: true });
  assert.equal(sheet.isError, false, JSON.stringify(sheet.error));
  assertDocioRead(sheet.value);
  const dataLines = sheet.value.lines.filter(l => l.cells);
  assert.equal(dataLines.length, 3);
  assert.deepEqual(dataLines[0].cells, [
    { ref: 'A1', row: 1, col: 1, value: 'Alpha, "quoted" {=literal}', kind: 'string' },
    { ref: 'B1', row: 1, col: 2, value: 10, kind: 'number' },
    { ref: 'C1', row: 1, col: 3, value: 25, kind: 'number', formula: 'B1*2.5' },
    { ref: 'D1', row: 1, col: 4, value: true, kind: 'boolean' },
    { ref: 'E1:F1', row: 1, col: 5, value: '', kind: 'blank' },
  ]);
  assert.equal(dataLines[1].cells[3].value, false);

  // Pagination preserves cells=true across both single-leaf and multi-leaf window.next
  for (const query of [
    { file_path: 'data.xlsx', range: 'Sales!A1:D3', cells: true, limit: 1 },
    { file_path: 'data.xlsx', range: '*', cells: true, limit: 2 },
  ]) {
    let args = query;
    const collected = [];
    while (args) {
      const page = await h.programCall('read', args);
      assert.equal(page.isError, false, JSON.stringify(page.error));
      assertDocioRead(page.value);
      for (const row of page.value.lines) {
        if (row.cells) collected.push(row.cells.map(c => [c.ref, c.value]));
      }
      args = page.value.window.next;
      if (args) assert.equal(args.cells, true);
    }
    assert.ok(collected.length >= 3, JSON.stringify(query));
  }

  // Search hit lines carry cells when cells=true
  const hitRes = await h.programCall('read', { file_path: 'data.xlsx', find: 'Row 2', cells: true });
  assert.equal(hitRes.isError, false, JSON.stringify(hitRes.error));
  assert.equal(hitRes.value.lines[0].cells?.[1]?.value, 20);

  // Standalone Word table resource supports cells=true
  const docRes = await h.programCall('read', { file_path: 'table.docx' });
  const tableRes = await h.programCall('read', { file_path: `${docRes.value.root}/tables/1`, cells: true });
  assert.equal(tableRes.isError, false, JSON.stringify(tableRes.error));
  const tableCellRows = tableRes.value.lines.filter(l => l.cells).map(l => l.cells.map(c => c.value));
  assert.deepEqual(tableCellRows, [['Metric', 'Q1'], ['Revenue', '125']]);
});

test('PTC read_image overview decouples panel count from maxImagesPerMessage', async t => {
  const h = await hostHarness(t, { attachmentConfig: { maxImagesPerMessage: 2 } });
  await writeFile(join(h.directory, 'six.pdf'), await makePdf(['P1', 'P2', 'P3', 'P4', 'P5', 'P6']));

  const nativeFail = await h.call('read_image', { file_path: 'six.pdf', pages: '1-6' });
  assert.equal(nativeFail.isError, true);
  assert.equal(nativeFail.error.info.code, 'DOCUMENT_TOO_LARGE');

  const ptcOverview = await h.programCall('read_image', { file_path: 'six.pdf', pages: '1-6' });
  assert.equal(ptcOverview.isError, false, JSON.stringify(ptcOverview.error));
  assert.equal(ptcOverview.content.filter(b => b.type === 'image').length, 1);
  assert.equal(ptcOverview.value.panels.length, 6);
});

});
