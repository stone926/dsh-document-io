import assert from 'node:assert/strict';
import test from 'node:test';
import { writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import sharp from 'sharp';
import { createUserMessage } from '@deepseek-ai/dsh-llm';
import { forkSession } from './session-fixture.js';
import { compileQuery } from '../dist/query/compile.js';
import { buildQueryViewPlan } from '../dist/query/plan.js';
import { renderExportText } from '../dist/presentation/export.js';
import { renderNavigation } from '../dist/presentation/navigation.js';
import { planSearch } from '../dist/presentation/search.js';
import { resolveAdapterCaps } from '../dist/config.js';
import { fixtureWorkbook } from '../scripts/fixture-workbook.mjs';
import { epubFixture } from './ebook-fixtures.js';
import { sessionHostHarness, hostHarness, makePptx } from './host-document-fixture.js';
import { pdfDocumentBytes } from './pdf-native-fixture.js';

const createLoggedHost = (t, configOverrides = {}, attachmentConfig = {}) => sessionHostHarness(t, { configOverrides, attachmentConfig, prefix: 'docio-pdd-', logged: true });

test('unit text leaves resolve to sibling images, keep their unit, and conflicts suggest valid query options', async t => {
  const png = await sharp({ create: { width: 64, height: 36, channels: 3, background: '#eebb44' } }).png().toBuffer();
  const sheetPng = await sharp({ create: { width: 80, height: 40, channels: 3, background: '#eebb44' } }).png().toBuffer();
  const provider = {
    generation: 'progressive-disclosure-images',
    async convert() { throw new Error('unexpected conversion'); },
    async renderImages(request, signal) {
      await request.source.read(signal, 10 * 1024 * 1024);
      if (request.extension === 'pptx') {
        return { dpi: request.dpi, pageCount: 15, missingFonts: [],
          images: (request.pages ?? [15]).map(page => ({ page, png, width: 64, height: 36 })) };
      }
      if (request.sheet && request.range) {
        return { dpi: request.dpi, pageCount: 2, missingFonts: [],
          images: [{ sheet: request.sheet, range: request.range, png: sheetPng, width: 80, height: 40 }] };
      }
      throw new Error('unexpected image request');
    },
  };
  const h = await hostHarness(t, { provider });
  await writeFile(join(h.directory, 'deck.pptx'), makePptx(Array.from({ length: 15 }, (_, i) => ({ text: 'Slide ' + (i + 1) }))));
  await writeFile(join(h.directory, 'book.xlsx'), fixtureWorkbook([
    { name: 'S1', rows: [{ cells: ['a', 1] }, { cells: ['b', 2] }] },
    { name: 'S2', rows: [{ cells: ['c', 3] }] },
  ]));
  await writeFile(join(h.directory, 'paper.pdf'), pdfDocumentBytes([['p1'], ['p2'], ['p3'], ['p4']]));
  for (const query of ['deck.pptx | pages 15', 'book.xlsx | range S1!A1:B1', 'paper.pdf | pages 4']) {
    const mounted = await h.call('read', { query });
    assert.equal(mounted.isError, false, JSON.stringify(mounted.error));
  }

  const slideImage = await h.call('read_image', { query: 'docio://deck.pptx/versions/1/slides/15/reading.txt', dpi: 150 });
  assert.equal(slideImage.isError, false, JSON.stringify(slideImage.error));
  assert.equal(slideImage.value.images.length, 1);
  assert.match(slideImage.value.images[0].resourceUri, /\/slides\/15\/image\.png$/u);
  assert.deepEqual(
    [slideImage.value.images[0].label.unitKind, slideImage.value.images[0].label.index, slideImage.value.images[0].label.total],
    ['slide', 15, 15],
  );
  assert.equal(slideImage.value.dpi, 150);

  const pageImage = await h.call('read_image', { query: 'docio://paper.pdf/versions/1/pages/4/reading.txt' });
  assert.equal(pageImage.isError, false, JSON.stringify(pageImage.error));
  assert.match(pageImage.value.images[0].resourceUri, /\/pages\/4\/image\.png$/u);
  assert.equal(pageImage.value.images[0].label.unitKind, 'page');
  assert.equal(pageImage.value.images[0].label.index, 4);

  const rangeImage = await h.call('read_image', { query: 'docio://book.xlsx/versions/1/sheets/1/ranges/A1:B1/reading.txt' });
  assert.equal(rangeImage.isError, false, JSON.stringify(rangeImage.error));
  assert.match(rangeImage.value.images[0].resourceUri, /\/sheets\/1\/ranges\/A1:B1\/image\.png$/u);
  assert.deepEqual([rangeImage.value.images[0].label.sheet, rangeImage.value.images[0].label.range], ['S1', 'A1:B1']);

  const notes = await h.call('read_image', { query: 'docio://deck.pptx/versions/1/slides/15/notes.txt', dpi: 120 });
  assert.equal(notes.isError, true);
  assert.equal(notes.error.info.code, 'INVALID_ARGS');
  assert.match(notes.error.message, /"docio:\/\/deck\.pptx\/versions\/1\/slides\/15\/notes\.txt" is a text resource, not an image/u);
  assert.match(notes.error.message, /"query":"docio:\/\/deck\.pptx\/versions\/1 \| pages 15"/u);
  assert.match(notes.error.message, /"dpi":120/u);

  const index = await h.call('read_image', { query: 'docio://deck.pptx/versions/1/index.txt' });
  assert.equal(index.isError, true);
  assert.match(index.error.message, /text resource, not an image/u);
  assert.match(index.error.message, /pages or range stage/u);
  assert.doesNotMatch(index.error.message, /read_image with \{"query":"docio:\/\/deck\.pptx\/versions\/1"\}/u);

  const caps = resolveAdapterCaps({});
  const compiled = compileQuery('docio://book.xlsx/versions/1/sheets/2/reading.txt | range AB36', { tool: 'read', caps });
  assert.equal(compiled.branches[0].path.text, 'docio://book.xlsx/versions/1/sheets/2/reading.txt');
  const plan = buildQueryViewPlan(compiled.branches[0]);
  assert.equal(plan.selector.kind, 'sheets');
  assert.equal(plan.selector.selections[0].range, 'AB36');

  const exported = await h.call('export', {
    query: 'docio://book.xlsx/versions/1/sheets/1/ranges/A1:B1/reading.txt | recalc | range S1!AA36:AB39',
    format: 'csv',
    output: 'chosen.csv',
    evidence: 'audit-dir',
  });
  assert.equal(exported.isError, true);
  assert.equal(exported.error.info.code, 'INVALID_ARGS');
  const message = exported.error.message;
  assert.match(message, /range cannot be combined with a leaf URI/u);
  assert.match(message, /"query":"docio:\/\/book\.xlsx\/versions\/1 \| recalc \| range /u);
  assert.match(message, /"format":"csv"/u);
  assert.match(message, /"output":"chosen\.csv"/u);
  assert.match(message, /"evidence":"audit-dir"/u);
  assert.match(message, /recalc/u);
  assert.match(message, /AA36:AB39/u);
});

test('hidden worksheet search coverage is disclosed even after body read in the same session', async t => {
  const { workspace, makeAgent, callTool } = await createLoggedHost(t);
  await writeFile(join(workspace, 'hidden.xlsx'), fixtureWorkbook([
    { name: 'Summary', rows: [{ cells: ['Revenue', 120] }, { cells: ['Cost', 40] }] },
    { name: 'Forecast', state: 'hidden', rows: [{ cells: ['Secret budget', 250] }] },
  ]));

  const agent = makeAgent('search-hidden');
  const body = await callTool(agent, 'read', { query: 'hidden.xlsx', limit: 2 });
  assert.equal(body.res.isError, false, body.text);

  const searchHidden = await callTool(agent, 'read', { query: 'hidden.xlsx | rg -Fi Forecast' });
  assert.equal(searchHidden.res.isError, false, searchHidden.text);
  assert.match(searchHidden.text, /Unsearched sheet\. Add the stage range "Forecast" to the query/u);

  const searchMissing = await callTool(agent, 'read', { query: 'hidden.xlsx | rg -Fi NonExistentKeyword' });
  assert.equal(searchMissing.res.isError, false, searchMissing.text);
  assert.match(searchMissing.text, /Searched 1\/2 sheets/u);
  assert.match(searchMissing.text, /1 outside scope · add stage all/u);
});

test('search results render unit headings in model-visible text and keep exact byte budgets', async () => {
  const root = 'docio://deck.pptx/versions/1';
  const reading = {
    resourceUri: `${root}/reading.txt`,
    root,
    route: 'reading.txt',
    source: { format: 'pptx', displayPath: 'deck.pptx', mount: 'deck.pptx', locationKind: 'slide', version: 1, versionRoot: root },
    facts: { quality: 'not-verified', unitTotal: 141 },
    totalLines: 5,
    lines: ['[Slide 1]', 'intro', '[Slide 138]', '1. 正则表达式匹配', 'details 正则表达式匹配'],
    units: {
      kind: 'slide',
      exact: false,
      total: 141,
      spans: [
        { unit: 1, startLine: 1, endLine: 2 },
        { unit: 138, startLine: 3, endLine: 5 },
      ],
    },
    headingStarts: new Set(),
    alerts: [],
    diagnosticsRoute: 'diagnostics.json',
  };
  const found = await planSearch(reading, { pattern: '正则表达式匹配', offset: 1, targetBytes: 16384, maxBytes: 51200 });
  const text = renderNavigation(found);
  assert.match(text, /\(slide 138\)\n4: 1\. 正则表达式匹配\n5: details 正则表达式匹配/u);
  assert.equal(text.match(/\(slide 138\)/g)?.length, 1);
});

test('exact workbook range delivers cell data on line 1 even with limit=1 and deduplicates formula legend across selections', async t => {
  const { workspace, makeAgent, callTool } = await createLoggedHost(t);
  await writeFile(join(workspace, 'calc.xlsx'), fixtureWorkbook([
    { name: 'Other', rows: [{ cells: ['A', 1] }] },
    {
      name: 'Model',
      rows: [
        { cells: ['Header', 'Val'] },
        { cells: ['Item', { formula: 'SUM(B1:B1)', value: 42 }] },
      ],
    },
  ]));

  const agent = makeAgent('exact-cell');
  const firstCell = await callTool(agent, 'read', { query: 'calc.xlsx | range Model!B2', limit: 1 });
  assert.equal(firstCell.res.isError, false, firstCell.text);
  assert.match(firstCell.text, /\n1: B2=.*\{=SUM\(B1:B1\)\}/u);
  assert.match(firstCell.text, /Saved cache · freshness unverified · cachedValue\{=FORMULA\}/u);
  assert.doesNotMatch(firstCell.text, /\[Workbook:/u);
  assert.doesNotMatch(firstCell.text, /\[Sheet 2\/2/u);

  const secondCell = await callTool(agent, 'read', { query: 'calc.xlsx | range Model!B2', limit: 1 });
  assert.equal(secondCell.res.isError, false, secondCell.text);
  assert.match(secondCell.text, /\n1: B2=.*\{=SUM\(B1:B1\)\}/u);
  assert.match(secondCell.text, /Saved cache · freshness unverified/u);
  assert.doesNotMatch(secondCell.text, /cachedValue\{=FORMULA\}/u);
});

test('a byte-budget-full search window does not consume Explore for the following short read', async t => {
  const readMaxBytes = 512 + Buffer.byteLength(tmpdir());
  const { workspace, makeAgent, callTool } = await createLoggedHost(t, {
    readMaxBytes,
    documentReadBytes: 200,
  });
  await writeFile(join(workspace, 'book.pdf'), pdfDocumentBytes([
    ['Alpha heading', 'First body line'],
    ['Beta heading', 'Second body line'],
  ]));

  const tight = makeAgent('tight-session');
  const probe = await callTool(tight, 'read', { query: 'book.pdf | rg -Fi x' }, { logged: false });
  assert.equal(probe.res.isError, false, probe.text);
  const explore = '(Explore: index.txt)\n';
  assert.doesNotMatch(probe.text, /Explore:/u);
  const room = readMaxBytes - Buffer.byteLength(probe.text + explore) + 1;
  const find = '界'.repeat(Math.floor(room / 3)) + 'x'.repeat(room % 3 + 1);
  const tightSearch = await callTool(tight, 'read', { query: `book.pdf | rg -Fi '${find}'` });
  assert.equal(tightSearch.res.isError, false, tightSearch.text);
  assert.equal(Buffer.byteLength(tightSearch.text + explore), readMaxBytes + 1);

  const followRead = await callTool(tight, 'read', { query: 'book.pdf | lines 1-', limit: 1 });
  assert.equal(followRead.res.isError, false, followRead.text);
  assert.match(followRead.text, /\(Explore: index\.txt\)/u);
  assert.equal(followRead.res.value.documentDisclosure, 'compact');
  assert.equal(followRead.res.value.window.stop, 'limit');
  assert.deepEqual(Object.keys(followRead.res.value.window.next), ['resume']);

  const againRead = await callTool(tight, 'read', { query: 'book.pdf | lines 1-', limit: 1 });
  assert.equal(againRead.res.isError, false, againRead.text);
  assert.doesNotMatch(againRead.text, /\(Explore:/u);
  assert.equal(againRead.res.value.groups[0].explore, undefined);
  assert.equal(againRead.res.value.documentDisclosure, 'compact');

  const thirdRead = await callTool(tight, 'read', { query: 'book.pdf | lines 2-', limit: 1 });
  assert.equal(thirdRead.res.isError, false, thirdRead.text);
  assert.doesNotMatch(thirdRead.text, /\(Explore:/u);
});

test('delivery verification handles post-execute interception, multi-session XLSX version change, fork, failed compaction, and real compaction', async t => {
  const { workspace, makeAgent, callTool, intercept } = await createLoggedHost(t);
  const xlsxPath = join(workspace, 'shared.xlsx');
  await writeFile(xlsxPath, fixtureWorkbook([
    { name: 'Summary', rows: [{ cells: ['Rev', 100] }, { cells: ['Cost', 50] }] },
    { name: 'Extra', rows: [{ cells: ['Notes', 'v1'] }] },
  ]));

  const sessionA = makeAgent('ver-a');
  const sessionB = makeAgent('ver-b');
  await callTool(sessionA, 'read', { query: 'shared.xlsx', limit: 2 });
  await callTool(sessionB, 'read', { query: 'shared.xlsx', limit: 2 });

  // Update the shared workbook to v2
  await writeFile(xlsxPath, fixtureWorkbook([
    { name: 'Summary', rows: [{ cells: ['Rev', 200] }, { cells: ['Cost', 60] }] },
    { name: 'Extra', rows: [{ cells: ['Notes', 'v2'] }] },
  ]));

  // Session A's first v2 read is redacted by post-execute policy; version change must NOT be consumed for A.
  const blockedId = 'blocked-v2-call';
  intercept.set(blockedId, {
    content: [{ type: 'text', text: '[policy redacted tool output]' }],
    isError: false,
  });
  const blocked = await callTool(sessionA, 'read', { query: 'shared.xlsx', limit: 2 }, { callId: blockedId });
  assert.equal(blocked.text, '[policy redacted tool output]');

  const retryA = await callTool(sessionA, 'read', { query: 'shared.xlsx', limit: 2 });
  assert.match(retryA.text, /\(Note: The document content has changed\)/u);
  assert.match(retryA.text, /\(Explore: index\.txt\)/u);

  // Session B (which also read v1) independently receives the v2 change notice even after A read v2!
  const firstB = await callTool(sessionB, 'read', { query: 'shared.xlsx', limit: 2 });
  assert.match(firstB.text, /\(Note: The document content has changed\)/u);
  assert.match(firstB.text, /\(Explore: index\.txt\)/u);

  const secondB = await callTool(sessionB, 'read', { query: 'shared.xlsx | lines 3-', limit: 2 });
  assert.doesNotMatch(secondB.text, /The document content has changed/u);
  assert.doesNotMatch(secondB.text, /\(Explore:/u);

  // Fork inheriting visible messages keeps deduplicated state without re-emitting Explore or change notice.
  const forkedSession = forkSession(sessionB.session, 'ver-b-fork');
  const forked = makeAgent('ver-b-fork', forkedSession);
  const afterFork = await callTool(forked, 'read', { query: 'shared.xlsx | lines 3-', limit: 2 });
  assert.doesNotMatch(afterFork.text, /\(Explore:/u);
  assert.doesNotMatch(afterFork.text, /The document content has changed/u);

  // Failed compaction leaves prior messages intact on surface -> does NOT unnecessarily re-disclose.
  sessionB.session.append('compaction/start', { turn: null, compactionId: 'failed-1' });
  sessionB.session.append('compaction/end', { turn: null, compactionId: 'failed-1', error: 'aborted' });
  const afterFailedCompact = await callTool(sessionB, 'read', { query: 'shared.xlsx | lines 3-', limit: 2 });
  assert.doesNotMatch(afterFailedCompact.text, /\(Explore:/u);

  // Actual compaction replacing all prior surface nodes -> re-discloses Explore on next line-1 window.
  const span = [...sessionB.session.surface.nodes];
  sessionB.session.append(
    'user/message',
    createUserMessage({ source: { kind: 'user' }, content: [{ type: 'text', text: 'Compacted summary' }] }),
    { surfaceOp: { op: 'replace', startSeq: span[0], endSeq: span.at(-1) }, sourceEventSeqs: span },
  );
  const afterRealCompact = await callTool(sessionB, 'read', { query: 'shared.xlsx | lines 1-', limit: 2 });
  assert.match(afterRealCompact.text, /\(Explore:/u);
});

test('adjacent continuation omits repeated wide sheet header when still visible in context, while random jump retains it', async t => {
  const { workspace, makeAgent, callTool } = await createLoggedHost(t);
  const wideHeader = Array.from({ length: 16 }, (_, idx) => `ColumnHeaderName_${idx + 1}`);
  const row1 = Array.from({ length: 16 }, (_, idx) => idx + 10);
  const row2 = Array.from({ length: 16 }, (_, idx) => idx + 100);
  await writeFile(join(workspace, 'wide.xlsx'), fixtureWorkbook([
    { name: 'Metrics', rows: [{ cells: wideHeader }, { cells: row1 }, { cells: row2 }] },
  ]));

  const sequential = makeAgent('wide-seq');
  const first = await callTool(sequential, 'read', { query: 'wide.xlsx', limit: 3 });
  assert.equal(first.res.isError, false, first.text);
  assert.match(first.text, /ColumnHeaderName_16/u);

  const next = await callTool(sequential, 'read', { query: 'wide.xlsx | lines 4-', limit: 1 });
  assert.equal(next.res.isError, false, next.text);
  assert.doesNotMatch(next.text, /ColumnHeaderName_16/u);
  assert.match(next.text, /1: \[Sheet 1\/1 "Metrics"/u);
  assert.match(next.text, /4: A3=100/u);

  const jumper = makeAgent('wide-jump');
  const jumped = await callTool(jumper, 'read', { query: 'wide.xlsx | lines 4-', limit: 1 });
  assert.equal(jumped.res.isError, false, jumped.text);
  assert.match(jumped.text, /ColumnHeaderName_16/u);
  assert.match(jumped.text, /4: A3=100/u);
});

test('directory export receipt avoids repeating the long directory prefix while keeping external dirs absolute', () => {
  const dirPath = resolve('workspace', '.agents', 'docio', 'export', 'long-sample-folder');
  const evidenceDir = resolve('external-audit', 'evidence');
  const manifestPath = join(evidenceDir, 'manifest.json');
  const rendered = renderExportText({
    kind: 'docio-export',
    format: 'html',
    category: 'extract',
    delivery: 'directory',
    recalculated: false,
    source: { displayPath: 'book.epub', format: 'epub', mount: 'book.epub', locationKind: 'ebook-section' },
    directory: {
      path: dirPath,
      fileCount: 2,
      payloadBytes: 1289,
      mainFilePath: join(dirPath, 'index.html'),
      files: [
        { relativePath: 'chapters/00001.html', bytes: 800 },
        { relativePath: 'index.html', bytes: 489 },
      ],
    },
    assets: {
      directory: join(dirPath, 'assets'),
      fileCount: 1,
      bytes: 796,
    },
    evidence: {
      directory: evidenceDir,
      manifestPath,
      fileCount: 2,
      bytes: 512,
    },
    coverage: { selectedProcessingComplete: true, projectionComplete: true, assets: 'exported', semanticQuality: 'not-verified' },
    notes: [],
  });
  assert.equal(rendered.split(dirPath).length - 1, 1);
  assert.match(rendered, /^Main index\.html · 489 bytes$/m);
  assert.match(rendered, /^Other files: 1 \(chapters\/00001\.html\) · 800 bytes$/m);
  assert.match(rendered, /^Assets 1 file · assets · 796 bytes$/m);
  assert.equal(rendered.split('\n').at(-1), `Evidence 2 files · ${manifestPath}`);
});

test('page searches summarize sparse empty runs and suggest only a runnable batch of still-unseen images', async t => {
  const { workspace, makeAgent, callTool } = await createLoggedHost(t, { renderDpi: 72 }, { maxImagesPerMessage: 2 });
  await writeFile(join(workspace, 'many.pdf'), pdfDocumentBytes(
    Array.from({ length: 19 }, (_, i) => i % 2 ? ['body ' + i] : [])));
  const agent = makeAgent('many-scans');
  const read = async args => {
    const reply = await callTool(agent, 'read', args);
    assert.equal(reply.res.isError, false, reply.text);
    return reply;
  };
  const first = await read({ query: 'many.pdf', limit: 4 });
  assert.match(first.text, /No extractable text on page 1 \(1 of 19\) - read_image\(query="… \| pages 1"\)/u);
  assert.match(first.text, /read_image\(query="… \| pages 1"\)/u);
  assert.doesNotMatch(first.text, /image read required|scan\/no-text|pages without text layer/u);
  const pages = '1,3,5,7,9,11,13,15,17,19';
  const query = { query: `many.pdf | pages ${pages} | rg -Fi absent` };
  const miss = await read(query);
  assert.equal(miss.res.value.groups.length, 10);
  for (const [i, group] of miss.res.value.groups.entries()) {
    assert.equal(group.file_path, 'docio://many.pdf/versions/1/pages/' + (i * 2 + 1) + '/reading.txt');
    assert.equal(group.part.index, i * 2 + 1);
    assert.equal(group.totalLines, 2);
  }
  assert.equal(miss.text.match(/docio:\/\//gu).length, 1);
  assert.equal(miss.text.match(/no extractable text/giu).length, 1);
  assert.ok(miss.text.includes('(No matches on pages ' + pages + ' of 19)'));
  assert.doesNotMatch(miss.text, /0 matching lines|End of selection|Source file_path/u);
  const suggested = /read_image\(query="… \| pages ([^"]+)"\)/u.exec(miss.text)[1];
  assert.equal(suggested, '1,3');
  const rendered = await callTool(agent, 'read_image', { query: 'many.pdf | pages ' + suggested });
  assert.equal(rendered.res.isError, false, rendered.text);
  const remaining = await read(query);
  assert.match(remaining.text, /read_image\(query="… \| pages 5,7"\)/u);
  const seen = await read({ query: `many.pdf | pages ${suggested} | rg -Fi absent` });
  assert.doesNotMatch(seen.text, /read_image\(|already in context/u);
  assert.doesNotMatch(seen.text, /read_image\(/u);
  const outside = await read({ query: `many.pdf | pages ${pages} | lines 9- | rg -Fi absent` });
  assert.match(outside.text, /No selected lines on pages/u);
  assert.doesNotMatch(outside.text, /No matches|read_image\(|Known losses/u);
  const mixed = await read({ query: 'many.pdf | pages 1-5 | rg -Fi body' });
  assert.match(mixed.text, /pdf selection .*19 pages/u);
  assert.match(mixed.text, /\(Source pages\/2\)/u);
  assert.match(mixed.text, /\(Source pages\/4\)/u);
  assert.match(mixed.text, /pages 5"\)/u);
  for (const n of [1, 3, 5]) assert.ok(mixed.text.includes('(No matches on page ' + n + ')'));
  const short = await read({ query: 'many.pdf | pages 1,3,5 | lines 1-2', limit: 2 });
  assert.doesNotMatch(short.text, /pages 1, 3|pages="5"/u);
  const next = await read({ resume: short.res.value.window.next.resume });
  assert.equal(next.res.value.groups[0].part.index, 3);
  assert.match(next.text, /pages\/3\b/u);
});

test('image context deduplication suppresses redundant image suggestions only for matching source/version/page/DPI still visible in model context', async t => {
  const { workspace, makeAgent, callTool, intercept } = await createLoggedHost(t);
  const pdfPath = join(workspace, 'scans.pdf');
  // Page 1 has text, page 2 is blank/no-text, page 3 has text, page 4 is blank/no-text.
  await writeFile(pdfPath, pdfDocumentBytes([
    ['Page one text'],
    [],
    ['Page three text'],
    [],
  ]));

  const agentA = makeAgent('img-ctx-a');
  const agentB = makeAgent('img-ctx-b');

  // 1. Low-DPI thumbnail (36 DPI < default 144 DPI) must NOT satisfy default render conditions.
  const lowDpi = await callTool(agentA, 'read_image', { query: 'scans.pdf | pages 2', dpi: 36 });
  assert.equal(lowDpi.res.isError, false, lowDpi.text);
  assert.ok(lowDpi.res.content.some(b => b.type === 'image'));

  const afterLowDpi = await callTool(agentA, 'read', { query: 'scans.pdf | pages 2' });
  assert.equal(afterLowDpi.res.isError, false, afterLowDpi.text);
  assert.match(afterLowDpi.text, /read_image\(query="… \| pages 2"\)/u);

  // 2. Policy stripping the image block must NOT count the image as visible.
  const strippedId = 'strip-image-call';
  intercept.set(strippedId, {
    content: [{ type: 'text', text: '<path>scans.pdf</path>\n<type>image</type>\n<content>\n(pdf page 2 of 4, rendered page, 100x100 px at 144 DPI; docio://scans.pdf/pages/2/image.png)\n</content>' }],
    isError: false,
  });
  await callTool(agentA, 'read_image', { query: 'scans.pdf | pages 2', dpi: 144 }, { callId: strippedId });
  const afterStripped = await callTool(agentA, 'read', { query: 'scans.pdf | pages 2' });
  assert.match(afterStripped.text, /read_image\(query="… \| pages 2"\)/u);

  // 3. Full-DPI render delivered into context suppresses redundant suggestion for page 2,
  //    and whole-document note suggests only the unseen blank page 4.
  const fullDpi = await callTool(agentA, 'read_image', { query: 'scans.pdf | pages 2' });
  assert.equal(fullDpi.res.isError, false, fullDpi.text);
  assert.ok(fullDpi.res.content.some(b => b.type === 'image'));

  const page2AfterFull = await callTool(agentA, 'read', { query: 'scans.pdf | pages 2' });
  assert.equal(page2AfterFull.res.isError, false, page2AfterFull.text);
  assert.doesNotMatch(page2AfterFull.text, /already in context/u);
  assert.doesNotMatch(page2AfterFull.text, /read_image\(query="… \| pages 2"\)/u);

  const wholeAfterPage2 = await callTool(agentA, 'read', { query: 'scans.pdf' });
  assert.equal(wholeAfterPage2.res.isError, false, wholeAfterPage2.text);
  assert.match(wholeAfterPage2.text, /No extractable text on pages 2,4 \(2 of 4\) - read_image\(query="… \| pages 4"\)\)/u);
  assert.doesNotMatch(wholeAfterPage2.text, /Physical page 2 image/u);

  // 4. Explicit image request for page 2 still delivers the image on demand.
  const explicitRepeat = await callTool(agentA, 'read_image', { query: 'scans.pdf | pages 2' });
  assert.equal(explicitRepeat.res.isError, false, explicitRepeat.text);
  assert.ok(explicitRepeat.res.content.some(b => b.type === 'image'));

  // 5. Independent session B (even though page 2 image is cached on disk) still gets the suggestion!
  const bPage2 = await callTool(agentB, 'read', { query: 'scans.pdf | pages 2' });
  assert.equal(bPage2.res.isError, false, bPage2.text);
  assert.match(bPage2.text, /read_image\(query="… \| pages 2"\)/u);
  assert.doesNotMatch(bPage2.text, /already in context/u);

  // 6. Compaction replacing the image messages restores the image suggestion for session A.
  const span = [...agentA.session.surface.nodes];
  agentA.session.append(
    'user/message',
    createUserMessage({ source: { kind: 'user' }, content: [{ type: 'text', text: 'Compacted summary without images' }] }),
    { surfaceOp: { op: 'replace', startSeq: span[0], endSeq: span.at(-1) }, sourceEventSeqs: span },
  );
  const afterCompact = await callTool(agentA, 'read', { query: 'scans.pdf | pages 2' });
  assert.equal(afterCompact.res.isError, false, afterCompact.text);
  assert.match(afterCompact.text, /read_image\(query="… \| pages 2"\)/u);

  // 7. Re-render page 2 on v1, then mutate file to v2 -> v1 image must NOT suppress v2 suggestion.
  await callTool(agentA, 'read_image', { query: 'scans.pdf | pages 2' });
  await writeFile(pdfPath, pdfDocumentBytes([
    ['V2 Page one'],
    [],
    ['V2 Page three'],
  ]));
  const v2Page2 = await callTool(agentA, 'read', { query: 'scans.pdf | pages 2' });
  assert.equal(v2Page2.res.isError, false, v2Page2.text);
  assert.match(v2Page2.text, /read_image\(query="… \| pages 2"\)/u);
});

test('a delivered EPUB root window discloses the section count once without repeating the title', async t => {
  const { workspace, makeAgent, callTool } = await createLoggedHost(t);
  await writeFile(join(workspace, 'guide.epub'), epubFixture({ html: '<h1>Chapter</h1><p>Body.</p>' }));
  const read = agent => callTool(agent, 'read', { query: 'guide.epub | lines 1-2' });
  const a = makeAgent('epub-a');
  const first = await read(a);
  assert.equal(first.res.isError, false, first.text);
  assert.match(first.text, / · 1 section\)/);
  assert.equal(first.text.match(/Chapter/g)?.length, 1);
  assert.doesNotMatch((await read(a)).text, / · 1 section\)/);
  assert.match((await read(makeAgent('epub-b'))).text, / · 1 section\)/);
});
