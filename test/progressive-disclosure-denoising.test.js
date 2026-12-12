import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Context, Service } from '@deepseek-ai/cordis';
import { SessionStore } from '@deepseek-ai/dsh-session';
import { createAssistantMessage, createUserMessage } from '@deepseek-ai/dsh-llm';
import { createScope } from '@deepseek-ai/dsh-scope';
import { ToolRuntime } from '@deepseek-ai/dsh-tools';
import { apply as applyNativeExecutor } from '@deepseek-ai/dsh-tool-executor-native';
import { SystemPrompt } from '@deepseek-ai/dsh-system-prompt';
import { LocalFileSystem } from '@deepseek-ai/dsh-fs-local';
import { LocalAttachmentStore } from '@deepseek-ai/dsh-attachment-local';
import { apply as applyFs, Config as FsConfig } from '@deepseek-ai/dsh-tool-fs';
import { apply as applyObservations } from '@deepseek-ai/dsh-fs-observation-policy';
import { Config, mountAdapters } from '../dist/index.js';
import { WorkspaceServices } from '../dist/workspace-services.js';
import { parseReadRequest } from '../dist/host/request.js';
import { validateExportOptions } from '../dist/export/plan.js';
import { renderExportText } from '../dist/presentation/export.js';
import { renderNavigation } from '../dist/presentation/navigation.js';
import { planSearch } from '../dist/presentation/search.js';
import { resolveAdapterCaps } from '../dist/config.js';
import { fixtureWorkbook } from '../scripts/fixture-workbook.mjs';
import { pdfDocumentBytes } from './pdf-native-fixture.js';

async function createLoggedHost(t, configOverrides = {}) {
  const dir = await mkdtemp(join(tmpdir(), 'docio-pdd-'));
  const workspace = join(dir, 'workspace');
  const dshHome = join(dir, 'home');
  await mkdir(workspace, { recursive: true });
  await mkdir(dshHome, { recursive: true });

  const ctx = new Context();
  const sessions = new SessionStore(ctx);
  new SystemPrompt(ctx, {});
  new ToolRuntime(ctx);
  applyNativeExecutor(ctx);
  new LocalFileSystem(ctx, LocalFileSystem.Config({ cwd: workspace }));
  new LocalAttachmentStore(ctx, LocalAttachmentStore.Config({ dshHome }));

  const llm = new Service(ctx, 'llm');
  llm.resolveModelInfo = async () => ({ inputModalities: ['text', 'image'] });
  const agents = new Service(ctx, 'agents');
  const agentList = [];
  agents.list = () => agentList;
  const workingDirectory = new Service(ctx, 'workingDirectory');
  workingDirectory.ensure = async agent => agent.session.header.cwd;
  workingDirectory.get = session => session.header.cwd;

  const presetKey = {};
  const preset = createScope(ctx, presetKey);
  applyFs(preset.ctx, FsConfig({}));
  applyObservations(ctx);

  await ctx.fiber.await();
  const config = Config(configOverrides);
  const services = new WorkspaceServices(config);
  await ctx.plugin({ name: 'docio-pdd-test', apply: scope => mountAdapters(scope, services, config) }).await();

  const intercept = new Map();
  ctx.on('tools/post-execute', (exec, _result, next) => (
    intercept.has(exec.callId) ? intercept.get(exec.callId) : next()
  ), true);

  t.after(async () => {
    await ctx.fiber.dispose();
    await services.close();
    await rm(dir, { recursive: true, force: true });
  });

  let turnCounter = 0;
  const makeAgent = (id, session) => {
    const owned = session ?? sessions.create(id, { meta: { cwd: workspace } });
    const agent = {
      session: owned,
      options: { provider: 'test', model: 'vision' },
    };
    agent.ctx = createScope(ctx, agent, { parent: presetKey }).ctx;
    agentList.push(agent);
    ctx.emit('agent/created', { agent, source: 'startup' });
    return agent;
  };

  const callTool = async (agent, name, args, { callId, logged = true, parent } = {}) => {
    const id = callId ?? `call-${++turnCounter}-${Math.random().toString(36).slice(2, 7)}`;
    const turn = ++turnCounter;
    const step = 1;
    const call = { type: 'tool-call', id, name, arguments: JSON.stringify(args) };
    if (logged) {
      agent.session.append('turn/start', { turn });
      agent.session.append('user/message', createUserMessage({ source: { kind: 'user' }, content: [{ type: 'text', text: `turn ${turn}` }] }), { surfaceOp: 'append' });
      agent.session.append('step/start', { turn, step });
      agent.session.append('assistant/message', {
        turn,
        step,
        stream: [],
        message: createAssistantMessage({ source: { provider: 'test', model: 'vision' }, content: [call] }),
      }, { surfaceOp: 'append' });
    }
    const batch = await ctx.tools.execute({
      agent,
      calls: [call],
      signal: AbortSignal.timeout(30000),
      ...(logged ? { log: { turn, step } } : {}),
      ...(parent ? { parent } : {}),
    });
    if (logged) {
      agent.session.append('step/end', { turn, step });
      agent.session.append('turn/end', { turn, reason: { kind: 'completed' } });
    }
    const res = batch.results[0].result;
    const text = (res.content ?? []).filter(b => b.type === 'text').map(b => b.text).join('\n');
    return { res, text, callId: id };
  };

  return { ctx, sessions, workspace, makeAgent, callTool, intercept };
}

test('P0-1 & P0-2: unit text leaf resolves to sibling image, non-main leaves preserve unit, and conflict hints preserve valid options', () => {
  const caps = resolveAdapterCaps({});

  const slideImg = parseReadRequest({ file_path: 'docio://deck.pptx/versions/1/slides/15/reading.txt', view: 'image@150' }, caps);
  assert.equal(slideImg.kind, 'document-image');
  assert.equal(slideImg.args.file_path, 'docio://deck.pptx/versions/1/slides/15/image.png');
  assert.equal(slideImg.dpi, 150);

  const pageImg = parseReadRequest({ file_path: 'docio://paper.pdf/versions/2/pages/4/reading.txt', view: 'image' }, caps);
  assert.equal(pageImg.kind, 'document-image');
  assert.equal(pageImg.args.file_path, 'docio://paper.pdf/versions/2/pages/4/image.png');

  const sheetRangeImg = parseReadRequest({ file_path: 'docio://book.xlsx/versions/1/sheets/2/ranges/A1-B5/reading.txt', view: 'image' }, caps);
  assert.equal(sheetRangeImg.kind, 'document-image');
  assert.equal(sheetRangeImg.args.file_path, 'docio://book.xlsx/versions/1/sheets/2/ranges/A1-B5/image.png');

  assert.throws(
    () => parseReadRequest({ file_path: 'docio://deck.pptx/versions/1/slides/15/notes.txt', view: 'image@120' }, caps),
    error => {
      assert.equal(error.code, 'INVALID_ARGS');
      assert.match(error.message, /"file_path":"docio:\/\/deck\.pptx\/versions\/1"/);
      assert.match(error.message, /"pages":"15"/);
      assert.match(error.message, /"view":"image@120"/);
      return true;
    },
  );

  assert.throws(
    () => parseReadRequest({ file_path: 'docio://deck.pptx/versions/1/index.txt', view: 'image' }, caps),
    error => {
      assert.equal(error.code, 'INVALID_ARGS');
      assert.doesNotMatch(error.message, /Try read \{"file_path":"docio:\/\/deck\.pptx\/versions\/1","view":"image"\}/);
      assert.match(error.message, /selector/u);
      return true;
    },
  );

  const sheet = parseReadRequest({ file_path: 'docio://book.xlsx/versions/1/sheets/2/reading.txt', range: 'AB36' }, caps);
  assert.equal(sheet.plan.selector.selections[0].range, 'AB36');
  assert.equal(sheet.parsedResource.route, 'sheets/2/reading.txt');

  assert.throws(
    () => validateExportOptions({
      format: 'csv',
      output: 'chosen.csv',
      sheet: 'Data',
      range: 'AA36:AB39',
      recalculate: true,
      evidence: 'audit-dir',
      isResourceUri: true,
      nodeLevel: 'C',
      rootUri: 'docio://book.xlsx/versions/1',
    }),
    error => {
      assert.equal(error.code, 'INVALID_ARGS');
      assert.match(error.message, /"file_path":"docio:\/\/book\.xlsx\/versions\/1"/);
      assert.match(error.message, /"format":"csv"/);
      assert.match(error.message, /"sheet":"Data"/);
      assert.match(error.message, /"range":"AA36:AB39"/);
      assert.match(error.message, /"recalculate":true/);
      assert.match(error.message, /"output":"chosen\.csv"/);
      assert.match(error.message, /"evidence":"audit-dir"/);
      return true;
    },
  );
});

test('P0-3: hidden worksheet search coverage is disclosed even after body read in the same session', async t => {
  const { workspace, makeAgent, callTool } = await createLoggedHost(t);
  await writeFile(join(workspace, 'hidden.xlsx'), fixtureWorkbook([
    { name: 'Summary', rows: [{ cells: ['Revenue', 120] }, { cells: ['Cost', 40] }] },
    { name: 'Forecast', state: 'hidden', rows: [{ cells: ['Secret budget', 250] }] },
  ]));

  const agent = makeAgent('search-hidden');
  const body = await callTool(agent, 'read', { file_path: 'hidden.xlsx', limit: 2 });
  assert.equal(body.res.isError, false, body.text);

  const searchHidden = await callTool(agent, 'read', { file_path: 'hidden.xlsx', find: 'Forecast' });
  assert.equal(searchHidden.res.isError, false, searchHidden.text);
  assert.match(searchHidden.text, /Sheet "Forecast" is not in this reading; read it explicitly with range="Forecast"/u);

  const searchMissing = await callTool(agent, 'read', { file_path: 'hidden.xlsx', find: 'NonExistentKeyword' });
  assert.equal(searchMissing.res.isError, false, searchMissing.text);
  assert.match(searchMissing.text, /Searched 1 of 2 worksheets/u);
});

test('P0-4: search results render unit headings in model-visible text and keep exact byte budgets', async () => {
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

test('P0-5: exact workbook range delivers cell data on line 1 even with limit=1 and deduplicates formula legend across selections', async t => {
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
  const firstCell = await callTool(agent, 'read', { file_path: 'calc.xlsx', range: 'Model!B2', limit: 1 });
  assert.equal(firstCell.res.isError, false, firstCell.text);
  assert.match(firstCell.text, /\n1: B2=.*\{=SUM\(B1:B1\)\}/u);
  assert.match(firstCell.text, /Formulas shown as cachedValue\{=FORMULA\}/u);
  assert.doesNotMatch(firstCell.text, /\[Workbook:/u);
  assert.doesNotMatch(firstCell.text, /\[Sheet 2\/2/u);

  const secondCell = await callTool(agent, 'read', { file_path: 'calc.xlsx', range: 'Model!B2', limit: 1 });
  assert.equal(secondCell.res.isError, false, secondCell.text);
  assert.match(secondCell.text, /\n1: B2=.*\{=SUM\(B1:B1\)\}/u);
  assert.doesNotMatch(secondCell.text, /Formulas shown as cachedValue\{=FORMULA\}/u);
});

test('P1-2a: tight-budget drop does not suppress Explore on subsequent short read', async t => {
  const { workspace, makeAgent, callTool } = await createLoggedHost(t, {
    readMaxBytes: 400,
    documentReadBytes: 200,
  });
  await writeFile(join(workspace, 'book.pdf'), pdfDocumentBytes([
    ['Alpha heading', 'First body line'],
    ['Beta heading', 'Second body line'],
  ]));

  const tight = makeAgent('tight-session');
  const tightSearch = await callTool(tight, 'read', { file_path: 'book.pdf', find: 'x'.repeat(185) });
  assert.equal(tightSearch.res.isError, false, tightSearch.text);
  assert.doesNotMatch(tightSearch.text, /\(Explore:/u);

  const followRead = await callTool(tight, 'read', { file_path: 'book.pdf', limit: 1 });
  assert.equal(followRead.res.isError, false, followRead.text);
  assert.match(followRead.text, /\(Explore: index\.txt\)/u);

  const thirdRead = await callTool(tight, 'read', { file_path: 'book.pdf', lines: '2-', limit: 1 });
  assert.equal(thirdRead.res.isError, false, thirdRead.text);
  assert.doesNotMatch(thirdRead.text, /\(Explore:/u);
});

test('P1-2b: delivery verification handles post-execute interception, multi-session XLSX version change, fork, failed compaction, and real compaction', async t => {
  const { sessions, workspace, makeAgent, callTool, intercept } = await createLoggedHost(t);
  const xlsxPath = join(workspace, 'shared.xlsx');
  await writeFile(xlsxPath, fixtureWorkbook([
    { name: 'Summary', rows: [{ cells: ['Rev', 100] }, { cells: ['Cost', 50] }] },
    { name: 'Extra', rows: [{ cells: ['Notes', 'v1'] }] },
  ]));

  const sessionA = makeAgent('ver-a');
  const sessionB = makeAgent('ver-b');
  await callTool(sessionA, 'read', { file_path: 'shared.xlsx', limit: 2 });
  await callTool(sessionB, 'read', { file_path: 'shared.xlsx', limit: 2 });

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
  const blocked = await callTool(sessionA, 'read', { file_path: 'shared.xlsx', limit: 2 }, { callId: blockedId });
  assert.equal(blocked.text, '[policy redacted tool output]');

  const retryA = await callTool(sessionA, 'read', { file_path: 'shared.xlsx', limit: 2 });
  assert.match(retryA.text, /\(Note: The document content has changed\.\)/u);

  // Session B (which also read v1) independently receives the v2 change notice even after A read v2!
  const firstB = await callTool(sessionB, 'read', { file_path: 'shared.xlsx', limit: 2 });
  assert.match(firstB.text, /\(Note: The document content has changed\.\)/u);

  const secondB = await callTool(sessionB, 'read', { file_path: 'shared.xlsx', lines: '3-', limit: 2 });
  assert.doesNotMatch(secondB.text, /The document content has changed/u);
  assert.doesNotMatch(secondB.text, /\(Explore:/u);

  // Fork inheriting visible messages keeps deduplicated state without re-emitting Explore or change notice.
  const forkedSession = sessions.fork(sessionB.session, sessionB.session.log.length - 1, 'ver-b-fork');
  const forked = makeAgent('ver-b-fork', forkedSession);
  const afterFork = await callTool(forked, 'read', { file_path: 'shared.xlsx', lines: '3-', limit: 2 });
  assert.doesNotMatch(afterFork.text, /\(Explore:/u);
  assert.doesNotMatch(afterFork.text, /The document content has changed/u);

  // Failed compaction leaves prior messages intact on surface -> does NOT unnecessarily re-disclose.
  sessionB.session.append('compaction/start', { turn: null, compactionId: 'failed-1' });
  sessionB.session.append('compaction/end', { turn: null, compactionId: 'failed-1', error: 'aborted' });
  const afterFailedCompact = await callTool(sessionB, 'read', { file_path: 'shared.xlsx', lines: '3-', limit: 2 });
  assert.doesNotMatch(afterFailedCompact.text, /\(Explore:/u);

  // Actual compaction replacing all prior surface nodes -> re-discloses Explore on next read.
  const span = [...sessionB.session.surface.nodes];
  sessionB.session.append(
    'user/message',
    createUserMessage({ source: { kind: 'user' }, content: [{ type: 'text', text: 'Compacted summary' }] }),
    { surfaceOp: { op: 'replace', startSeq: span[0], endSeq: span.at(-1) }, sourceEventSeqs: span },
  );
  const afterRealCompact = await callTool(sessionB, 'read', { file_path: 'shared.xlsx', lines: '3-', limit: 2 });
  assert.match(afterRealCompact.text, /\(Explore:/u);
});

test('P1-5: adjacent continuation omits repeated wide sheet header when still visible in context, while random jump retains it', async t => {
  const { workspace, makeAgent, callTool } = await createLoggedHost(t);
  const wideHeader = Array.from({ length: 16 }, (_, idx) => `ColumnHeaderName_${idx + 1}`);
  const row1 = Array.from({ length: 16 }, (_, idx) => idx + 10);
  const row2 = Array.from({ length: 16 }, (_, idx) => idx + 100);
  await writeFile(join(workspace, 'wide.xlsx'), fixtureWorkbook([
    { name: 'Metrics', rows: [{ cells: wideHeader }, { cells: row1 }, { cells: row2 }] },
  ]));

  const sequential = makeAgent('wide-seq');
  const first = await callTool(sequential, 'read', { file_path: 'wide.xlsx', limit: 3 });
  assert.equal(first.res.isError, false, first.text);
  assert.match(first.text, /ColumnHeaderName_16/u);

  const next = await callTool(sequential, 'read', { file_path: 'wide.xlsx', lines: '4-', limit: 1 });
  assert.equal(next.res.isError, false, next.text);
  assert.doesNotMatch(next.text, /ColumnHeaderName_16/u);
  assert.match(next.text, /1: \[Sheet 1\/1 "Metrics"/u);
  assert.match(next.text, /4: A3=100/u);

  const jumper = makeAgent('wide-jump');
  const jumped = await callTool(jumper, 'read', { file_path: 'wide.xlsx', lines: '4-', limit: 1 });
  assert.equal(jumped.res.isError, false, jumped.text);
  assert.match(jumped.text, /ColumnHeaderName_16/u);
  assert.match(jumped.text, /4: A3=100/u);
});

test('P1-4: directory export receipt avoids repeating the long directory prefix while keeping external dirs absolute', () => {
  const dirPath = 'E:\\workspace\\.agents\\docio\\export\\long-sample-folder';
  const rendered = renderExportText({
    kind: 'docio-export',
    schemaVersion: 6,
    format: 'html',
    category: 'extract',
    delivery: 'directory',
    recalculated: false,
    source: { displayPath: 'book.epub', format: 'epub', mount: 'book.epub', locationKind: 'ebook-section' },
    directory: {
      path: dirPath,
      fileCount: 2,
      payloadBytes: 1289,
      mainFile: `${dirPath}\\index.html`,
      files: [
        { relativePath: 'chapters/00001.html', bytes: 800 },
        { relativePath: 'index.html', bytes: 489 },
      ],
    },
    assets: {
      directory: `${dirPath}\\assets`,
      fileCount: 1,
      bytes: 796,
    },
    evidence: {
      directory: 'E:\\external-audit\\evidence',
      manifestPath: 'E:\\external-audit\\evidence\\manifest.json',
      fileCount: 2,
      bytes: 512,
    },
    coverage: { selectedProcessingComplete: true, projectionComplete: true, assets: 'exported', semanticQuality: 'not-verified' },
    notes: [],
  });
  assert.equal(rendered.split(dirPath).length - 1, 1);
  assert.match(rendered, /^Main file: index\.html$/m);
  assert.match(rendered, /^Other files: 1 \(chapters\/00001\.html\)$/m);
  assert.match(rendered, /^Assets: assets \(1 file, 796 bytes\)$/m);
  assert.match(rendered, /^Evidence: E:\\external-audit\\evidence \(manifest: E:\\external-audit\\evidence\\manifest\.json, 2 files\)$/m);
});

test('page searches summarize sparse empty runs and suggest only a runnable batch of still-unseen images', async t => {
  const { workspace, makeAgent, callTool } = await createLoggedHost(t, { maxReadImages: 2, renderDpi: 72 });
  await writeFile(join(workspace, 'many.pdf'), pdfDocumentBytes(
    Array.from({ length: 19 }, (_, i) => i % 2 ? ['body ' + i] : [])));
  const agent = makeAgent('many-scans');
  const read = async args => {
    const reply = await callTool(agent, 'read', { file_path: 'many.pdf', ...args });
    assert.equal(reply.res.isError, false, reply.text);
    return reply;
  };
  const first = await read({ limit: 4 });
  assert.match(first.text, /No extractable text on pages 1, 3, 5, 7, 9, 11, 13, 15 \+2 more/u);
  assert.match(first.text, /view="image", pages="1,3"/u);
  assert.doesNotMatch(first.text, /image read required|scan\/no-text|pages without text layer/u);
  const pages = '1,3,5,7,9,11,13,15,17,19';
  const query = { pages, find: 'absent' };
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
  const suggested = /view="image", pages="([^"]+)"/u.exec(miss.text)[1];
  assert.equal(suggested, '1,3');
  await read({ view: 'image', pages: suggested });
  const remaining = await read(query);
  assert.match(remaining.text, /view="image", pages="5,7"/u);
  const seen = await read({ pages: suggested, find: 'absent' });
  assert.match(seen.text, /page images already in context/u);
  assert.doesNotMatch(seen.text, /view="image"/u);
  const outside = await read({ ...query, lines: '9-' });
  assert.match(outside.text, /No selected lines on pages/u);
  assert.doesNotMatch(outside.text, /No matches|view="image"|Known losses/u);
  const mixed = await read({ pages: '1-5', find: 'body' });
  assert.match(mixed.text, /view, 19 pages; base/u);
  assert.match(mixed.text, /\(Source pages\/2\/reading\.txt\)/u);
  assert.match(mixed.text, /\(Source pages\/4\/reading\.txt\)/u);
  assert.match(mixed.text, /pages="5"/u);
  for (const n of [1, 3, 5]) assert.ok(mixed.text.includes('(No matches on page ' + n + ')'));
  const short = await read({ pages: '1,3,5', lines: '1-2', limit: 2 });
  assert.doesNotMatch(short.text, /pages 1, 3|pages="5"/u);
  const next = await read(short.res.value.window.next);
  assert.equal(next.res.value.groups[0].part.index, 3);
  assert.match(next.text, /Source pages\/3\/reading\.txt/u);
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
  const lowDpi = await callTool(agentA, 'read', { file_path: 'scans.pdf', view: 'image@36', pages: '2' });
  assert.equal(lowDpi.res.isError, false, lowDpi.text);
  assert.ok(lowDpi.res.content.some(b => b.type === 'image'));

  const afterLowDpi = await callTool(agentA, 'read', { file_path: 'scans.pdf', pages: '2' });
  assert.equal(afterLowDpi.res.isError, false, afterLowDpi.text);
  assert.match(afterLowDpi.text, /view="image", pages="2"/u);

  // 2. Policy stripping the image block must NOT count the image as visible.
  const strippedId = 'strip-image-call';
  intercept.set(strippedId, {
    content: [{ type: 'text', text: '<path>scans.pdf</path>\n<type>image</type>\n<content>\n(pdf page 2 of 4, rendered page, 100x100 px at 144 DPI; docio://scans.pdf/pages/2/image.png)\n</content>' }],
    isError: false,
  });
  await callTool(agentA, 'read', { file_path: 'scans.pdf', view: 'image@144', pages: '2' }, { callId: strippedId });
  const afterStripped = await callTool(agentA, 'read', { file_path: 'scans.pdf', pages: '2' });
  assert.match(afterStripped.text, /view="image", pages="2"/u);

  // 3. Full-DPI render delivered into context suppresses redundant suggestion for page 2,
  //    and whole-document note suggests only the unseen blank page 4.
  const fullDpi = await callTool(agentA, 'read', { file_path: 'scans.pdf', view: 'image', pages: '2' });
  assert.equal(fullDpi.res.isError, false, fullDpi.text);
  assert.ok(fullDpi.res.content.some(b => b.type === 'image'));

  const page2AfterFull = await callTool(agentA, 'read', { file_path: 'scans.pdf', pages: '2' });
  assert.equal(page2AfterFull.res.isError, false, page2AfterFull.text);
  assert.match(page2AfterFull.text, /page image already in context\./u);
  assert.doesNotMatch(page2AfterFull.text, /view="image", pages="2"/u);

  const wholeAfterPage2 = await callTool(agentA, 'read', { file_path: 'scans.pdf' });
  assert.equal(wholeAfterPage2.res.isError, false, wholeAfterPage2.text);
  assert.match(wholeAfterPage2.text, /No extractable text on pages 2, 4 \(2 of 4\); read with view="image", pages="4"\./u);
  assert.doesNotMatch(wholeAfterPage2.text, /Physical page 2 image/u);

  // 4. Explicit image request for page 2 still delivers the image on demand.
  const explicitRepeat = await callTool(agentA, 'read', { file_path: 'scans.pdf', view: 'image', pages: '2' });
  assert.equal(explicitRepeat.res.isError, false, explicitRepeat.text);
  assert.ok(explicitRepeat.res.content.some(b => b.type === 'image'));

  // 5. Independent session B (even though page 2 image is cached on disk) still gets the suggestion!
  const bPage2 = await callTool(agentB, 'read', { file_path: 'scans.pdf', pages: '2' });
  assert.equal(bPage2.res.isError, false, bPage2.text);
  assert.match(bPage2.text, /view="image", pages="2"/u);
  assert.doesNotMatch(bPage2.text, /already in context/u);

  // 6. Compaction replacing the image messages restores the image suggestion for session A.
  const span = [...agentA.session.surface.nodes];
  agentA.session.append(
    'user/message',
    createUserMessage({ source: { kind: 'user' }, content: [{ type: 'text', text: 'Compacted summary without images' }] }),
    { surfaceOp: { op: 'replace', startSeq: span[0], endSeq: span.at(-1) }, sourceEventSeqs: span },
  );
  const afterCompact = await callTool(agentA, 'read', { file_path: 'scans.pdf', pages: '2' });
  assert.equal(afterCompact.res.isError, false, afterCompact.text);
  assert.match(afterCompact.text, /view="image", pages="2"/u);

  // 7. Re-render page 2 on v1, then mutate file to v2 -> v1 image must NOT suppress v2 suggestion.
  await callTool(agentA, 'read', { file_path: 'scans.pdf', view: 'image', pages: '2' });
  await writeFile(pdfPath, pdfDocumentBytes([
    ['V2 Page one'],
    [],
    ['V2 Page three'],
  ]));
  const v2Page2 = await callTool(agentA, 'read', { file_path: 'scans.pdf', pages: '2' });
  assert.equal(v2Page2.res.isError, false, v2Page2.text);
  assert.match(v2Page2.text, /view="image", pages="2"/u);
});
