import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Context, Service } from '@deepseek-ai/cordis';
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
import { renderNavigation } from '../dist/presentation/navigation.js';
import { renderText } from '../dist/presentation/text.js';
import { fixtureWorkbook } from '../scripts/fixture-workbook.mjs';
import { pdfDocumentBytes } from './pdf-native-fixture.js';

async function createHost(t) {
  const dir = await mkdtemp(join(tmpdir(), 'docio-session-disclosure-'));
  const workspace = join(dir, 'workspace');
  const dshHome = join(dir, 'home');
  await writeFile(join(dir, 'keep'), '');
  const { mkdir } = await import('node:fs/promises');
  await mkdir(workspace, { recursive: true });
  await mkdir(dshHome, { recursive: true });

  const ctx = new Context();
  const config = Config({});
  const services = new WorkspaceServices(config);
  const agentList = [];

  new SystemPrompt(ctx, {});
  new ToolRuntime(ctx);
  applyNativeExecutor(ctx);
  new LocalFileSystem(ctx, LocalFileSystem.Config({ cwd: workspace }));
  new LocalAttachmentStore(ctx, LocalAttachmentStore.Config({ dshHome }));

  const llm = new Service(ctx, 'llm');
  llm.resolveModelInfo = async () => ({ inputModalities: ['text', 'image'] });
  const agents = new Service(ctx, 'agents');
  agents.list = () => agentList;
  const workingDirectory = new Service(ctx, 'workingDirectory');
  workingDirectory.ensure = async agent => agent.session.header.cwd;
  workingDirectory.get = session => session.header.cwd;

  const presetKey = {};
  const preset = createScope(ctx, presetKey);
  applyFs(preset.ctx, FsConfig({}));
  applyObservations(ctx);

  const makeAgent = (id, parent = presetKey) => {
    const agent = {
      session: { header: { id, cwd: workspace }, requestHeader: () => ({ config: { provider: 'test', model: 'vision' } }) },
      options: {},
    };
    agent.ctx = createScope(ctx, agent, { parent }).ctx;
    agentList.push(agent);
    ctx.emit('agent/created', { agent, source: 'startup' });
    return agent;
  };

  await ctx.fiber.await();
  await ctx.plugin({ name: 'docio-session-test', apply: scope => mountAdapters(scope, services, config) }).await();

  t.after(async () => {
    await ctx.fiber.dispose();
    await services.close();
    await rm(dir, { recursive: true, force: true });
  });

  const execute = async (agent, name, args) => {
    const batch = await ctx.tools.execute({
      calls: [{ type: 'tool-call', id: `call-${Math.random().toString(36).slice(2)}`, name, arguments: JSON.stringify(args) }],
      agent,
      signal: new AbortController().signal,
    });
    const res = batch.results[0].result;
    const text = res.content?.find(block => block.type === 'text')?.text ?? '';
    return { res, text };
  };

  return { ctx, workspace, makeAgent, execute };
}

test('session-level disclosure deduplicates document header/Explore/notes across offsets, outline, and search regardless of first offset', async t => {
  const { workspace, makeAgent, execute } = await createHost(t);
  const pdfPath = join(workspace, 'report.pdf');
  await writeFile(pdfPath, pdfDocumentBytes([
    ['Alpha Section', 'Line two on page one', 'Line three on page one'],
    ['Beta Section', 'Line two on page two', 'Line three on page two'],
    ['Gamma Section', 'Target phrase here', 'Tail line'],
  ]));

  const agent = makeAgent('session-offset-first');

  const firstJump = await execute(agent, 'read', { file_path: 'report.pdf', lines: '5-', limit: 2 });
  assert.equal(firstJump.res.isError, false, firstJump.text);
  assert.match(firstJump.text, /\(pdf document, 3 pages; root docio:\/\/report\.pdf\)/u);
  assert.match(firstJump.text, /\(Explore: index\.txt \[3 pages\]\)/u);
  assert.equal(firstJump.res.value.documentDisclosure, undefined);

  const rereadStart = await execute(agent, 'read', { file_path: 'report.pdf', lines: '1-', limit: 2 });
  assert.equal(rereadStart.res.isError, false, rereadStart.text);
  assert.doesNotMatch(rereadStart.text, /\(pdf document; root|3 pages|\(Explore:/u);
  assert.match(rereadStart.text, /Next: file_path="docio:\/\/report\.pdf\/versions\/1\/reading\.txt" lines="3-"/u);
  assert.equal(rereadStart.res.value.documentDisclosure, 'compact');

  const outline = await execute(agent, 'read', { file_path: 'docio://report.pdf', view: 'outline' });
  assert.equal(outline.res.isError, false, outline.text);
  assert.match(outline.text, /\(pdf document, outline; root docio:\/\/report\.pdf\)/u);
  assert.doesNotMatch(outline.text, /3 pages|\(Explore:/u);
  assert.equal(outline.res.value.documentDisclosure, 'compact');

  const search = await execute(agent, 'read', { file_path: 'docio://report.pdf', find: 'Target phrase' });
  assert.equal(search.res.isError, false, search.text);
  assert.match(search.text, /\(pdf document, search "Target phrase"; root docio:\/\/report\.pdf\)/u);
  assert.doesNotMatch(search.text, /3 pages|\(Explore:/u);
  assert.equal(search.res.value.documentDisclosure, 'compact');

  assert.equal(renderText(firstJump.res.value), firstJump.text);
  assert.equal(renderText(rereadStart.res.value), rereadStart.text);
  assert.equal(renderNavigation(outline.res.value), outline.text);
  assert.equal(renderNavigation(search.res.value), search.text);
});

test('first read via outline or search discloses once and subsequent body reads stay compact', async t => {
  const { workspace, makeAgent, execute } = await createHost(t);
  await writeFile(join(workspace, 'book.pdf'), pdfDocumentBytes([
    ['Chapter One', 'Opening sentence'],
    ['Chapter Two', 'Second sentence'],
  ]));

  const agent = makeAgent('session-outline-first');

  const outline = await execute(agent, 'read', { file_path: 'book.pdf', view: 'outline' });
  assert.equal(outline.res.isError, false, outline.text);
  assert.match(outline.text, /\(pdf document, 2 pages, outline; root docio:\/\/book\.pdf\)/u);
  assert.match(outline.text, /\(Explore: index\.txt \[2 pages\]\)/u);
  assert.equal(outline.res.value.documentDisclosure, undefined);

  const body = await execute(agent, 'read', { file_path: 'book.pdf', lines: '1-', limit: 3 });
  assert.equal(body.res.isError, false, body.text);
  assert.doesNotMatch(body.text, /\(pdf document; root|2 pages|\(Explore:/u);
  assert.match(body.text, /Next: file_path="docio:\/\/book\.pdf\/versions\/1\/reading\.txt" lines="4-"/u);
  assert.equal(body.res.value.documentDisclosure, 'compact');
});

test('multi-agent and distinct sessions isolate disclosure state independently', async t => {
  const { workspace, makeAgent, execute } = await createHost(t);
  await writeFile(join(workspace, 'shared.xlsx'), fixtureWorkbook([
    { name: 'Summary', rows: [{ cells: ['Total', 10] }] },
    { name: 'Hidden', state: 'hidden', rows: [{ cells: ['Secret'] }] },
  ]));

  const parent = makeAgent('session-parent');
  const child = makeAgent('session-subagent', parent);

  const parentFirst = await execute(parent, 'read', { file_path: 'shared.xlsx' });
  assert.equal(parentFirst.res.isError, false, parentFirst.text);
  assert.match(parentFirst.text, /2 sheets/u);
  assert.match(parentFirst.text, /\(Explore: index\.txt \[all 2 sheets, 1 unread\/hidden\]\)/u);

  const parentSecond = await execute(parent, 'read', { file_path: 'shared.xlsx' });
  assert.equal(parentSecond.res.isError, false, parentSecond.text);
  assert.doesNotMatch(parentSecond.text, /\(xlsx workbook|\(Explore:/u);
  assert.equal(parentSecond.res.value.documentDisclosure, 'compact');

  const childFirst = await execute(child, 'read', { file_path: 'shared.xlsx' });
  assert.equal(childFirst.res.isError, false, childFirst.text);
  assert.match(childFirst.text, /2 sheets/u);
  assert.match(childFirst.text, /\(Explore: index\.txt \[all 2 sheets, 1 unread\/hidden\]\)/u);

  const childSecond = await execute(child, 'read', { file_path: 'shared.xlsx' });
  assert.equal(childSecond.res.isError, false, childSecond.text);
  assert.doesNotMatch(childSecond.text, /\(xlsx workbook, 2 sheets|\(Explore:/u);
});

test('context compaction refreshes disclosure state only for the compacted session', async t => {
  const { ctx, workspace, makeAgent, execute } = await createHost(t);
  await writeFile(join(workspace, 'deck.pdf'), pdfDocumentBytes([
    ['Slide One', 'Body one'],
    ['Slide Two', 'Body two'],
  ]));

  const agentA = makeAgent('session-compact-a');
  const agentB = makeAgent('session-compact-b');

  await execute(agentA, 'read', { file_path: 'deck.pdf', limit: 2 });
  await execute(agentB, 'read', { file_path: 'deck.pdf', limit: 2 });

  const aCompactBefore = await execute(agentA, 'read', { file_path: 'deck.pdf', lines: '3-', limit: 2 });
  assert.doesNotMatch(aCompactBefore.text, /\(Explore:/u);

  ctx.emit('session/event', agentA.session, { type: 'compaction/end', seq: 10, time: Date.now(), data: {} });

  const aAfterCompaction = await execute(agentA, 'read', { file_path: 'deck.pdf', lines: '3-', limit: 2 });
  assert.match(aAfterCompaction.text, /\(pdf document, 2 pages; root docio:\/\/.*deck\.pdf\)/u);
  assert.match(aAfterCompaction.text, /\(Explore: index\.txt \[2 pages\]\)/u);

  const bUnaffected = await execute(agentB, 'read', { file_path: 'deck.pdf', lines: '3-', limit: 2 });
  assert.doesNotMatch(bUnaffected.text, /\(pdf document|\(Explore:/u);
  assert.equal(bUnaffected.res.value.documentDisclosure, 'compact');

  const aDeduplicatedAgain = await execute(agentA, 'read', { file_path: 'deck.pdf', lines: '1-', limit: 2 });
  assert.doesNotMatch(aDeduplicatedAgain.text, /\(Explore:/u);

  ctx.emit('session/event', agentA.session, {
    type: 'user/message',
    seq: 11,
    time: Date.now(),
    surfaceOp: { op: 'replace', startSeq: 1, endSeq: 9 },
    data: {},
  });

  const aAfterSurfaceReplace = await execute(agentA, 'read', { file_path: 'deck.pdf', lines: '1-', limit: 2 });
  assert.match(aAfterSurfaceReplace.text, /\(Explore: index\.txt \[2 pages\]\)/u);

  ctx.emit('agent/created', { agent: agentB, source: 'compact' });
  const bAfterRestartCompact = await execute(agentB, 'read', { file_path: 'deck.pdf', lines: '1-', limit: 2 });
  assert.match(bAfterRestartCompact.text, /\(Explore: index\.txt \[2 pages\]\)/u);
});

test('document version update re-discloses, while reading sub-leaves or failed calls does not prematurely consume disclosure', async t => {
  const { workspace, makeAgent, execute } = await createHost(t);
  const filePath = join(workspace, 'evolving.pdf');
  await writeFile(filePath, pdfDocumentBytes([['V1 Page 1'], ['V1 Page 2']]));

  const agent = makeAgent('session-subleaf-version');

  const failed = await execute(agent, 'read', { file_path: 'evolving.pdf', lines: '999-' });
  assert.equal(failed.res.isError, true);

  const leafFirst = await execute(agent, 'read', { file_path: 'evolving.pdf', pages: '1' });
  assert.equal(leafFirst.res.isError, false, leafFirst.text);

  const rootFirst = await execute(agent, 'read', { file_path: 'evolving.pdf', limit: 2 });
  assert.equal(rootFirst.res.isError, false, rootFirst.text);
  assert.match(rootFirst.text, /\(pdf document, 2 pages; root docio:\/\/evolving\.pdf\)/u);
  assert.match(rootFirst.text, /\(Explore: index\.txt \[2 pages\]\)/u);

  const rootSecond = await execute(agent, 'read', { file_path: 'evolving.pdf', lines: '3-', limit: 2 });
  assert.doesNotMatch(rootSecond.text, /\(Explore:/u);

  await writeFile(filePath, pdfDocumentBytes([['V2 Page 1'], ['V2 Page 2'], ['V2 Page 3']]));
  const v2First = await execute(agent, 'read', { file_path: 'evolving.pdf', limit: 2 });
  assert.equal(v2First.res.isError, false, v2First.text);
  assert.match(v2First.text, /The document content has changed/u);
  assert.match(v2First.text, /\(pdf document, 3 pages; root docio:\/\/evolving\.pdf\/versions\/2\)/u);
  assert.match(v2First.text, /\(Explore: index\.txt \[3 pages\]\)/u);

  const v2Second = await execute(agent, 'read', { file_path: 'evolving.pdf', lines: '3-', limit: 2 });
  assert.doesNotMatch(v2Second.text, /3 pages|\(Explore:|The document content has changed/u);
});

test('document-level notes are disclosed on first read (even at offset > 1), omitted on re-read, and restored after compaction', async t => {
  const { ctx, workspace, makeAgent, execute } = await createHost(t);
  await writeFile(join(workspace, 'scan.pdf'), pdfDocumentBytes([
    ['Page one text', 'Line two', 'Line three'],
    [],
    ['Page three text'],
  ]));

  const agent = makeAgent('session-doc-notes');

  const first = await execute(agent, 'read', { file_path: 'scan.pdf', lines: '3-', limit: 2 });
  assert.equal(first.res.isError, false, first.text);
  assert.match(first.text, /3 pages, 1 page without text layer/u);
  assert.match(first.text, /\(Explore: index\.txt \[3 pages, 1 scan\/no-text\]/u);
  assert.match(first.text, /No extractable text on page 2 \(1 of 3\)/u);

  const second = await execute(agent, 'read', { file_path: 'scan.pdf', lines: '1-', limit: 2 });
  assert.equal(second.res.isError, false, second.text);
  assert.doesNotMatch(second.text, /\(pdf document|3 pages|without text layer|\(Explore:|No extractable text/u);
  assert.equal(second.res.value.documentDisclosure, 'compact');

  ctx.emit('session/event', agent.session, { type: 'compaction/summary', seq: 4, time: Date.now(), data: {} });

  const afterCompact = await execute(agent, 'read', { file_path: 'scan.pdf', lines: '5-', limit: 2 });
  assert.equal(afterCompact.res.isError, false, afterCompact.text);
  assert.match(afterCompact.text, /3 pages, 1 page without text layer/u);
  assert.match(afterCompact.text, /\(Explore: index\.txt \[3 pages, 1 scan\/no-text\]/u);
  assert.match(afterCompact.text, /No extractable text on page 2 \(1 of 3\)/u);
});
