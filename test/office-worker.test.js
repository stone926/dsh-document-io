import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import test from 'node:test';
import { DocumentService, DEFAULTS } from '../dist/document-service.js';
import { makePptx } from './host-document-fixture.js';
import { OfficeWorker } from '../dist/office/office-worker-client.js';
import { packOfficeResult, unpackOfficeResult } from '../dist/office/office-result.js';

test('Office metadata exceeding a frame retains the full diagnostics and removes the private artifact', async t => {
  const root = await mkdtemp(join(tmpdir(), 'docio-office-metadata-'));
  t.after(() => rm(root, { recursive: true, force: true }));
  const source = join(root, 'source.pptx');
  const result = { warnings: Array.from({ length: 3000 }, (_, i) => 'Recorded source location for slide ' + i) };
  const wire = await packOfficeResult(result, source);
  assert.ok(JSON.stringify(wire).length < 200);
  assert.deepEqual(await unpackOfficeResult(wire, source), result);
  assert.deepEqual(await readdir(root), []);
  await assert.rejects(unpackOfficeResult({ metadataFile: '../source.pptx' }, source), { code: 'DOCUMENT_WORKER_PROTOCOL' });
});

test('the Office worker confines legacy preparation inputs and outputs to its private root', async t => {
  const root = await mkdtemp(join(tmpdir(), 'docio-office-root-'));
  const outside = await mkdtemp(join(tmpdir(), 'docio-office-outside-'));
  const worker = new OfficeWorker(DEFAULTS, root);
  t.after(async () => {
    await worker.dispose();
    await Promise.all([root, outside].map(d => rm(d, { recursive: true, force: true })));
  });
  const bytes = Buffer.alloc(512);
  const external = join(outside, 'source.xls'), local = join(root, 'source.xls');
  await Promise.all([external, local].map(name => writeFile(name, bytes)));
  for (const data of [{ source: external, outputDir: join(root, 'job') }, { source: local, outputDir: outside }]) {
    await assert.rejects(worker.request('prepare_legacy', { ...data, format: 'xls' }), { code: 'DOCUMENT_PROTOCOL_ERROR' });
  }
  assert.deepEqual(await readFile(external), bytes);
});


test('single slides reuse the Office child and a completed deck releases it before publication', async t => {
  const root = await mkdtemp(join(tmpdir(), 'docio-office-idle-'));
  const source = join(root, 'source.pptx'), worker = new OfficeWorker(DEFAULTS, root);
  t.after(async () => { await worker.dispose(); await rm(root, { recursive: true, force: true }); });
  await writeFile(source, makePptx([{ text: 'docio presentation text' }]));
  const health = await worker.request('health', { format: 'pptx' });
  assert.equal(worker.child, null);
  const data = { source, format: 'pptx', parserFingerprint: health.parseFingerprint };
  assert.equal((await worker.request('parse', { ...data, page: 1, outputDir: join(root, 'page') })).page, 1);
  assert.ok(worker.child?.pid);
  const generation = worker.generation;
  assert.equal((await worker.request('parse', { ...data, page: 1, outputDir: join(root, 'same-page') })).page, 1);
  assert.equal(worker.generation, generation);
  assert.equal((await worker.request('parse', { ...data, outputDir: join(root, 'all') })).pageCount, 1);
  assert.equal(worker.child, null);
});


test('a native allocation failure retires the worker before processing the queued frame', async t => {
  const root = await mkdtemp(join(tmpdir(), 'docio-office-memory-'));
  t.after(() => rm(root, { recursive: true, force: true }));
  const server = new URL('../dist/node-worker-server.js', import.meta.url).href;
  const script = "import { serveWorker } from " + JSON.stringify(server) +
    "; await serveWorker('Office', async () => { throw new Error('reading failed', {cause: Object.assign(new Error('allocation'), {code:'ENOMEM'})}); });";
  const frames = ['first', 'second'].map(id => JSON.stringify({ id, protocolVersion: 1, op: 'inspect' })).join('\n') + '\n';
  const child = spawnSync(process.execPath, ['--input-type=module', '-e', script], {
    env: { ...process.env, DSH_DOCUMENT_WORKER_ROOT: root }, input: frames, encoding: 'utf8', timeout: 10000, windowsHide: true,
  });
  assert.equal(child.status, 0, child.stderr);
  const reply = JSON.parse(child.stdout.trim());
  assert.equal(reply.id, 'first');
  assert.equal(reply.retireWorker, true);
  assert.deepEqual([reply.error.code, reply.error.reason, reply.error.retryable], ['DOCUMENT_TOO_LARGE', 'memory-exhausted', true]);
});


test('native DOC reading and version identity are independent of converter availability', async t => {
  const workspace = await mkdtemp(join(tmpdir(), 'docio-doc-fallback-'));
  let provider;
  const service = new DocumentService({}, { workspace, getOfficeProvider: () => provider });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  const bytes = await readFile(new URL('./fixtures/office/simple.doc', import.meta.url));
  const source = { path: 'sample.doc', identity: 'sample.doc', version: '1', scope: 'test', world: 'test',
    stat: async () => ({ kind: 'file', version: '1', size: bytes.length }), open: async function* () { yield bytes; } };
  const args = { source, format: 'doc', limit: 10 };
  const requests = [], native = service.officeWorker.request.bind(service.officeWorker);
  service.officeWorker.request = (op, ...data) => { requests.push(op); return native(op, ...data); };
  await service.readResource(args);
  const before = await service.resources.bind(args);
  await service.readResource(args);
  assert.equal(requests.filter(op => op === 'word_binary').length, 1);
  assert.equal(requests.includes('word_prepare_doc'), false);
  assert.equal(before.state.recipe.normalizationGeneration, undefined);
  provider = { generation: 'new-converter', convertTo() { throw new Error('Binding does not start conversion'); } };
  const after = await service.resources.bind(args);
  assert.equal(after.state.mount, before.state.mount);
  assert.equal(after.version, before.version);
  const replay = await service.readResource(args);
  assert.match(replay.lines[0].text, /Word 97-SR2/);
  assert.equal(requests.filter(op => op === 'word_binary').length, 1);
});


test('DOC field budgets cross the worker boundary and participate in its reading recipe', async t => {
  const { docBookmarkFixture } = await import('./doc-bookmark-fixture.js');
  const workspace = await mkdtemp(join(tmpdir(), 'docio-doc-budget-'));
  const bounded = new DocumentService({ maxWordBookmarkFieldCandidates: 1 }, { workspace });
  const normal = new DocumentService({}, { workspace });
  t.after(async () => { await Promise.all([normal.close(), bounded.close()]); await rm(workspace, { recursive: true, force: true }); });
  await bounded.ready;
  const source = join(bounded.root, 'fixture.doc'), outputDir = join(bounded.root, 'prepared');
  await writeFile(source, docBookmarkFixture({ occurrences: 2 }).bytes);
  const result = await bounded.officeWorker.request('word_prepare_doc', { format: 'doc', source, outputDir });
  const preparation = JSON.parse(await readFile(join(outputDir, result.artifacts.preparation)));
  assert.equal(preparation.candidateAccounting.candidateLimit, 1);
  assert.equal(preparation.candidateAccounting.omittedCandidateCount, 1);
  assert.equal(await normal.resources.backendIdentity('docx'), await bounded.resources.backendIdentity('docx'));
  assert.notEqual(await normal.resources.backendIdentity('doc'), await bounded.resources.backendIdentity('doc'));
});
