import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, open, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DocumentService } from '../dist/document-service.js';
import { DocumentError } from '../dist/errors.js';
import { hash } from '../dist/resource-registry.js';
import { projectWordResource } from '../dist/word-projector.js';
import { loadVirtualJsonLines } from '../dist/virtual-json-lines.js';
import { publishWordEvidence, writeWordEvidence } from '../dist/word-evidence-output.js';
import { docx } from './word-docx-fixture.js';
import { fixtureWordReader } from './word-fixture-reader.js';

const routes = ['data.json', 'source-map.json'];
const payload = Buffer.from('Word source fixture');
const source = {
  path: 'word-evidence.docx', identity: 'word-evidence.docx', world: 'test', version: '1',
  stat: async () => ({ kind: 'file', version: '1', size: payload.length }),
  open: async function* () { yield payload; },
};

function graphOf(total) {
  const body = { id: 'body', kind: 'body', route: 'body', rootIds: [] };
  const objects = [], representations = [];
  for (let index = 1; index <= total; index++) {
    const paragraph = `p${index}`, span = `t${index}`, rep = `r${index}`;
    const locator = { kind: 'ooxml', part: 'word/document.xml', nodePath: [0, index] };
    const text = `${index} 段落内容 🧭 ${'跨越来源行宽的完整词条内容 '.repeat(6)}`;
    body.rootIds.push(paragraph);
    objects.push({ sourceId: paragraph, kind: 'paragraph', storyId: 'body', parentId: null, route: `body/paragraphs/${index}`,
      locator, childIds: [span], attributes: {}, representationIds: [], issueIds: [] });
    objects.push({ sourceId: span, kind: 'text', storyId: 'body', parentId: paragraph, route: `body/texts/${index}`,
      locator: { ...locator, nodePath: [...locator.nodePath, 0] }, childIds: [], attributes: { text, disposition: 'represented' }, representationIds: [rep], issueIds: [] });
    representations.push({ id: rep, sourceId: span, kind: 'text', text, status: 'ready', admission: 'accepted' });
  }
  return { schemaVersion: 'word-graph-v1', source: { format: 'docx', origin: 'original', sha256: hash(payload) },
    stories: [body], objects, representations, issues: [], coverage: {} };
}

async function fixture(t, graph, config = {}) {
  const workspace = await mkdtemp(join(tmpdir(), 'word-evidence-windows-'));
  const worker = { async request(op) { assert.fail(`Unexpected worker operation ${op}`); }, async dispose() {} };
  const wordReader = fixtureWordReader(() => graph);
  const service = new DocumentService(config, { workspace, officeWorker: worker, wordReader });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  const args = { source, format: 'docx' };
  const bound = await service.resources.bind({ ...args, intent: 'text' });
  const { registry, word } = service.resources;
  const call = route => ({ ...args, resourceUri: registry.uri(bound.state.mount, route) });
  return { args, bound, call, registry, word, service };
}

test('Word inventory continuations authenticate the graph and load only stored display lines', async t => {
  const { service, word, call } = await fixture(t, graphOf(700));
  for (const route of ['index.txt', 'issues.txt', 'diagnostics.json']) {
    const request = call(route);
    const all = await service.resources.readNavigation(request);
    const first = await service.resources.read({ ...request, limit: 2 });
    assert.equal(first.resourceUri, all.resourceUri);
    const original = word.graph;
    word.graph = async () => assert.fail('Warm inventory should not expand the source graph.');
    try {
      const offset = Math.min(3, all.totalLines);
      const next = await service.resources.read({ ...request, resourceUri: first.resourceUri, offset, limit: 2 });
      assert.deepEqual(next.lines.map(line => line.text), all.lines.slice(offset - 1, offset + 1));
    } finally { word.graph = original; }
  }
});

test('Word evidence reaches late lines beyond whole-view limits and caps the selected window', async t => {
  const graph = graphOf(700);
  const { service, registry, word, bound, call } = await fixture(t, graph,
    { maxViewBytes: 2048, readMaxBytes: 600, readMaxLineLength: 160, maxArtifactBytes: 1024 * 1024 });
  const options = { ...word.options(bound.state), maxOutputBytes: 20 * 1024 * 1024 };
  for (const route of routes) {
    const expected = projectWordResource(graph, route, options).lines;
    const request = call(route);
    const offset = expected.length - 4;
    const cold = await service.readResource({ ...request, offset, limit: 3 });
    assert.equal(cold.totalLines, expected.length);
    assert.deepEqual(cold.lines.map(line => line.text), expected.slice(offset - 1, offset + 2));
    const pinned = { ...request, resourceUri: cold.resourceUri };
    const first = await service.readResource({ ...pinned, limit: 80 });
    assert.equal(first.totalLines, expected.length);
    assert.ok(first.lines.length < 80);
    assert.deepEqual(first.lines.map(line => line.text), expected.slice(0, first.lines.length));
    const state = await registry.load(bound.state.mount);
    const index = JSON.parse(String(await registry.bytes(state, state.word.evidence[route].artifact)));
    assert.ok(index.lines.chunks.length > 2);

    const preceding = word.graph;
    word.graph = async () => assert.fail('A persisted evidence window must not decode the graph.');
    const firstBlock = index.lines.chunks[0][2];
    const file = await open(join(await registry.directory(state.mount), firstBlock.file), 'r+');
    const original = Buffer.alloc(1);
    assert.equal((await file.read(original, 0, 1, firstBlock.offset)).bytesRead, 1);
    try {
      await file.write(Buffer.from([original[0] ^ 0xff]), 0, 1, firstBlock.offset);
      const tail = await service.readResource({ ...pinned, offset, limit: 3 });
      assert.equal(tail.resourceUri, first.resourceUri);
      assert.equal(tail.totalLines, expected.length);
      assert.deepEqual(tail.lines, expected.slice(offset - 1, offset + 2).map((text, index) => ({ number: offset + index, text })));
      await assert.rejects(service.readResource({ ...pinned, offset: 1 }), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
      const end = await service.readResource({ ...pinned, offset: expected.length + 1 });
      assert.deepEqual(end.lines, []);
      await assert.rejects(service.readResource({ ...pinned, offset: expected.length + 2 }), { code: 'DOCUMENT_OFFSET_OUT_OF_RANGE' });
    } finally {
      await file.write(original, 0, 1, firstBlock.offset);
      await file.close();
      word.graph = preceding;
    }
    await assert.rejects(service.resources.readNavigation(request), { code: 'DOCUMENT_TOO_LARGE' });
    await assert.rejects(service.exportResource({ ...request, exportFormat: 'json' }), { code: 'DOCUMENT_TOO_LARGE' });
  }
});

test('Word evidence shares its versioned URI with the complete reading and verifies chunk and source integrity', async t => {
  const graph = graphOf(4);
  graph.inventory = { large: '🧭'.repeat(70000) };
  const { service, registry, bound, call } = await fixture(t, graph, { readMaxBytes: 300000 });
  for (const route of routes) {
    const request = call(route);
    const navigation = await service.resources.readNavigation(request);
    const pinned = { ...request, resourceUri: navigation.resourceUri };
    const first = await service.readResource({ ...pinned, limit: 6 });
    assert.equal(first.resourceUri, navigation.resourceUri);
    assert.equal(first.totalLines, navigation.totalLines);
    assert.deepEqual(first.lines.map(line => line.text), navigation.lines.slice(0, 6));
    if (route === 'data.json') {
      const offset = navigation.lines.findIndex(line => line.includes('"large"')) + 1;
      const acrossChunks = await service.readResource({ ...pinned, offset, limit: 2 });
      assert.deepEqual(acrossChunks.lines.map(line => line.text), navigation.lines.slice(offset - 1, offset + 1));
    }
  }
  const route = 'source-map.json', request = call(route), state = await registry.load(bound.state.mount);
  const index = JSON.parse(String(await registry.bytes(state, state.word.evidence[route].artifact)));
  const directory = await registry.directory(state.mount);
  const chunk = join(directory, index.lines.chunks[0][2].file);
  const saved = await readFile(chunk);
  await writeFile(chunk, Buffer.alloc(saved.length, 'x'));
  await assert.rejects(service.readResource(request), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  await writeFile(chunk, saved);
  await writeFile(join(directory, state.word.graphArtifact), 'changed');
  await assert.rejects(service.readResource(request), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
});

test('Word evidence line generation matches the full projector with escaped scalars and exact source offsets', async t => {
  const graph = graphOf(18);
  graph.representations[0].text = '[page source]\u2028 line\nsecond 🧭 source line';
  graph.inventory = { large: '🧭'.repeat(70000) };
  const { bound, registry, word } = await fixture(t, graph, { readMaxLineLength: 80 });
  const { state } = bound, options = word.options(state);
  const directory = await mkdtemp(join(tmpdir(), 'word-evidence-pack-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  for (const route of routes) {
    const expected = projectWordResource(graph, route, options);
    const built = await writeWordEvidence(graph, `${hash(payload)}.jsonl`, route, word.readingRequest(state), directory, registry.maxBytes);
    const artifact = await publishWordEvidence(registry, state, directory, built);
    const index = JSON.parse(String(await registry.bytes(state, artifact)));
    assert.equal(index.lines.total, expected.lines.length);
    assert.deepEqual(await loadVirtualJsonLines(registry, state, index.lines, { offset: 1, limit: index.lines.total, maxBytes: Infinity }), expected.lines);
    assert.equal(index.view.semanticQuality, expected.semanticQuality);
    assert.deepEqual(index.view.alerts, expected.alerts);
  }
});

async function nativeEvidenceFixture(t) {
  const workspace = await mkdtemp(join(tmpdir(), 'word-eager-evidence-'));
  const worker = { async request(op) { assert.fail(`Unexpected worker operation ${op}`); }, async dispose() {} };
  const service = new DocumentService({}, { workspace, officeWorker: worker });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  const document = docx('<w:p><w:r><w:t>Native evidence first 🧭</w:t></w:r></w:p>');
  const input = { ...source, stat: async () => ({ kind: 'file', version: '1', size: document.length }),
    open: async function* () { yield document; } };
  const args = { source: input, format: 'docx' };
  const { registry, word } = service.resources;
  const bound = await service.resources.bind({ ...args, intent: 'text' });
  const { state } = bound;
  const call = route => ({ ...args, resourceUri: registry.uri(state.mount, route), limit: 40 });
  return { service, args, registry, word, bound, state, call };
}

test('the native Word reader indexes only the requested evidence while its graph is live', async t => {
  const { service, args, registry, word, state, call } = await nativeEvidenceFixture(t);
  const graph = word.graph;
  word.graph = async () => assert.fail('The host must not decode a graph that is handled by the Word reader.');
  const build = service.wordReader.build.bind(service.wordReader);
  const evidence = service.wordReader.evidence.bind(service.wordReader);
  const calls = [];
  service.wordReader.build = async (request, signal) => { calls.push(['build', request.evidence, request.skipReading]); return build(request, signal); };
  service.wordReader.evidence = async (request, signal) => { calls.push(['evidence', request.route]); return evidence(request, signal); };
  const data = await service.readResource(call('data.json'));
  assert.ok(data.totalLines > data.lines.length);
  const afterData = await registry.load(state.mount);
  assert.ok(afterData.word.graphArtifact);
  assert.deepEqual(Object.keys(afterData.word.evidence), ['data.json']);
  assert.deepEqual(afterData.word.projections, {});
  assert.deepEqual(calls, [['build', 'data.json', true]]);
  const map = await service.readResource(call('source-map.json'));
  assert.ok(map.lines.some(line => line.text.includes('"spans"')));
  assert.deepEqual(calls, [['build', 'data.json', true], ['evidence', 'source-map.json']]);
  word.graph = graph;
  const body = await service.readResource({ ...args, limit: 1 });
  assert.equal(body.lines[0].text, 'Native evidence first 🧭');
});

for (const mode of ['worker', 'publication']) test(`a failed ${mode} sidecar leaves the shared graph ready for other callers`, async t => {
  const { service, registry, word, bound, state, call } = await nativeEvidenceFixture(t);
  const entered = Promise.withResolvers(), release = Promise.withResolvers();
  const build = service.wordReader.build.bind(service.wordReader);
  let builds = 0;
  service.wordReader.build = async (request, signal) => {
    builds++;
    entered.resolve();
    await release.promise;
    if (mode === 'worker') await writeFile(join(request.outputDir, 'pack-0.wordjson'), 'a conflicting staging file');
    return build(request, signal);
  };
  const putFile = registry.putFile;
  if (mode === 'publication') registry.putFile = async function (...args) {
    if (args[4] === 'wordjson') throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Evidence pack could not be installed.');
    return putFile.apply(this, args);
  };

  const evidence = word.ensureGraph(bound, 'data.json');
  await entered.promise;
  const results = Promise.allSettled([evidence, word.ensureGraph(bound), word.ensureGraph(bound, 'source-map.json'),
    word.ensureGraph(bound, 'data.json')]);
  release.resolve();
  const [failed, metadata, otherRoute, sameRoute] = await results;
  const expectedCode = mode === 'worker' ? 'DOCUMENT_OPERATION_FAILED' : 'DOCUMENT_STORAGE_UNAVAILABLE';
  assert.equal(failed.status, 'rejected');
  assert.equal(failed.reason.code, expectedCode);
  if (mode === 'worker') assert.equal(failed.reason.stage, 'evidence');
  assert.equal(sameRoute.status, 'rejected');
  assert.equal(sameRoute.reason.code, expectedCode);
  assert.equal(metadata.status, 'fulfilled');
  assert.equal(otherRoute.status, 'fulfilled');
  assert.equal(builds, 1);
  const persisted = await registry.load(state.mount);
  assert.equal(persisted.word.graphArtifact, metadata.value.word.graphArtifact);
  assert.equal(persisted.word.graphArtifact, otherRoute.value.word.graphArtifact);
  assert.equal(persisted.word.evidence, undefined);
  await registry.verifyBytes(persisted, persisted.word.graphArtifact);

  registry.putFile = putFile;
  const retried = await service.readResource(call('data.json'));
  assert.ok(retried.lines.length);
  assert.equal(builds, 1, 'the evidence retry uses the already-published graph');
});
