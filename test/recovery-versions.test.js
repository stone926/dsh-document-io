import assert from 'node:assert/strict';
import { rm } from 'node:fs/promises';
import test from 'node:test';
import { DocumentService } from '../dist/document-service.js';
import { currentRecoveryMode, withRecoveryMode } from '../dist/recovery-policy.js';
import { NodeDocumentJobs } from '../dist/node-document-jobs.js';
import { memorySource } from './core-facts-fixtures.js';
import { customCffAlphaPdf } from './pdf-native-fixture.js';
import { workspaceTemporary } from './workspace-temporary.js';

test('a queued Node document job executes under its caller policy', async () => {
  const jobs = new NodeDocumentJobs(1);
  const blocked = Promise.withResolvers();
  const first = withRecoveryMode('strict', () => jobs.run(async () => {
    await blocked.promise;
    return currentRecoveryMode();
  }));
  const second = withRecoveryMode('heuristic', () => jobs.run(async () => currentRecoveryMode()));
  blocked.resolve();
  assert.deepEqual(await Promise.all([first, second]), ['strict', 'heuristic']);
});

test('concurrent PDF requests, full and sliced caches, and restart preserve bound recovery policy', { timeout: 30000 }, async t => {
  const workspace = await workspaceTemporary('docio-recovery-versions-');
  const service = new DocumentService({}, { workspace });
  const options = { source: memorySource('recovery.pdf', customCffAlphaPdf()), format: 'pdf' };
  const worker = service.pdfTextWorker;
  const request = worker.request.bind(worker);
  const blocked = Promise.withResolvers();
  const started = Promise.withResolvers();
  const requests = [];
  let paused = false;
  worker.request = async (op, args, limits) => {
    requests.push({ op, mode: args.recoveryMode });
    if (op === 'pdf_text_document' && args.recoveryMode === 'strict' && !paused) {
      paused = true;
      started.resolve();
      await blocked.promise;
    }
    return request(op, args, limits);
  };
  t.after(async () => {
    blocked.resolve();
    await service.close();
    await rm(workspace, { recursive: true, force: true });
  });
  const pendingStrict = service.readResource(options);
  try {
    await Promise.race([started.promise, pendingStrict.then(() => assert.fail('strict extraction did not enter the worker'))]);
    service.config.recoveryMode = 'heuristic';
    const heuristic = await service.readResource(options);
    assert.equal(heuristic.source.version, 2);
    assert.ok(heuristic.lines.some(line => line.text === 'α'));
    assert.ok(heuristic.lines.some(line => line.text === 'αα'));
  } finally {
    blocked.resolve();
  }
  const strict = await pendingStrict;
  assert.equal(strict.source.version, 1);
  assert.ok(strict.lines.some(line => line.text === '[unknown symbol]'));
  const alias = strict.source.mount;
  const registry = service.resources.registry;
  const registered = async version => registry.load((await registry.resolveVersion(alias, version)).mount);
  assert.notEqual((await registered(1)).recipe.backend, (await registered(2)).recipe.backend);
  const [strictPage, heuristicPage] = await Promise.all([
    service.derivePdfDocumentText({ ...options, page: 1, recoveryMode: 'strict' }),
    service.derivePdfDocumentText({ ...options, page: 1, recoveryMode: 'heuristic' }),
  ]);
  assert.match(strictPage.artifacts['reading.txt'].toString(), /\[unknown symbol\]/u);
  assert.match(heuristicPage.artifacts['reading.txt'].toString(), /α/u);
  assert.notEqual(strictPage.metadata.derivedId, heuristicPage.metadata.derivedId);
  assert.equal(requests.filter(({ op }) => op === 'pdf_text_page').length, 0);

  const restarted = new DocumentService({}, { workspace });
  try {
    const active = await restarted.readResource({ ...options, resourceUri: `docio://${alias}` });
    assert.equal(active.source.version, 3);
    assert.deepEqual(active.lines, strict.lines);
    const modes = await Promise.all([1, 2, 3].map(async version => (await registered(version)).recipe.recoveryMode));
    assert.deepEqual(modes, ['strict', 'heuristic', 'strict']);
    const history = await restarted.readResource({ ...options, resourceUri: `docio://${alias}/versions/2` });
    assert.equal(history.source.version, 2);
    assert.ok(history.lines.some(line => line.text === 'α'));
    const [first, third] = await Promise.all([registered(1), registered(3)]);
    assert.notEqual(first.mount, third.mount);
    assert.equal(first.recipe.backend, third.recipe.backend);
  } finally {
    await restarted.close();
  }
});
