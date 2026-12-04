import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, writeFile, readdir, rm, mkdir, symlink } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { DocumentService } from '../dist/document-service.js';
import { SingleFlight, readArtifact, hashArtifact, ArtifactCache } from '../dist/cache.js';
import { sharePdfWorkers } from '../dist/pdf-worker-client.js';
import { workerEnvironment, WorkerSupervisor } from '../dist/worker-supervisor.js';
import { DocumentError } from '../dist/errors.js';

const pause = ms => new Promise(resolve => setTimeout(resolve, ms));
function source(bytes = Buffer.from('synthetic presentation'), extra = {}) {
  return { path: 'fixture.pptx', identity: 'opaque:fixture', version: 'v1',
    stat: async () => ({ version: 'v1', kind: 'file', size: bytes.length }),
    open: async function* () { yield bytes; }, ...extra };
}
async function temporary(t) {
  const dir = await mkdtemp(join(tmpdir(), 'dsh-document-service-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  return dir;
}
function fakeBackend(delay = 0) {
  return { parses: 0, renders: 0, disposed: false,
    async request(op, data, { signal } = {}) {
      if (op === 'health') return { parseFingerprint: 'test-parser-1', renderFingerprint: 'test-renderer-1' };
      if (op === 'parse') {
        this.parses++;
        await pause(delay);
        signal?.throwIfAborted();
        await writeFile(join(data.outputDir, 'document.json'), '{}');
        await writeFile(join(data.outputDir, 'view.txt'), 'one\ntwo\nthree\n');
        await writeFile(join(data.outputDir, 'line-index.json'), JSON.stringify({ totalLines: 3, blocks: [{ startLine: 1, endLine: 3, blockId: 'b1', locations: [{ page: 1 }] }] }));
        return { format: data.format, pageCount: 1, locationKind: 'slide', warnings: [], coverage: {}, totalLines: 3, parserFingerprint: 'test-parser-1', serializerVersion: 'test',
          artifacts: { document: 'document.json', view: 'view.txt', index: 'line-index.json' } };
      }
      this.renders++;
      const png = Buffer.alloc(24); Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]).copy(png); png.write('IHDR', 12); png.writeUInt32BE(100, 16); png.writeUInt32BE(100, 20);
      await writeFile(join(data.outputDir, 'page.png'), png);
      return { page: 1, pageCount: 1, width: 100, height: 100, renderer: 'test', renderFingerprint: 'test-renderer-1', warnings: [], artifacts: { image: 'page.png' } };
    },
    async dispose() { this.disposed = true; },
  };
}

test('shared jobs survive one cancelled waiter and abort only after all waiters leave', async () => {
  const flight = new SingleFlight();
  const first = new AbortController();
  let jobSignal;
  let complete;
  const a = flight.run('same', signal => { jobSignal = signal; return new Promise(resolve => { complete = resolve; }); }, first.signal);
  const b = flight.run('same', () => assert.fail('duplicate work'));
  first.abort();
  await assert.rejects(a, { code: 'FS_ABORTED' });
  assert.equal(jobSignal.aborted, false);
  complete('done');
  assert.equal(await b, 'done');
  const cancel = new AbortController();
  const c = flight.run('next', signal => new Promise((resolve, reject) => signal.addEventListener('abort', () => reject(new Error('cancelled')))), cancel.signal);
  cancel.abort();
  await assert.rejects(c, { code: 'FS_ABORTED' });
  await flight.close();
});

test('same content coalesces, repeat reads authorize and snapshot again, render leaves view stable', async t => {
  const cacheDir = await temporary(t);
  const worker = fakeBackend(40);
  const service = new DocumentService({}, { officeWorker: worker, rendererWorker: worker, workspace: cacheDir });
  t.after(() => service.close());
  let reads = 0;
  const bytes = Buffer.from('synthetic presentation');
  const input = source(bytes, { open: async function* () { reads++; yield bytes; } });
  const parse = () => service.derive('parse', { source: input, format: 'pptx' });
  const [a, b] = await Promise.all([parse(), parse()]);
  assert.equal(worker.parses, 1);
  assert.equal(reads, 2);
  assert.equal(a.metadata.derivedId, b.metadata.derivedId);
  assert.equal(a.artifacts['view.txt'].toString(), 'one\ntwo\nthree\n');
  assert.equal(JSON.parse(a.artifacts['line-index.json']).blocks[0].blockId, 'b1');
  assert.deepEqual(a.artifacts, b.artifacts);
  await service.render({ source: source(Buffer.from('%PDF-fixture'), { path: 'fixture.pdf' }), format: 'pdf', page: 1 });
  const again = await parse();
  assert.equal(again.metadata.derivedId, a.metadata.derivedId);
  assert.equal(worker.parses, 1);
  await assert.rejects(service.derive('parse', { source: source(undefined, { stat: async () => { throw Object.assign(new Error('access denied'), { code: 'FS_PERMISSION_DENIED' }); } }), format: 'pptx' }), { code: 'FS_PERMISSION_DENIED' });
  assert.deepEqual(await readdir(join(service.root, 'jobs')), []);
});

test('snapshot detects drift, unknown-size oversized inputs, and malformed worker artifacts', async t => {
  const cacheDir = await temporary(t);
  const worker = fakeBackend();
  const service = new DocumentService({ maxInputBytes: 32 }, { officeWorker: worker, workspace: cacheDir });
  t.after(() => service.close());
  let stats = 0;
  await assert.rejects(service.derive('parse', { source: source(undefined, { stat: async () => ({ version: ++stats === 1 ? 'v1' : 'v2', kind: 'file' }) }), format: 'pptx' }), { code: 'DOCUMENT_SOURCE_CHANGED' });
  await assert.rejects(service.derive('parse', { source: source(Buffer.alloc(33), { stat: async () => ({ version: 'v1', kind: 'file' }) }), format: 'pptx' }), { code: 'DOCUMENT_TOO_LARGE' });
  assert.equal(worker.parses, 0);
  worker.request = async op => op === 'health' ? { parseFingerprint: 'malicious' } : { parserFingerprint: 'malicious', artifacts: { document: '../secret' } };
  await assert.rejects(service.derive('parse', { source: source(), format: 'pptx' }), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  assert.equal(service.cache.entries.size, 0);
  assert.deepEqual(await readdir(join(service.root, 'jobs')), []);
});

test('page rendering intersects attachment, plugin and worker dimension budgets before health, render and cache lookup', async t => {
  const workspace = await temporary(t);
  const worker = fakeBackend(), request = worker.request.bind(worker), observed = [];
  worker.request = async (op, data, options) => {
    assert.ok(Number.isInteger(data.config.maxImageDimension));
    assert.ok(data.config.maxImageDimension <= 16384, 'worker rejects oversized dimension even on health');
    observed.push([op, data.config.maxImageDimension]);
    return request(op, data, options);
  };
  const service = new DocumentService({}, { workspace, rendererWorker: worker });
  t.after(() => service.close());
  const args = { source: source(), format: 'pdf', page: 1, derivation: { wordLayout: 'fixture-layout' } };
  await service.derive('render_page', { ...args, imageLimits: { maxImageDimension: 100000 } });
  assert.deepEqual(observed, [['health', 8192], ['render_page', 8192]]);
  observed.length = 0;
  await service.derive('render_page', { ...args, imageLimits: { maxImageDimension: 8192 } });
  assert.deepEqual(observed, [['health', 8192]], 'equivalent effective budgets reuse the rendered artifact');
  observed.length = 0;
  await service.derive('render_page', { ...args, imageLimits: { maxImageDimension: 1024 } });
  assert.deepEqual(observed, [['health', 1024], ['render_page', 1024]]);

  for (const [configured, expected] of [[512, 512], [32768, 16384]]) {
    const scoped = new DocumentService({ maxImageDimension: configured }, { workspace, rendererWorker: worker });
    t.after(() => scoped.close());
    observed.length = 0;
    await scoped.derive('render_page', { ...args, imageLimits: { maxImageDimension: 65536 } });
    assert.deepEqual(observed, [['health', expected], ['render_page', expected]]);
  }
});

for (const snapshotDelay of [0, 60]) test(`cancelled initiating caller preserves a joined waiter's snapshot (snapshot delay ${snapshotDelay}ms)`, { timeout: 10000 }, async t => {
  const cacheDir = await temporary(t);
  const worker = fakeBackend();
  const parsing = Promise.withResolvers();
  const releaseParse = Promise.withResolvers();
  const joined = Promise.withResolvers();
  t.after(() => releaseParse.resolve());
  const request = worker.request.bind(worker);
  let parseSignal;
  let snapshotFile;
  worker.request = async (op, data, options) => {
    if (op === 'parse') {
      parseSignal = options.signal;
      snapshotFile = data.source;
      parsing.resolve();
      await releaseParse.promise;
      assert.equal((await readFile(snapshotFile)).toString(), 'synthetic presentation');
    }
    return request(op, data, options);
  };
  const service = new DocumentService({}, { officeWorker: worker, workspace: cacheDir });
  t.after(() => service.close());
  const run = service.flights.run.bind(service.flights);
  service.flights.run = (key, ...args) => {
    const result = run(key, ...args);
    if (service.flights.flights.get(key)?.waiters === 2) joined.resolve();
    return result;
  };
  const cancel = new AbortController();
  const first = service.derive('parse', { source: source(), format: 'pptx', signal: cancel.signal });
  const outcome = first.catch(error => error);
  await Promise.race([parsing.promise, first]);
  const second = service.derive('parse', { source: source(undefined, {
    open: async function* () { await pause(snapshotDelay); yield Buffer.from('synthetic presentation'); },
  }), format: 'pptx' });
  second.catch(() => {});
  await Promise.race([joined.promise, second]);
  cancel.abort();
  assert.equal((await outcome).code, 'FS_ABORTED');
  assert.equal(parseSignal.aborted, false);
  assert.equal((await readFile(snapshotFile)).toString(), 'synthetic presentation');
  releaseParse.resolve();
  assert.equal((await second).artifacts['view.txt'].toString(), 'one\ntwo\nthree\n');
  assert.equal(worker.parses, 1);
  assert.deepEqual(await readdir(join(service.root, 'jobs')), []);
});

test('artifact containment rejects traversal, oversized data and symlink escapes', async t => {
  const directory = await temporary(t);
  await writeFile(join(directory, 'ok'), '1234');
  assert.equal((await readArtifact(directory, 'ok', 4)).toString(), '1234');
  assert.equal(await hashArtifact(directory,'ok',4),createHash('sha256').update('1234').digest('hex'));
  await assert.rejects(readArtifact(directory, '../outside', 10), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  await assert.rejects(hashArtifact(directory, '../outside', 10), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  await assert.rejects(hashArtifact(directory, 'ok', 3), {code:'DOCUMENT_TOO_LARGE'});
  const large=Buffer.alloc(2*1024*1024+7,123);large[1024*1024+3]=5;
  await writeFile(join(directory,'large'),large);
  assert.equal(await hashArtifact(directory,'large',large.length),createHash('sha256').update(large).digest('hex'));
  await assert.rejects(readArtifact(directory, 'ok', 3), error => error.code === 'DOCUMENT_TOO_LARGE'
    && error.details.actual === 4 && error.details.limit === 3 && error.details.unit === 'bytes');
  await mkdir(join(directory, 'job'));
  try { await symlink(directory, join(directory, 'job', 'alias'), process.platform === 'win32' ? 'junction' : 'dir'); }
  catch (error) { if (error.code === 'EPERM') return; throw error; }
  await assert.rejects(readArtifact(join(directory, 'job'), 'alias/ok', 4), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  await assert.rejects(hashArtifact(join(directory, 'job'), 'alias/ok', 4), { code: 'DOCUMENT_WORKER_PROTOCOL' });
});

test('cache bounds eviction and discards oversize entries without deleting attachments', async t => {
  const directory = await temporary(t);
  const cache = new ArtifactCache(directory, 350);
  await cache.put('a'.repeat(64), { stable: true }, { 'view.txt': Buffer.alloc(100) });
  assert.ok(await cache.get('a'.repeat(64)));
  await cache.put('b'.repeat(64), { stable: true }, { 'view.txt': Buffer.alloc(100) });
  assert.equal(await cache.get('a'.repeat(64)), null);
  assert.ok(await cache.get('b'.repeat(64)));
  await cache.put('c'.repeat(64), {}, { 'view.txt': Buffer.alloc(1000) });
  assert.equal(await cache.get('c'.repeat(64)), null);
  assert.equal((await readdir(directory)).some(name => name.startsWith('.partial')), false);
});

test('a cache entry is admitted by its metadata and recorded sizes before any artifact is read', async t => {
  const directory = await temporary(t);
  const cache = new ArtifactCache(directory, 1 << 20), key = 'd'.repeat(64);
  await cache.put(key, { pages: 3 }, { 'view.txt': Buffer.alloc(100), 'raw.json': Buffer.alloc(300) });
  const seen = [];
  const hit = await cache.get(key, undefined, entry => { seen.push({ metadata: entry.metadata, sizes: { ...entry.sizes } }); });
  assert.deepEqual(seen, [{ metadata: { pages: 3 }, sizes: { 'view.txt': 100, 'raw.json': 300 } }]);
  assert.equal(hit.artifacts['raw.json'].length, 300);
  await rm(join(directory, key, 'raw.json'));
  await assert.rejects(cache.get(key, undefined, () => { throw Object.assign(new Error('over budget'), { code: 'DOCUMENT_TOO_LARGE' }); }), { code: 'DOCUMENT_TOO_LARGE' });
  await assert.rejects(cache.get(key), { code: 'ENOENT' });
  assert.equal(cache.entries.get(key).pins, 0);
  assert.equal(await cache.get('e'.repeat(64), undefined, () => { throw new Error('no entry, no admission'); }), null);
});

test('a cached artifact can be copied into a private job without sharing its inode', async t => {
  const directory = await temporary(t);
  const cache = new ArtifactCache(directory, 1 << 20), key = 'a'.repeat(64);
  const bytes = Buffer.alloc(64 * 1024, 42), target = join(directory, 'target');
  await cache.put(key, { type: 'normalized' }, { 'normalized.bin': bytes });
  assert.deepEqual(await cache.copyArtifact(key, 'normalized.bin', target), { type: 'normalized' });
  assert.deepEqual(await readFile(target), bytes);
  await writeFile(target, Buffer.alloc(bytes.length));
  assert.deepEqual((await cache.get(key)).artifacts['normalized.bin'], bytes);
  await assert.rejects(cache.copyArtifact(key, 'normalized.bin', target), { code: 'EEXIST' });
  assert.equal((await readFile(target))[0], 0);
});

test('sequential PDF operations reuse a warm process while overlapping lanes remain independent', async () => {
  const calls = [];
  const blocked = Promise.withResolvers();
  const fake = name => ({
    child: null, queue: [], current: null, generation: 0,
    async request(op) {
      if (!this.child) { this.child = { exitCode: null, signalCode: null }; this.generation++; }
      calls.push(`${name}:${op}`);
      if (op === 'render_page') {
        this.current = op;
        await blocked.promise;
        this.current = null;
      }
      return {};
    },
    async stopProcess() { calls.push(`${name}:stop`); this.child = null; },
    async dispose() { calls.push(`${name}:dispose`); },
  });
  const shared = sharePdfWorkers(fake('first'), fake('second'));
  await shared.text.request('pdf_text_page');
  const prior = shared.text.generation;
  const render = shared.renderer.request('render_page');
  assert.notEqual(shared.text.generation, prior);
  try {
    await shared.text.request('pdf_text_page');
    assert.deepEqual(calls, ['first:pdf_text_page', 'first:render_page', 'second:pdf_text_page']);
    await shared.releaseIdle();
    assert.equal(calls.at(-1), 'second:stop');
  } finally { blocked.resolve(); await render; }
  await Promise.all([shared.text.dispose(), shared.renderer.dispose()]);
  assert.deepEqual(calls.slice(-2), ['first:dispose', 'second:dispose']);
});

test('overlapping idle PDF release requests share the in-progress shutdown', async () => {
  const stopped = Promise.withResolvers();
  let stopCalls = 0, secondReleased = false;
  const worker = { child: {}, queue: [], stopProcess() { stopCalls++; return this.stopping = stopped.promise; } };
  const shared = sharePdfWorkers(worker, { child: null });
  const first = shared.releaseIdle();
  const second = shared.releaseIdle().then(() => { secondReleased = true; });
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(stopCalls, 1);
  assert.equal(secondReleased, false);
  stopped.resolve();
  await Promise.all([first, second]);
  assert.equal(secondReleased, true);
});

test('worker environment excludes arbitrary credentials and spawn failure is actionable', async t => {
  const directory = await temporary(t);
  process.env.DOCUMENT_TEST_SECRET = 'must-not-reach-worker';
  try { assert.equal(workerEnvironment(directory).DOCUMENT_TEST_SECRET, undefined); }
  finally { delete process.env.DOCUMENT_TEST_SECRET; }
  const supervisor = new WorkerSupervisor({ root: directory }, { executable: join(directory, 'missing-node'), args: [], cwd: directory });
  t.after(() => supervisor.dispose());
  await assert.rejects(supervisor.request('health', {}, { timeoutMs: 1000 }), { code: 'DOCUMENT_BACKEND_UNAVAILABLE' });
});

test('close waits for shared cleanup even after the final waiter cancelled', async () => {
  const flight = new SingleFlight();
  const controller = new AbortController();
  let cleanupComplete = false;
  const waiting = flight.run('cleanup', signal => new Promise((resolve, reject) => {
    signal.addEventListener('abort', async () => { await pause(30); cleanupComplete = true; reject(new Error('cancelled')); });
  }), controller.signal);
  controller.abort();
  await assert.rejects(waiting, { code: 'FS_ABORTED' });
  await flight.close();
  assert.equal(cleanupComplete, true);
});

test('duplicates join before worker health and discard unused snapshots while the parse runs', async t => {
  const cacheDir = await temporary(t);
  const worker = fakeBackend();
  const original = worker.request.bind(worker);
  const barrier = Promise.withResolvers();
  const parseStarted = Promise.withResolvers();
  t.after(() => barrier.resolve());
  let parsing = false;
  let healthCalls = 0;
  worker.request = async (op, ...args) => {
    if (op === 'health') { healthCalls++; if (parsing) await barrier.promise; }
    if (op === 'parse') { parsing = true; parseStarted.resolve(); await barrier.promise; }
    return original(op, ...args);
  };
  const service = new DocumentService({}, { officeWorker: worker, workspace: cacheDir });
  t.after(() => service.close());
  const cancel = new AbortController();
  const first = service.derive('parse', { source: source(), format: 'pptx', signal: cancel.signal });
  const outcome = first.catch(error => error);
  await Promise.race([parseStarted.promise, first]);
  const duplicates = [];
  for (let i = 0; i < 5; i++) {
    duplicates.push(service.derive('parse', { source: source(), format: 'pptx' }));
    await pause(15);
  }
  const joinedBy = Date.now() + 5000;
  while ((await readdir(join(service.root, 'jobs'))).length > 1 && Date.now() < joinedBy) await pause(10);
  assert.equal((await readdir(join(service.root, 'jobs'))).length, 1);
  assert.equal(healthCalls, 1, 'Joining a flight cannot queue a health check behind it');
  cancel.abort();
  assert.equal((await outcome).code, 'FS_ABORTED');
  barrier.resolve();
  assert.equal((await Promise.all(duplicates)).length, 5);
  assert.equal(worker.parses, 1);
});

test('valid JSON with invalid indexes and changed backend versions never commits cache', async t => {
  const cacheDir = await temporary(t);
  const worker = fakeBackend();
  const original = worker.request.bind(worker);
  let invalid = 'index';
  worker.request = async (op, data, options) => {
    const result = await original(op, data, options);
    if (op === 'parse') {
      if (invalid === 'index') await writeFile(join(data.outputDir, 'line-index.json'), '{"blocks":{},"totalLines":3}');
      else result.parserFingerprint = 'changed-during-processing';
    }
    return result;
  };
  const service = new DocumentService({}, { officeWorker: worker, workspace: cacheDir });
  t.after(() => service.close());
  await assert.rejects(service.derive('parse', { source: source(), format: 'pptx' }), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  assert.equal(service.cache.entries.size, 0);
  invalid = 'fingerprint';
  await assert.rejects(service.derive('parse', { source: source(), format: 'pptx' }), { code: 'DOCUMENT_BACKEND_CHANGED' });
  assert.equal(service.cache.entries.size, 0);
});

test('failed process termination retains private artifacts and close reports failure', async t => {
  const cacheDir = await temporary(t);
  const worker = fakeBackend();
  worker.request = async op => {
    if (op === 'health') return { parseFingerprint: 'test-parser-1' };
    worker.cleanupFailure = new DocumentError('DOCUMENT_PROCESS_CLEANUP_FAILED', 'Synthetic termination failure');
    throw worker.cleanupFailure;
  };
  worker.dispose = async () => { throw worker.cleanupFailure; };
  const service = new DocumentService({}, { officeWorker: worker, workspace: cacheDir });
  await assert.rejects(service.derive('parse', { source: source(), format: 'pptx' }), { code: 'DOCUMENT_PROCESS_CLEANUP_FAILED' });
  assert.equal((await readdir(join(service.root, 'jobs'))).length, 1);
  await assert.rejects(service.close(), { code: 'DOCUMENT_PROCESS_CLEANUP_FAILED' });
  assert.equal((await readdir(join(service.root, 'jobs'))).length, 1);
});

test('view identity depends on semantic parsing settings, not installation paths or rendering budgets', async t => {
  const cacheDir = await temporary(t);
  const a = new DocumentService({ renderDpi: 72 }, { officeWorker: fakeBackend(), workspace: join(cacheDir, 'a') });
  const b = new DocumentService({ renderDpi: 144, parseTimeoutMs: 300000 }, { officeWorker: fakeBackend(), workspace: join(cacheDir, 'b') });
  t.after(() => Promise.all([a.close(), b.close()]));
  const [first, second] = await Promise.all([a.derive('parse', { source: source(), format: 'pptx' }), b.derive('parse', { source: source(), format: 'pptx' })]);
  assert.equal(first.metadata.derivedId, second.metadata.derivedId);
  assert.deepEqual(first.artifacts['view.txt'], second.artifacts['view.txt']);
});
