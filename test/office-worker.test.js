import assert from 'node:assert/strict';
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import test from 'node:test';
import { DEFAULTS } from '../dist/document-service.js';
import { writeDoctorPresentation } from '../dist/doctor-presentation.js';
import { OfficeWorker } from '../dist/office-worker-client.js';
import { packOfficeResult, unpackOfficeResult } from '../dist/office-result.js';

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
  await writeDoctorPresentation(source);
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
