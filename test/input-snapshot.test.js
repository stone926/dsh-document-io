import { compoundFile, rootWith } from './cfb-fixture.js';
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readdir, readFile, rm, stat } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { createHash } from 'node:crypto';
import { DocumentService } from '../dist/document-service.js';
import { resolveSource } from '../dist/host/source.js';

async function setup(t) {
  const workspace = await mkdtemp(join(tmpdir(), 'docio-input-snapshot-'));
  const worker = { request: async () => { throw new Error('This test starts no worker.'); }, dispose: async () => {} };
  const service = new DocumentService({}, { workspace, officeWorker: worker });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  const bytes = Buffer.concat([Buffer.from('%PDF-1.7\n'), Buffer.alloc(300000, 0x61)]);
  const state = { opened: 0, version: 'v1' };
  const source = { path: 'staged.pdf', identity: 'staged.pdf', version: 'v1', world: 'input-snapshot', scope: 'test',
    stat: async () => ({ kind: 'file', version: state.version, size: bytes.length }),
    open: async function* () { state.opened += 1; yield bytes.subarray(0, 100000); yield bytes.subarray(100000); } };
  return { service, workspace, bytes, state, source, sha256: createHash('sha256').update(bytes).digest('hex') };
}

test('a job takes the bytes its call staged under a second name and keeps them after the call ends', async t => {
  const { service, workspace, bytes, state, source, sha256 } = await setup(t);
  const jobs = [];
  await service.withInputSnapshot({ source, format: 'pdf', workspace }, async routed => {
    const staged = service.routedSnapshot(routed.source);
    assert.equal(staged.hash, sha256);
    for (const format of ['pdf', 'pdf']) {
      const job = await service.snapshot(routed.source, format);
      jobs.push(job);
      assert.deepEqual([job.hash, job.version], [sha256, 'v1']);
      assert.notEqual(job.directory, staged.directory);
      const [stagedFile, jobFile] = await Promise.all([stat(staged.file, { bigint: true }), stat(job.file, { bigint: true })]);
      assert.equal(jobFile.ino, stagedFile.ino);
      assert.equal(jobFile.size, BigInt(bytes.length));
    }
    assert.notEqual(jobs[0].directory, jobs[1].directory);
  });
  assert.equal(state.opened, 1);
  for (const job of jobs) {
    assert.ok((await readFile(job.file)).equals(bytes));
    await rm(job.directory, { recursive: true });
  }
});

test('a source outside a staged call is copied and digested, and a changed source is refused', async t => {
  const { service, workspace, bytes, state, source, sha256 } = await setup(t);
  const job = await service.snapshot(source, 'pdf');
  assert.equal(state.opened, 1);
  assert.equal(job.hash, sha256);
  assert.ok((await readFile(job.file)).equals(bytes));
  assert.equal((await stat(job.file)).nlink, 1);
  await rm(job.directory, { recursive: true });
  await service.withInputSnapshot({ source, format: 'pdf', workspace }, async routed => {
    state.version = 'v2';
    await assert.rejects(service.snapshot(routed.source, 'pdf'), error => error.code === 'DOCUMENT_SOURCE_CHANGED');
    state.version = 'v1';
  });
});

test('a registered reading creates its shared input only on the first job, including concurrent page requests', async t => {
  const { service, source, state, sha256, workspace } = await setup(t);
  const jobs = join(service.root, 'jobs');
  await service.ready;
  await service.withReadingInput(source, 'pdf', sha256, async () => {});
  assert.equal(state.opened, 0);
  const snapshots = await service.withReadingInput(source, 'pdf', sha256, async () => {
    const pages = await Promise.all([service.snapshot(source, 'pdf'), service.snapshot(source, 'pdf')]);
    assert.notEqual(pages[0].directory, pages[1].directory);
    assert.equal((await stat(pages[0].file, { bigint: true })).ino, (await stat(pages[1].file, { bigint: true })).ino);
    state.version = 'v2';
    await assert.rejects(service.snapshot(source, 'pdf'), { code: 'DOCUMENT_SOURCE_CHANGED' });
    state.version = 'v1';
    return pages;
  });
  assert.equal(state.opened, 1);
  for (const page of snapshots) {
    assert.equal((await stat(page.file)).isFile(), true);
    await rm(page.directory, { recursive: true });
  }
  assert.deepEqual(await readdir(jobs), []);
  await service.withInputSnapshot({ source, format: 'pdf', workspace }, async routed =>
    service.withReadingInput(routed.source, 'pdf', sha256, async () => {
      const job = await service.snapshot(routed.source, 'pdf');
      assert.equal(state.opened, 2);
      await rm(job.directory, { recursive: true });
    }));
  assert.deepEqual(await readdir(jobs), []);
});

test('failed or canceled shared input jobs release their staging directory', async t => {
  const { service, state, source, sha256 } = await setup(t);
  await assert.rejects(service.withReadingInput(source, 'pdf', 'different', () => service.snapshot(source, 'pdf')),
    { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  const controller = new AbortController();
  const cancel = { ...source, open: async function* (signal) {
    controller.abort();
    yield* source.open(signal);
  } };
  await assert.rejects(service.withReadingInput(cancel, 'pdf', sha256, () =>
    service.snapshot(cancel, 'pdf', controller.signal)), { code: 'FS_ABORTED' });
  assert.equal(state.opened, 2);
  assert.deepEqual(await readdir(join(service.root, 'jobs')), []);
});

test('PDF recognition uses the authorized stream prefix even when it spans multiple chunks', async t => {
  const { service, bytes, source } = await setup(t);
  const staged = await service.snapshot({ ...source, open: async function* () {
    yield bytes.subarray(0, 2); yield bytes.subarray(2);
  } }, 'docx');
  assert.equal(await service.detectSnapshotFormat(staged, 'docx', undefined, () =>
    assert.fail('PDF format detection reread the complete staged file')), 'pdf');
});

test('CFB identification reads its staged directory without loading the source as one buffer', async t => {
  const { service, source } = await setup(t);
  const bytes = compoundFile(rootWith({ name: 'Workbook' }));
  const staged = await service.snapshot({ ...source, stat: async () => ({ kind: 'file', version: source.version, size: bytes.length }),
    open: async function* () { yield bytes.subarray(0, 3); yield bytes.subarray(3); } }, 'doc');
  assert.equal(await service.detectSnapshotFormat(staged, 'doc', undefined, () => assert.fail('CFB input was read twice')), 'xls');
});

test('a provider window that ends at the reported file size does not require another open', async t => {
  const { service, bytes } = await setup(t);
  const target = { targetKey: 'snapshot-target', displayPath: 'staged.pdf' };
  const windows = [];
  const fs = {
    resolve: async () => target,
    stat: async () => ({ type: 'file', version: 'v1', size: bytes.length }),
    readByteRange: async (_, { offset, length }) => {
      windows.push(offset);
      return bytes.subarray(offset, offset + length);
    },
  };
  const { source } = await resolveSource({ fs }, {}, target.displayPath, bytes.length + 1);
  const snapshot = await service.snapshot(source, 'pdf');
  assert.deepEqual(windows, [0]);
  assert.deepEqual(await readFile(snapshot.file), bytes);

  fs.stat = async () => ({ type: 'file', version: 'v1', size: bytes.length - 1 });
  const underestimated = await resolveSource({ fs }, {}, target.displayPath, bytes.length + 1);
  await assert.rejects(service.snapshot(underestimated.source, 'pdf'), { code: 'DOCUMENT_SOURCE_CHANGED' });
  assert.deepEqual(windows, [0, 0, bytes.length]);
});
