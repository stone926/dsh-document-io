import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdir, mkdtemp, readFile, readdir, rm, stat, utimes, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { gunzipSync } from 'node:zlib';
import { addressedDigest, addressedDigestName, addressedName, replaceFile, storeAddressed, storeAddressedFile } from '../dist/addressed-files.js';
import { ResourceRegistry, hash, jsonBytes } from '../dist/resource-registry.js';

async function setup(t) {
  const directory = await mkdtemp(join(tmpdir(), 'docio-addressed-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  return directory;
}

test('content is stored under the name of its digest and a stored file is left untouched', async t => {
  const directory = await setup(t), bytes = Buffer.from('published evidence 正文'), name = addressedName(bytes, 'json');
  assert.equal(name, `${hash(bytes)}.json`);
  await storeAddressed(directory, name, bytes);
  assert.deepEqual(await readFile(join(directory, name)), bytes);
  const past = new Date(Date.now() - 3_600_000);
  await utimes(join(directory, name), past, past);
  const before = (await stat(join(directory, name))).mtimeMs;
  await storeAddressed(directory, name, bytes);
  assert.equal((await stat(join(directory, name))).mtimeMs, before);
  assert.deepEqual(await readdir(directory), [name]);
});

test('a file that holds other bytes under the name is replaced by the content of the name', async t => {
  const directory = await setup(t), bytes = Buffer.from('x'.repeat(5000)), name = addressedName(bytes, 'payload');
  for (const damaged of [Buffer.alloc(0), bytes.subarray(0, 100), Buffer.from('y'.repeat(5000)), Buffer.concat([bytes, bytes])]) {
    await writeFile(join(directory, name), damaged);
    await storeAddressed(directory, name, bytes);
    assert.deepEqual(await readFile(join(directory, name)), bytes);
  }
  assert.deepEqual(await readdir(directory), [name]);
});

test('stores of one name that are in flight together write the file once', async t => {
  const directory = await setup(t), bytes = Buffer.from('shared node'.repeat(4000)), name = addressedName(bytes, 'payload');
  const other = Buffer.from('another node'), otherName = addressedName(other, 'payload');
  await Promise.all([...Array.from({ length: 12 }, () => storeAddressed(directory, name, bytes)), storeAddressed(directory, otherName, other)]);
  assert.deepEqual(await readFile(join(directory, name)), bytes);
  assert.deepEqual(await readFile(join(directory, otherName)), other);
  assert.deepEqual((await readdir(directory)).sort(), [name, otherName].sort());
});

test('a name that is no regular file is refused, and a missing directory is an error', async t => {
  const directory = await setup(t), bytes = Buffer.from('evidence'), name = addressedName(bytes, 'bin');
  await mkdir(join(directory, name));
  await assert.rejects(storeAddressed(directory, name, bytes), { code: 'DOCUMENT_STORAGE_UNAVAILABLE' });
  await assert.rejects(storeAddressed(join(directory, 'absent'), name, bytes), { code: 'ENOENT' });
});

test('replacing a file keeps the complete new content and observes cancellation', async t => {
  const directory = await setup(t), target = join(directory, 'registry.json'), staging = join(directory, '.staging');
  await writeFile(target, 'old');
  await writeFile(staging, 'new');
  await replaceFile(staging, target);
  assert.equal(await readFile(target, 'utf8'), 'new');
  await writeFile(staging, 'newer');
  const controller = new AbortController();
  controller.abort();
  await assert.rejects(replaceFile(staging, target, controller.signal), { code: 'FS_ABORTED' });
  assert.equal(await readFile(target, 'utf8'), 'new');
});

test('the name of stored content states its digest and other names state none', () => {
  const digest = hash(Buffer.from('content'));
  assert.equal(addressedDigestName(digest, 'jsonl'), `${digest}.jsonl`);
  assert.equal(addressedDigest(`${digest}.jsonl`), digest);
  assert.equal(addressedDigest(addressedName(Buffer.from('content'), 'png')), digest);
  for (const name of ['source.bin', `${digest}`, `${digest}.`, `${digest.toUpperCase()}.json`, `${digest.slice(1)}.json`, `x${digest}.json`, `${digest}.json.tmp`, `${digest}.JSON`]) {
    assert.equal(addressedDigest(name), undefined, name);
  }
});

test('a produced file is moved under the name of its content and its source is consumed', async t => {
  const directory = await setup(t), jobs = join(directory, 'jobs'), store = join(directory, 'store');
  await mkdir(jobs); await mkdir(store);
  const bytes = Buffer.from('graph rows '.repeat(5000)), name = addressedName(bytes, 'jsonl'), produced = join(jobs, 'word-graph.jsonl');
  await writeFile(produced, bytes);
  await storeAddressedFile(store, name, produced);
  assert.deepEqual(await readFile(join(store, name)), bytes);
  assert.deepEqual(await readdir(jobs), []);
  const past = new Date(Date.now() - 3_600_000);
  await utimes(join(store, name), past, past);
  const before = (await stat(join(store, name))).mtimeMs;
  await writeFile(produced, bytes);
  await storeAddressedFile(store, name, produced);
  assert.equal((await stat(join(store, name))).mtimeMs, before);
  assert.deepEqual(await readdir(jobs), []);
  for (const damaged of [Buffer.alloc(0), bytes.subarray(0, 100), Buffer.concat([bytes, bytes])]) {
    await writeFile(join(store, name), damaged);
    await writeFile(produced, bytes);
    await storeAddressedFile(store, name, produced);
    assert.deepEqual(await readFile(join(store, name)), bytes);
  }
  assert.deepEqual(await readdir(store), [name]);
});

test('moves and stores of one name that are in flight together leave one complete file', async t => {
  const directory = await setup(t), jobs = join(directory, 'jobs'), store = join(directory, 'store');
  await mkdir(jobs); await mkdir(store);
  const bytes = Buffer.from('shared reading '.repeat(4000)), name = addressedName(bytes, 'json');
  const produced = Array.from({ length: 6 }, (_, index) => join(jobs, `reading-${index}.json`));
  await Promise.all(produced.map(file => writeFile(file, bytes)));
  await Promise.all([...produced.map(file => storeAddressedFile(store, name, file)), storeAddressed(store, name, bytes)]);
  assert.deepEqual(await readFile(join(store, name)), bytes);
  assert.deepEqual(await readdir(store), [name]);
  assert.deepEqual(await readdir(jobs), []);
});

test('a missing produced file and a name that is no regular file are errors', async t => {
  const directory = await setup(t), bytes = Buffer.from('evidence'), name = addressedName(bytes, 'bin');
  await assert.rejects(storeAddressedFile(directory, name, join(directory, 'absent.bin')), { code: 'ENOENT' });
  await mkdir(join(directory, name));
  await writeFile(join(directory, 'produced.bin'), bytes);
  await assert.rejects(storeAddressedFile(directory, name, join(directory, 'produced.bin')), { code: 'DOCUMENT_STORAGE_UNAVAILABLE' });
});

test('a registry stores a produced file after verifying its digest and names stored files for readers', async t => {
  const workspace = await setup(t), registry = new ResourceRegistry(workspace), sourceBytes = Buffer.from('source bytes');
  const source = { sourcePath: 'stored.docx', sourceIdentity: 'stored', sourceHash: hash(sourceBytes), world: 'test', scope: 'session' };
  const recipe = { version: 'test', intent: 'text' };
  const state = await registry.findOrCreate(hash(jsonBytes({ source, recipe })), source, 'docx', recipe, sourceBytes);
  const jobs = join(workspace, 'jobs'), bytes = Buffer.from('{"lines":["stored"]}');
  await mkdir(jobs);
  await writeFile(join(jobs, 'reading.json'), bytes);
  await assert.rejects(registry.putFile(state, jobs, 'reading.json', 'f'.repeat(64), 'json'), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  assert.deepEqual(await readdir(jobs), ['reading.json'], 'a file with another digest than stated stays where it was produced');
  const name = await registry.putFile(state, jobs, 'reading.json', hash(bytes), 'json');
  assert.equal(name, `${hash(bytes)}.json`);
  assert.deepEqual(await registry.bytes(state, name), bytes);
  assert.deepEqual(await readdir(jobs), []);
  const directory = await registry.directory(state.mount);
  assert.deepEqual(await registry.storedFile(state, name), { file: join(directory, name), sha256: hash(bytes) });
  assert.deepEqual(await registry.storedFile(state, 'source.bin'), { file: join(directory, 'source.bin'), sha256: hash(sourceBytes) });
  await assert.rejects(registry.storedFile(state, 'state.json'), { code: 'DOCUMENT_RESOURCE_NOT_FOUND' });
});

test('addressed JSON uses its uncompressed digest and enforces its decoded byte budget', async t => {
  const workspace = await setup(t), registry = new ResourceRegistry(workspace), sourceBytes = Buffer.from('source bytes');
  const source = { sourcePath: 'grid.xlsx', sourceIdentity: 'stored', sourceHash: hash(sourceBytes), world: 'test', scope: 'session' };
  const recipe = { version: 'test', intent: 'text' };
  const state = await registry.findOrCreate(hash(jsonBytes({ source, recipe })), source, 'xlsx', recipe, sourceBytes);
  const bytes = jsonBytes({ rows: Array.from({ length: 4096 }, (_, index) => ({ index, label: '重复的来源证据' })) });
  const name = await registry.putBytes(state, bytes, 'json');
  const directory = await registry.directory(state.mount);
  const encoded = await readFile(join(directory, name));
  assert.equal(name, `${hash(bytes)}.json`);
  assert.ok(encoded.length < bytes.length / 2);
  assert.deepEqual(gunzipSync(encoded), bytes);
  assert.deepEqual(await registry.bytes(state, name), bytes);
  await registry.verifyBytes(state, name, observed => assert.deepEqual(observed, bytes));
  await assert.rejects(new ResourceRegistry(workspace, bytes.length - 1).bytes(state, name), { code: 'DOCUMENT_TOO_LARGE' });

  const txt = await registry.putBytes(state, bytes, 'txt');
  assert.deepEqual(await readFile(join(directory, txt)), bytes);
  encoded[encoded.length - 8] ^= 1;
  await writeFile(join(directory, name), encoded);
  await assert.rejects(registry.verifyBytes(state, name), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
});
