import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, readdir, rm, stat, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { gunzipSync } from 'node:zlib';
import { ResourcePayloads, jsonLines, prettyJson, resourceDigest } from '../dist/resource-payloads.js';
import { ResourceRegistry, hash, jsonBytes } from '../dist/resource-registry.js';
import { DecodedStates } from '../dist/decoded-states.js';
import { Config, resolveConfig } from '../dist/config.js';
import { workspaceTemporary } from './workspace-temporary.js';

async function setup(t, budget = 4096) {
  const directory = await mkdtemp(join(tmpdir(), 'docio-payload-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  return { directory, store: new ResourcePayloads(directory, budget) };
}
const files = async directory => (await readdir(directory)).filter(name => name.endsWith('.payload'));

test('compressed payloads retain their logical node names and selected leaf locators', async t => {
  const { directory } = await setup(t), leaf = { type: 'text', lines: Array.from({ length: 240 }, () => 'Repetitive evidence 正文') };
  const indexed = new Map([[leaf, undefined]]), store = new ResourcePayloads(directory, 64 * 1024, undefined, indexed);
  const root = await store.save({ leaf });
  const locator = indexed.get(leaf), stored = await readFile(join(directory, locator.payload));
  const logical = gunzipSync(stored);
  assert.ok(stored.length < logical.length / 2);
  assert.equal(locator.payload, `${hash(logical)}.payload`);
  assert.deepEqual(await store.load(locator.payload, locator.key), leaf);
  assert.deepEqual(await store.load(root), { leaf });
});

test('selected leaf pointers refer to the same bounded payload nodes as the complete state', async t => {
  const { directory } = await setup(t), small = { type: 'text', lines: ['Small leaf'] }, large = { type: 'text', lines: Array.from({ length: 3000 }, (_, i) => `line ${i} 😀`) };
  const indexed = new Map([[small, undefined], [large, undefined]]), store = new ResourcePayloads(directory, 4096, undefined, indexed);
  const root = await store.save({ resources: { small, large }, unrelated: 'Separate evidence' });
  const all = await store.load(root);
  for (const [value, pointer] of indexed) {
    assert.match(pointer.payload, /^[a-f\d]{64}\.payload$/); assert.notEqual(pointer.payload, root);
    assert.deepEqual(await store.load(pointer.payload, pointer.key), value);
  }
  assert.deepEqual(all.resources, { small, large });
  const largeNode = JSON.parse(await readFile(join(directory, indexed.get(large).payload), 'utf8'));
  const refs = JSON.stringify(largeNode).match(/[a-f\d]{64}\.payload/g).filter(name => name !== indexed.get(small).payload);
  assert.ok(refs.length); await writeFile(join(directory, refs[0]), 'tampered');
  await assert.rejects(store.load(root), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  await assert.rejects(store.load(indexed.get(large).payload, indexed.get(large).key), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  assert.deepEqual(await store.load(indexed.get(small).payload, indexed.get(small).key), small);
});

test('payload trees round-trip large nested values, Unicode, empty values and ordered JSON without whole-value serialization', async t => {
  const { directory, store } = await setup(t);
  const value = {
    lines: Array.from({ length: 4000 }, (_, i) => `line ${i} ${'正文😀\\\"'.repeat(10)}`),
    raw: { sheets: [{ cells: Array.from({ length: 2000 }, (_, i) => ({ address: `A${i}`, value: i, formula: '=SUM(B1:B3)', nil: null })) }] },
    largeString: '😀\ud800\n\\\"'.repeat(10000), empty: [[], {}, '', null, false], absent: undefined,
    special: JSON.parse('{"__proto__":{"safe":true},"constructor":"literal"}'),
  };
  const name = await store.save(value);
  const restored = await new ResourcePayloads(directory, 4096).load(name);
  assert.deepEqual(restored, JSON.parse(JSON.stringify(value)));
  assert.equal(resourceDigest(restored), hash(jsonBytes(value)));
  for (const name of await files(directory)) assert.ok((await stat(join(directory, name))).size <= 4096);
});

test('identical large IR, reading lines and JSON projections reuse content-addressed blobs', async t => {
  const { directory, store } = await setup(t);
  const raw = { cells: Array.from({ length: 2000 }, (_, i) => ({ address: `A${i}`, text: `value ${i}` })) };
  await store.save(raw);
  const before = await files(directory);
  const lines = JSON.stringify(raw, null, 2).split('\n');
  const value = { raw, lines };
  const first = await store.save(value);
  const after = await files(directory);
  assert.ok(after.length - before.length <= 3, 'JSON lines are a derivation of raw, not a second saved representation');
  assert.deepEqual(await store.load(first), value);
  const repeated = await store.save({ resource: value, journal: value, another: structuredClone(value) });
  assert.ok((await files(directory)).length - after.length <= 3, 'repeated resources share all large payload nodes');
  const restored = await store.load(repeated);
  assert.deepEqual(restored, { resource: value, journal: value, another: value });
  assert.notStrictEqual(restored.resource.raw, restored.journal.raw, 'cached payloads produce independent mutable values');
  restored.resource.raw.cells[0].text = 'changed';
  assert.equal(restored.journal.raw.cells[0].text, 'value 0');
  const previousFiles = await files(directory);
  assert.equal(await store.save({ resource: value, journal: value, another: structuredClone(value) }), repeated);
  assert.deepEqual(await files(directory), previousFiles);
  const changed = { raw, lines: [...lines, 'extra evidence'] };
  assert.deepEqual(await store.load(await store.save(changed)), changed);
});

test('each payload load rechecks content after a prior successful load', async t => {
  const { directory, store } = await setup(t);
  const name = await store.save({ resource: { lines: ['published'] }, journal: { lines: ['published'] } });
  assert.deepEqual(await store.load(name), { resource: { lines: ['published'] }, journal: { lines: ['published'] } });
  const original = await readFile(join(directory, name));
  await writeFile(join(directory, name), original.toString().replace('published', 'tampered'));
  await assert.rejects(store.load(name), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
});

test('payload corruption, missing nodes and unsafe references cannot be read as published content', async t => {
  const { directory, store } = await setup(t);
  const name = await store.save({ lines: ['published'] });
  const original = await readFile(join(directory, name));
  await writeFile(join(directory, name), original.toString().replace('published', 'corrupted'));
  await assert.rejects(store.load(name), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  await rm(join(directory, name));
  await assert.rejects(store.load(name), { code: 'ENOENT' });
  await assert.rejects(store.load('../registry.json'), { code: 'DOCUMENT_STORAGE_UNAVAILABLE' });
});

test('saving a value again restores the nodes that an interrupted or damaged write left under their names', async t => {
  const { directory, store } = await setup(t);
  const value = { lines: Array.from({ length: 600 }, (_, index) => `line ${index} ${'正文'.repeat(8)}`), sealed: true };
  const name = await store.save(value);
  const nodes = await files(directory);
  assert.ok(nodes.length > 3);
  const originals = new Map(await Promise.all(nodes.map(async node => [node, await readFile(join(directory, node))])));
  const [truncated, altered, removed] = nodes.filter(node => node !== name);
  await writeFile(join(directory, truncated), originals.get(truncated).subarray(0, 7));
  await writeFile(join(directory, altered), Buffer.from(originals.get(altered)).fill(0x20, 4, 12));
  await rm(join(directory, removed));
  await writeFile(join(directory, name), '');
  await assert.rejects(store.load(name), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  assert.equal(await store.save(value), name);
  for (const [node, bytes] of originals) assert.deepEqual(await readFile(join(directory, node)), bytes, node);
  assert.deepEqual(await store.load(name), value);
  assert.deepEqual((await readdir(directory)).filter(node => !node.endsWith('.payload')), []);
});

test('cancelled payload publication leaves no partial blobs or temporary files', async t => {
  const { directory } = await setup(t);
  const controller = new AbortController();
  const store = new ResourcePayloads(directory, 4096, controller.signal);
  const values = Array.from({ length: 1000 }, (_, i) => `${i} ${'x'.repeat(100)}`);
  Object.defineProperty(values, 999, { get() { controller.abort(); return 'cancel'; } });
  await assert.rejects(store.save(values), { code: 'FS_ABORTED' });
  const names = await readdir(directory);
  assert.ok(names.length > 0, 'cancellation happens after publishing some immutable nodes');
  assert.ok(names.every(name => /^[0-9a-f]{64}\.payload$/.test(name)));
  for (const name of names) assert.equal(hash(await readFile(join(directory, name))), name.slice(0, 64));
});

test('registry failures retain the committed pointer and subsequent writes and restarts preserve the reading prefix', async t => {
  const { directory } = await setup(t);
  const registry = new ResourceRegistry(directory, 4096);
  const source = { sourcePath: 'large.xlsx', sourceIdentity: 'test', sourceHash: hash(Buffer.from('source')), scope: 'test', world: 'test' };
  const state = await registry.findOrCreate(hash('key'), source, 'xlsx', {}, Buffer.from('source'));
  const lines = Array.from({ length: 4000 }, (_, i) => `${i} ${'text'.repeat(20)}`);
  await registry.locked(state.mount, current => {
    current.journal.lines = lines;
    registry.publish(current, 'reading.txt', { lines, references: [], alerts: [] });
  });
  const mount = await registry.directory(state.mount), pointer = join(mount, 'registry.json');
  const committed = await readFile(pointer);
  assert.ok(committed.length < 1024);
  assert.deepEqual(Object.keys(JSON.parse(committed)), ['version', 'mount', 'payload']);
  await assert.rejects(registry.locked(state.mount, current => {
    current.journal.lines.push('uncommitted');
    current.failures['oversized-key'.repeat(1000)] = { message: 'cannot fit an index entry' };
  }), { code: 'DOCUMENT_TOO_LARGE', reason: 'payload-budget-exceeded' });
  assert.deepEqual(await readFile(pointer), committed);
  assert.deepEqual((await registry.load(state.mount)).journal.lines, lines);
  assert.ok(!(await readdir(mount)).some(name => /^\.(registry|payload|lock)-/.test(name)));
  await registry.locked(state.mount, current => { current.journal.lines.push('next committed line'); });
  const restored = await new ResourceRegistry(directory, 4096).load(state.mount);
  assert.deepEqual(restored.journal.lines, [...lines, 'next committed line']);
  registry.verify(restored.resources['reading.txt']);
});

test('a payload tree decodes to the JSON value of what was saved', async t => {
  const { store } = await setup(t);
  const sparse = ['first', , 'third'];
  const prototypeKey = JSON.parse('{"__proto__": {"own": true}, "plain": 1}');
  const raw = { cells: [{ address: 'A1', value: -0 }, { address: 'B2', value: null }] };
  const value = {
    version: 6, absent: undefined, numbers: [NaN, Infinity, -Infinity, -0, 0.1, 1e21], sparse, undefinedItems: [undefined, null],
    prototypeKey, surrogates: ['\ud800', '😀\udfff', ''], empty: [{}, [], [[]], { nested: {} }],
    long: '正文😀'.repeat(3000), derived: { raw, lines: JSON.stringify(raw, null, 2).split('\n') },
    journal: { lines: Array.from({ length: 3000 }, (_, index) => `line ${index} \u2028 "quoted"`), sealed: true },
    resources: Object.fromEntries(Array.from({ length: 300 }, (_, index) => [`pages/${index}/reading.txt`,
      { type: 'text', lines: [], references: [{ label: `Page ${index}`, reason: null, missing: undefined }] }])),
  };
  const decoded = await store.load(await store.save(value));
  assert.deepEqual(decoded, JSON.parse(JSON.stringify(value)));
  assert.ok(Object.hasOwn(decoded.prototypeKey, '__proto__'));
});

test('a payload tree reads direct JSON scalars and existing wrapped scalars', async t => {
  const { directory, store } = await setup(t);
  for (const scalar of [null, false, 0, '正文😀']) {
    const name = await store.save(scalar);
    assert.equal(await readFile(join(directory, name), 'utf8'), JSON.stringify(scalar));
    assert.equal(await store.load(name), scalar);
  }
  const previous = Buffer.from('["o",[["previous",["v",null]],["published",true]]]');
  const name = `${hash(previous)}.payload`;
  await writeFile(join(directory, name), previous);
  assert.deepEqual(await store.load(name), { previous: null, published: true });
});

test('a registry decodes a committed state once and still returns independent, current states', async t => {
  const { directory } = await setup(t);
  const registry = new ResourceRegistry(directory, 4096);
  const source = { sourcePath: 'book.pdf', sourceIdentity: 'test', sourceHash: hash(Buffer.from('source')), scope: 'test', world: 'test' };
  const created = await registry.findOrCreate(hash('key'), source, 'pdf', {}, Buffer.from('source'));
  const lines = Array.from({ length: 2000 }, (_, index) => `line ${index} ${'正文'.repeat(8)}`);
  await registry.locked(created.mount, state => {
    state.journal.lines = lines;
    state.optional = undefined;
    registry.publish(state, 'reading.txt', { type: 'text', lines, references: [], alerts: [], absent: undefined });
  });
  const mount = await registry.directory(created.mount);
  const nodes = async () => Promise.all((await files(mount)).map(async name => [name, (await stat(join(mount, name))).mtimeMs]));

  const first = await registry.load(created.mount);
  assert.deepEqual(first, await new ResourceRegistry(directory, 4096).load(created.mount));
  assert.deepEqual(first.journal.lines, lines);

  first.journal.lines.push('local change');
  first.resources['reading.txt'].lines.length = 0;
  const second = await registry.load(created.mount);
  assert.deepEqual(second.journal.lines, lines);
  registry.verify(second.resources['reading.txt']);

  const payloads = await files(mount);
  for (const name of payloads) await writeFile(join(mount, name), 'unreadable');
  assert.deepEqual((await registry.load(created.mount)).journal.lines, lines);
  await assert.rejects(new ResourceRegistry(directory, 4096).load(created.mount), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
});

test('a registry observes a state committed by another process and writes stored nodes only once', async t => {
  const { directory } = await setup(t);
  const registry = new ResourceRegistry(directory, 4096), other = new ResourceRegistry(directory, 4096);
  const source = { sourcePath: 'deck.pptx', sourceIdentity: 'test', sourceHash: hash(Buffer.from('source')), scope: 'test', world: 'test' };
  const created = await registry.findOrCreate(hash('key'), source, 'pptx', {}, Buffer.from('source'));
  const lines = Array.from({ length: 2000 }, (_, index) => `slide line ${index}`);
  await registry.locked(created.mount, state => { state.journal.lines = [...lines]; });
  assert.equal((await registry.load(created.mount)).journal.lines.length, 2000);
  const mount = await registry.directory(created.mount);
  const before = new Map(await Promise.all((await files(mount)).map(async name => [name, (await stat(join(mount, name))).mtimeMs])));

  await other.locked(created.mount, state => { state.journal.lines.push('added elsewhere'); });
  assert.equal((await registry.load(created.mount)).journal.lines.at(-1), 'added elsewhere');
  for (const [name, modified] of before) assert.equal((await stat(join(mount, name))).mtimeMs, modified, name);
  assert.ok((await files(mount)).length > before.size);
  assert.ok(!(await readdir(mount)).some(name => /^\.(registry|payload|lock)-/.test(name)));
});

test('decoded states are bounded by their total text and evict the least recently used mount', () => {
  const states = new DecodedStates(60);
  const state = (name, size) => ({ name, fill: 'x'.repeat(size) });
  states.keep('a', 'p1', state('a', 1));
  states.keep('b', 'p1', state('b', 1));
  assert.deepEqual(states.take('a', 'p1'), state('a', 1));
  assert.equal(states.take('b', 'p2'), undefined);
  assert.equal(states.take('b', 'p1'), undefined);
  states.keep('b', 'p2', state('b', 1));
  states.keep('c', 'p1', state('c', 1));
  assert.equal(states.take('a', 'p1'), undefined);
  assert.deepEqual(states.take('b', 'p2'), state('b', 1));
  states.keep('b', 'p3', state('b', 100));
  assert.equal(states.take('b', 'p3'), undefined);
  assert.deepEqual(states.take('c', 'p1'), state('c', 1));
  const taken = states.take('c', 'p1');
  taken.fill = 'changed';
  assert.deepEqual(states.take('c', 'p1'), state('c', 1));
});

test('streaming resource digests preserve JSON byte semantics', () => {
  for (const value of [{ a: 1, b: undefined, c: [undefined, NaN, null, -0, Infinity] },
    { raw: { lines: ['😀', '\ud800', '\n', '\\'] }, lines: ['a', 'b'] }, [], {}]) {
    assert.equal(resourceDigest(value), hash(jsonBytes(value)));
  }
});

test('the chunks of a value are the native two-space JSON of it, whatever its size and shape', () => {
  let seed = 0x2f6e2b1;
  const random = bound => { seed = (Math.imul(seed, 1103515245) + 12345) >>> 0; return seed % bound; };
  const text = () => ['', 'plain', '正文😀', 'line\nbreak', '"quoted" \\ back', '  ', '\ud800 lone', 'x'.repeat(random(40))][random(8)];
  const scalar = () => [null, true, false, 0, -0, 1.5, 1e21, NaN, -Infinity, undefined, text(), text()][random(12)];
  const build = depth => {
    const kind = depth > 4 ? 0 : random(6);
    if (kind < 3) return scalar();
    const size = [0, 1, 3, 12, 40][random(5)];
    if (kind < 5) return Array.from({ length: size }, () => build(depth + 1));
    return Object.fromEntries(Array.from({ length: size }, (_, index) => [[`key ${index}`, '__proto__', '7', 'a"b'][random(4)] + index, build(depth + 1)]));
  };
  const long = 'paragraph '.repeat(2500);
  const values = [
    [], {}, [[]], [{}], { a: [] }, 'text', 12, null, [undefined], { only: undefined },
    Array.from({ length: 3000 }, (_, index) => `line ${index}`),
    [long, 'small', long, long, 'small', 'small', { nested: [long, 1, 2, { deep: long }] }, 'last'],
    ['first', Array.from({ length: 2500 }, (_, index) => ({ block: index, lines: [index, index + 1] })), 'last'],
    Array.from({ length: 800 }, (_, index) => index % 97 ? { index, text: 'x'.repeat(index % 60) } : [long]),
    { lines: Array.from({ length: 2000 }, () => text()), raw: { long, list: [long], empty: {}, none: undefined }, tail: [] },
    Object.fromEntries(Array.from({ length: 1500 }, (_, index) => [`sections/${index}/reading.txt`, { type: 'text', lines: [`Chapter ${index}`], absent: undefined }])),
    [, 'sparse', , long, ,],
    ...Array.from({ length: 300 }, () => build(0) ?? null),
    Array.from({ length: 60 }, () => build(1)),
  ];
  for (const value of values) {
    const expected = JSON.stringify(value, null, 2) ?? 'null';
    const chunks = [...prettyJson(value)];
    assert.equal(chunks.join(''), expected);
    assert.deepEqual([...jsonLines(value)], expected.split('\n'));
    assert.equal(resourceDigest(value), hash(Buffer.from(`${expected}\n`)));
    assert.equal([...prettyJson({ outer: [value] })].join(''), JSON.stringify({ outer: [value] }, null, 2));
  }
  const large = { lines: Array.from({ length: 50000 }, (_, index) => `line ${index} ${'text '.repeat(6)}`) };
  assert.ok(Math.max(...[...prettyJson(large)].map(chunk => chunk.length)) < 64 * 1024);
});

test('values outside plain JSON data keep their member-by-member chunks', () => {
  function* members(value, depth = 0) {
    if (value === null || typeof value !== 'object') { yield JSON.stringify(value) ?? 'null'; return; }
    const array = Array.isArray(value);
    const keys = array ? null : Object.keys(value).filter(key => value[key] !== undefined);
    const length = array ? value.length : keys.length;
    yield array ? '[' : '{';
    for (let index = 0; index < length; index++) {
      const key = array ? String(index) : keys[index];
      yield (index ? ',\n' : '\n') + '  '.repeat(depth + 1);
      if (!array) yield JSON.stringify(key) + ': ';
      yield* members(value[key], depth + 1);
    }
    if (length) yield '\n' + '  '.repeat(depth);
    yield array ? ']' : '}';
  }
  class Leaf { constructor() { this.kind = 'leaf'; } toJSON() { return 'serialized elsewhere'; } }
  const exotic = () => [new Date(0), new Map([[1, 2]]), new Leaf(), new String('boxed'), Uint8Array.of(1, 2, 3), () => 1, Symbol('s'),
    { toJSON: () => 'own member', kept: 1 }, { call() {}, symbol: Symbol('s'), plain: [1, { deep: new Date(0) }] }];
  const values = [...exotic(), exotic(), { resources: exotic(), lines: ['a', 'b'] },
    Array.from({ length: 2000 }, (_, index) => index % 400 ? `line ${index}` : exotic()[index % 9]),
    { large: 'x'.repeat(40000), members: exotic() }, Object.assign(Object.create(null), { bare: [1, 2], text: 'plain' })];
  for (const value of values) assert.equal([...prettyJson(value)].join(''), [...members(value)].join(''));
});

test('ResourceRegistry enforces configurable resourceStoreMaxBytes via LRU eviction and transparently rebuilds evicted sources', async t => {
  assert.equal(Config({}).resourceStoreMaxBytes, 2 * 1024 * 1024 * 1024);
  assert.equal(resolveConfig({ resourceStoreMaxBytes: 0 }).resourceStoreMaxBytes, 0);

  const workspace = await workspaceTemporary('dsh-registry-prune-');
  const registry = new ResourceRegistry(workspace, 16 * 1024 * 1024, 30_000, undefined, 16 * 1024 * 1024, 300 * 1024);
  t.after(async () => {
    await registry.flushPrune();
    await rm(workspace, { recursive: true, force: true });
  });
  const mkSource = (name, byteVal) => ({
    sourcePath: name,
    sourceIdentity: `id:${name}`,
    sourceHash: byteVal.toString(16).repeat(64).slice(0, 64),
    world: 'prune-test',
    scope: 's1',
  });
  const recipe = { format: 'docx', version: 'v1', backend: null, lineWidth: 2000, recoveryMode: 'strict' };

  const s1 = await registry.findOrCreate('k1', mkSource('doc1.docx', 1), 'docx', recipe, Buffer.alloc(180 * 1024, 1));
  await new Promise(r => setTimeout(r, 20));
  const s2 = await registry.findOrCreate('k2', mkSource('doc2.docx', 2), 'docx', recipe, Buffer.alloc(180 * 1024, 2));
  await new Promise(r => setTimeout(r, 20));
  const s3 = await registry.findOrCreate('k3', mkSource('doc3.docx', 3), 'docx', recipe, Buffer.alloc(180 * 1024, 3));

  await registry.flushPrune();
  await registry.pruneMounts(s3.mount);

  const dirs = (await readdir(registry.root, { withFileTypes: true })).filter(e => e.isDirectory() && /^r_[0-9a-f]{24}$/.test(e.name));
  assert.equal(dirs.length, 1);
  assert.equal(dirs[0].name, s3.mount);

  await assert.rejects(() => registry.directory(s1.mount), err => err.code === 'DOCUMENT_RESOURCE_EXPIRED');
  await assert.rejects(() => registry.directory(s2.mount), err => err.code === 'DOCUMENT_RESOURCE_EXPIRED');

  const rebuilt = await registry.findOrCreate('k1', mkSource('doc1.docx', 1), 'docx', recipe, Buffer.alloc(180 * 1024, 1));
  assert.notEqual(rebuilt.mount, s1.mount);
  assert.equal(rebuilt.key, 'k1');
});
