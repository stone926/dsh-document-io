import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { ResourcePayloads } from '../dist/resource-payloads.js';

async function directory(t) {
  const path = await mkdtemp(join(tmpdir(), 'resource-payload-selection-'));
  t.after(() => rm(path, { recursive: true, force: true }));
  return path;
}
function references(node) {
  if (!Array.isArray(node)) return [];
  return node[0] === 'r' && typeof node[1] === 'string' ? [node[1]] : node.flatMap(references);
}
const storageError = error => ['DOCUMENT_STORAGE_UNAVAILABLE', 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH'].includes(error.code);

test('selecting a small text leaf does not hydrate an unrelated large sibling from the same verified batch', async t => {
  const path = await directory(t);
  const small = { type: 'text', lines: ['Only this chapter was requested.'], references: [], alerts: [] };
  const large = { type: 'text', lines: Array.from({ length: 500 }, (_, i) => `Unrelated chapter ${i}: ${'large text '.repeat(8)}`), references: [], alerts: [] };
  const indexed = new Map([[small, undefined], [large, undefined]]), store = new ResourcePayloads(path, 4096, undefined, indexed);
  const root = await store.save({ resources: { small, large } });
  assert.deepEqual(await store.load(root), { resources: { small, large } });
  const locator = indexed.get(small);
  assert.ok(locator?.key !== undefined, 'Small text is selected from a shared batch');
  const batch = JSON.parse(await readFile(join(path, locator.payload), 'utf8'));
  const sibling = batch[1].find(([key]) => key === 'large');
  assert.ok(sibling, 'The test exercises a large resource beside the small selection');
  const [unrelated] = references(sibling[1]);
  assert.ok(unrelated, 'The unrelated resource has additional payload data');
  assert.notEqual(unrelated, locator.payload);
  await writeFile(join(path, unrelated), 'Corrupted unrelated chapter payload');
  assert.deepEqual(await store.load(locator.payload, locator.key), small);
  await assert.rejects(store.load(locator.payload), storageError);
  await writeFile(join(path, locator.payload), 'Corrupted shared batch');
  await assert.rejects(store.load(locator.payload, locator.key), storageError);
});

test('object locators retain first, middle and final text leaves across bounded batch flushes', async t => {
  const path = await directory(t);
  const resources = Object.fromEntries(Array.from({ length: 35 }, (_, i) => [`sections/${i + 1}/reading.txt`, { type: 'text', lines: [`Chapter ${i + 1}`, '正文 '.repeat(12)], references: [], alerts: [] }]));
  const indexed = new Map(Object.values(resources).map(value => [value, undefined])), store = new ResourcePayloads(path, 1024, undefined, indexed);
  const root = await store.save({ resources });
  assert.deepEqual(await store.load(root), { resources });
  const batches = new Set([...indexed.values()].map(locator => locator.payload));
  assert.ok(batches.size > 1);
  assert.ok(batches.size < Object.keys(resources).length, 'Small leaves share bounded batches');
  for (const key of ['sections/1/reading.txt', 'sections/18/reading.txt', 'sections/35/reading.txt']) {
    const locator = indexed.get(resources[key]);
    assert.deepEqual(await store.load(locator.payload, locator.key), resources[key]);
  }
});

test('array locators use the selected item within each batch, including the final partial batch', async t => {
  const path = await directory(t);
  const values = Array.from({ length: 24 }, (_, i) => ({ type: 'text', lines: [`Array chapter ${i}`, 'Detail '.repeat(18)], references: [], alerts: [] }));
  const indexed = new Map(values.map(value => [value, undefined])), store = new ResourcePayloads(path, 1024, undefined, indexed);
  await store.save({ values });
  for (const value of values) {
    const locator = indexed.get(value);
    assert.ok(locator);
    assert.deepEqual(await store.load(locator.payload, locator.key), value);
  }
  assert.ok(new Set([...indexed.values()].map(locator => locator.payload)).size > 1);
});

test('a one-batch object supports an own prototype-like key and rejects absent or non-batch selections', async t => {
  const path = await directory(t), value = { type: 'text', lines: ['Exact own-key evidence'], references: [], alerts: [] };
  const resources = Object.fromEntries([['__proto__', value]]), indexed = new Map([[value, undefined]]), store = new ResourcePayloads(path, 4096, undefined, indexed);
  await store.save({ resources });
  const locator = indexed.get(value);
  assert.equal(locator.key, '__proto__');
  assert.deepEqual(await store.load(locator.payload, locator.key), value);
  await assert.rejects(store.load(locator.payload, 'missing'), storageError);
  await assert.rejects(store.load(locator.payload, 'constructor'), storageError);
  const scalar = await store.save('Scalar payload');
  await assert.rejects(store.load(scalar, 'length'), storageError);
});
