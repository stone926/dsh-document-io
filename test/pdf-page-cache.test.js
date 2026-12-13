import assert from 'node:assert/strict';
import test from 'node:test';
import { setTimeout as delay } from 'node:timers/promises';
import { resolveConfig } from '../dist/config.js';
import { openPdfDeclarationSource, preparePdfDeclarations } from '../dist/pdf-native-declaration-source.js';
import { PdfPageCache } from '../dist/pdf-native-page-cache.js';
import { pdfWithStructure } from './pdf-structure-fixture.js';

const retain = { workerIdleMs: 60_000, pdfPageCacheMemoryMb: 16_384 };

test('page jobs share one declaration index while rebuilding page and font state for every request', async () => {
  const bytes = await pdfWithStructure();
  const reference = await openPdfDeclarationSource(bytes);
  let builds = 0;
  const cache = new PdfPageCache(async input => {
    builds++;
    return preparePdfDeclarations(input);
  });
  const first = await cache.open(bytes, 'one');
  assert.equal(first.structure({ maxPdfStructureNodes: 1 }).incomplete, true);
  const page = first.readPage(1);
  cache.release(retain);
  const next = await cache.open(Buffer.from(bytes), 'one');
  assert.equal(builds, 1);
  assert.notEqual(first, next);
  assert.deepEqual(next.structure({}), reference.structure({}));
  assert.deepEqual(next.readPage(2), reference.readPage(2));
  assert.deepEqual(next.readPage(1), page);
  assert.ok(page.shows[0].font);
  assert.notEqual(next.readPage(1).shows[0].font, page.shows[0].font);
  const changed = await cache.open(await pdfWithStructure({ cycle: true }), 'two');
  assert.equal(changed.structure({}).incomplete, true);
  assert.equal(builds, 2);
  await cache.open(bytes, 'one');
  assert.equal(builds, 3);
  cache.clear();
});

test('idle, oversized, disabled and failed page cache entries are not reused', async () => {
  let builds = 0;
  const cache = new PdfPageCache(async bytes => {
    builds++;
    if (bytes[0] === 1) throw new Error('failed parse');
    if (bytes[0] === 2) return undefined;
    return () => ({ pageCount: builds });
  });
  const open = () => cache.open(Buffer.of(0), 'source');
  for (const limits of [{ workerIdleMs: 0 }, { pdfPageCacheMemoryMb: 0 }, { pdfPageCacheMemoryMb: 1 }]) {
    const first = await open();
    cache.release({ ...retain, ...limits });
    assert.ok((await open()).pageCount > first.pageCount);
  }
  const active = await open();
  cache.release({ ...retain, workerIdleMs: 5 });
  await delay(25);
  assert.ok((await open()).pageCount > active.pageCount);
  const previous = builds;
  await assert.rejects(cache.open(Buffer.of(1), 'invalid'), /failed parse/);
  assert.equal((await open()).pageCount, previous + 2);
  assert.equal(await cache.open(Buffer.of(2), 'unknown'), undefined);
  assert.equal(await cache.open(Buffer.of(2), 'unknown'), undefined);
  assert.equal(builds, previous + 4);
  assert.throws(() => resolveConfig({ pdfPageCacheMemoryMb: -1 }));
  assert.equal(resolveConfig({ pdfPageCacheMemoryMb: 0 }).pdfPageCacheMemoryMb, 0);
});
