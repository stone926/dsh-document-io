import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { EvidenceWriter, storeEvidence } from '../dist/ebook-evidence-store.js';

test('long source HTML is UTF-8 encoded in bounded pieces across scalar and file boundaries', t => {
  const line = 'a'.repeat(16 * 1024 - 1) + '😀' + '漢😀'.repeat(200_000);
  const expected = createHash('sha256').update(line).update('\n').digest('hex');
  const from = Buffer.from;
  let largestString = 0;
  const spy = t.mock.method(Buffer, 'from', function(value, ...options) {
    if (typeof value === 'string') largestString = Math.max(largestString, value.length);
    return Reflect.apply(from, Buffer, [value, ...options]);
  });
  const writer = new EvidenceWriter(2000, 4 * 1024 * 1024);
  const hash = createHash('sha256');
  for (const bytes of writer.line(line)) hash.update(bytes);
  hash.update(writer.lastChunk());
  spy.mock.restore();
  assert.equal(hash.digest('hex'), expected);
  assert.ok(largestString <= 128 * 1024, `allocated from a ${largestString}-character string`);
});

test('packing highly compressible frames gives host cancellation a turn before finishing the input', async () => {
  const maxBytes = 8 * 1024 * 1024;
  const registry = { maxBytes, putBytes: async () => 'frame.ebjson' };
  const state = { recipe: { lineWidth: 2000 } };
  const controller = new AbortController();
  const line = 'a'.repeat(1023), total = 4096;
  let lines = 0;
  function* serialize(writer) {
    while (lines < total) {
      lines++;
      yield* writer.line(line);
    }
  }
  setImmediate(() => controller.abort());
  await assert.rejects(storeEvidence(registry, state, maxBytes, serialize, controller.signal), { code: 'FS_ABORTED' });
  assert.ok(lines < total);
});
