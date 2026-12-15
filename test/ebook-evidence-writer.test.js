import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { EvidenceWriter, evidenceLines, storeEvidence } from '../dist/ebook/ebook-evidence-store.js';

test('batched Unicode rows preserve bytes, wrapped checkpoints, and section-relative line indexes', () => {
  const source = JSON.stringify({
    'quoted " key with \\': '雪 😀',
    rows: Array.from({ length: 36 }, (_, index) => `${index} ${'漢😀'.repeat(25)}\npath\\ "quoted"`),
  }, null, 2).split('\n');
  const batch = source.map((line, index) => '    ' + line + (index + 1 === source.length ? ',' : '')).join('\n') + '\n';
  const indexed = [];
  for (const grouped of [false, true]) {
    const writer = new EvidenceWriter(88, 2 * 1024 * 1024), alternate = evidenceLines(), chunks = [];
    for (let i = 0; i < 44; i++) {
      if (grouped) chunks.push(...writer.rows(batch, { lines: alternate, indent: 4, lastComma: true }));
      else for (const [index, line] of source.entries()) {
        const text = '    ' + line + (index + 1 === source.length ? ',' : '');
        chunks.push(...writer.line(text, { lines: alternate, text: line, indent: 4 }));
      }
    }
    chunks.push(writer.lastChunk());
    assert.ok(chunks.length > 2);
    indexed.push({ bytes: Buffer.concat(chunks), root: writer.lines, alternate, compact: writer.compactSize });
  }
  assert.deepEqual(indexed[1], indexed[0]);
});

test('ebook evidence row batches require a complete final line', () => {
  const writer = new EvidenceWriter(80, 4 * 1024);
  assert.throws(() => Array.from(writer.rows('incomplete')), { code: 'DOCUMENT_INVALID_OUTPUT' });
  assert.equal(writer.offset, 0);
});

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

test('parallel evidence compression publishes the same ordered byte ranges and checkpoints as a single lane', async () => {
  const maxBytes = 8 * 1024 * 1024;
  const state = { recipe: { lineWidth: 160 } };
  const write = async lanes => {
    const registry = { maxBytes, async putBytes(_, bytes) {
      return createHash('sha256').update(bytes).digest('hex') + '.ebjson';
    } };
    return storeEvidence(registry, state, maxBytes, function* (writer) {
      for (let i = 0; i < 1800; i++) {
        const text = i % 400 < 200 ? 'a'.repeat(1200) : ('编号' + i + ' 🫖').repeat(120);
        yield* writer.line(JSON.stringify(text));
      }
    }, undefined, lanes);
  };
  const serial = await write(1);
  assert.ok(serial.bytes.chunks.length > 8);
  assert.deepEqual(await write(8), serial);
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
