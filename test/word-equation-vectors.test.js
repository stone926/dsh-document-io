import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import test from 'node:test';
import { parseAxmathContents } from '../dist/word/word-axmath.js';
import { parseMtef } from '../dist/word/word-mtef.js';

const vectors = JSON.parse(readFileSync(new URL('./fixtures/word-equation-vectors.json', import.meta.url), 'utf8'));
const diagnosticKeys = new Set(['code', 'offset', 'recordStatus', 'recordTag', 'recordKind', 'payloadOffset', 'payloadByteLength', 'typeface', 'fontName']);
const hash = data => createHash('sha256').update(data).digest('hex');

function sourceBytes(encoded) {
  const hex = encoded.replace(/:(\d+):/g, (_, length) => '00'.repeat(Number(length))).replaceAll(' ', '');
  assert.match(hex, /^(?:[0-9a-f]{2})+$/);
  return Buffer.from(hex, 'hex');
}

function byteRange(data, range) {
  const bytes = data.subarray(range.offset, range.offset + range.byteLength);
  assert.equal(bytes.length, range.byteLength);
  return { ...range, sha256: hash(bytes), previewHex: bytes.subarray(0, 32).toString('hex'), previewTruncated: bytes.length > 32 };
}

for (const sample of vectors) {
  test(sample.name, () => {
    const source = sourceBytes(sample.bytes), mtef = sample.format === 'mtef';
    const { text, sourceCoverage, provenance, diagnostics } = mtef ? parseMtef(source) : parseAxmathContents(source);
    assert.equal(text, sample.text);
    assert.equal(sourceCoverage, sample.sourceCoverage);
    assert.equal(provenance.mathematicalContent, sample.mathematicalContent);
    assert.equal(provenance.sourceFullyParsed, sample.sourceFullyParsed);
    assert.equal(provenance.fallbackRequired, sample.fallbackRequired);
    assert.equal(provenance.consumedBytes, sample.consumedBytes);
    assert.equal(provenance.bytes, source.length);
    assert.equal(provenance.sha256, hash(source));
    assert.deepEqual(provenance.records, sample.records);
    assert.deepEqual(provenance.uninterpretedRanges, (sample.ranges ?? []).map(range => byteRange(source, range)));
    if (mtef) {
      assert.equal(provenance.mtefVersion, sample.version);
      assert.deepEqual(provenance.ignoredZeroTailRange, sample.zeroTail ? byteRange(source, sample.zeroTail) : null);
      assert.deepEqual(provenance.readability.sourceFunctions, sample.sourceFunctions ?? []);
    } else if (sample.storedDimensions) {
      assert.deepEqual(provenance.storedDimensions, sample.storedDimensions);
    }
    const observed = diagnostics.map(item => Object.fromEntries(Object.entries(item).filter(([key]) => diagnosticKeys.has(key))));
    assert.deepEqual(observed, sample.diagnostics);
  });
}

test('equation decoders reject oversized input before format interpretation', () => {
  const source = Buffer.alloc(1_000_001);
  assert.throws(() => parseMtef(source), { code: 'MTEF_BUDGET_EXCEEDED', offset: 0 });
  assert.throws(() => parseAxmathContents(source), { code: 'AXMATH_BUDGET_EXCEEDED', offset: 0 });
});

test('AxMath reports unsupported CString encoding and an unpaired UTF-16 unit with source ranges', () => {
  for (const [hex, code] of [['fffdff', 'AXMATH_ENCODING_UNSUPPORTED'], ['fffeff0100d8', 'AXMATH_INVALID_DATA']]) {
    const data = Buffer.from(hex, 'hex'), result = parseAxmathContents(data);
    assert.equal(result.sourceCoverage, 'partial');
    assert.equal(result.provenance.sourceFullyParsed, false);
    assert.equal(result.diagnostics[0].code, code);
    assert.equal(result.diagnostics[0].offset, 0);
    assert.deepEqual(result.provenance.uninterpretedRanges, [byteRange(data, { offset: 0, byteLength: data.length })]);
  }
});
