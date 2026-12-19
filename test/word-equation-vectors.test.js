import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import test from 'node:test';
import { parseAxmathContents } from '../dist/word/word-axmath.js';
import { decodeEquationNative, parseMtef } from '../dist/word/word-mtef.js';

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
      assert.equal(provenance.editingInput?.source, sample.editingInput);
      assert.deepEqual(provenance.ignoredZeroTailRange, sample.zeroTail ? byteRange(source, sample.zeroTail) : null);
      assert.deepEqual(provenance.ignoredDwordSlackRange ?? null, sample.dwordSlackTail ? byteRange(source, sample.dwordSlackTail) : null);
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

test('v3 embellishments consume individual terminators, including nudged and repeated records', () => {
  const decode = records => parseMtef(sourceBytes('03 01 01 03 00 01 22 83 78 00 ' + records + ' 02 83 7a 00 00 00'));
  for (const [records, text] of [
    ['06 09 00 06 11 00 00', '\\overline{\\hat{x}}z'],
    ['86 01 02 09 00 00', '\\hat{x}z'],
    ['06 0e 00 06 05 00 00', '{\\overset{\\rightharpoonup}{x}}^{\\prime}z'],
    ['06 0f 00 00', '\\overset{\\leftharpoonup}{x}z'],
  ]) {
    const result = decode(records);
    assert.equal(result.text, text);
    assert.equal(result.provenance.sourceFullyParsed, true);
    assert.deepEqual(result.diagnostics, []);
  }
  const broken = decode('06 09 02 83 79 00');
  assert.equal(broken.sourceCoverage, 'partial');
  assert.equal(broken.diagnostics[0].code, 'MTEF_UNKNOWN_RECORD');
  assert.equal(broken.provenance.uninterpretedRanges[0].offset, 10);
});

test('v3 operator families require matching saved glyphs for both limit placements', () => {
  for (const [selector, glyph, name] of [[29, '11 22', 'sum'], [31, '0f 22', 'prod'], [33, '10 22', 'coprod'],
    [35, 'c3 22', 'bigcup'], [37, 'c2 22', 'bigcap']]) {
    for (const id of [selector, selector + 1]) {
      const bytes = sourceBytes('03 01 01 03 00 03 ' + id.toString(16)
        + ' 01 00 01 02 83 78 00 00 01 02 83 30 00 00 01 02 83 6e 00 00 02 86 ' + glyph + ' 00 00');
      const result = parseMtef(bytes);
      assert.equal(result.text, '\\' + name + '_0^n x');
      assert.equal(result.sourceCoverage, 'accounted');
      bytes[bytes.length - 4] = 0xff;
      assert.equal(parseMtef(bytes).sourceCoverage, 'partial');
    }
  }
});

test('v3 alignment slack requires a clean, closed and nonempty Equation Editor body', () => {
  const header = '03 01 01 03 00 ', line = '01 02 83 78 00 00 00';
  for (const size of [1, 2, 3]) {
    const payload = sourceBytes(header + '0a '.repeat(4 - size) + line + ' ef'.repeat(size));
    const stream = Buffer.concat([Buffer.alloc(28), payload]);
    stream.writeUInt16LE(28);
    stream.writeUInt32LE(payload.length, 8);
    const result = decodeEquationNative(stream);
    const tail = { offset: payload.length - size, byteLength: size };
    assert.equal(result.sourceCoverage, 'accounted');
    assert.deepEqual(result.provenance.ignoredDwordSlackRange, { ...byteRange(payload, tail), streamOffset: 28 + tail.offset });
  }
  for (const data of [
    header + line + ' ef ef ef ef', header + line + ' ef', '03 01 03 03 00 0a ' + line + ' ef ef ef',
    header + '0a 01 00 00 ef ef ef', header + '0a 01 02 83 78 00 00 ef ef ef ef',
    header + '0a 01 02 8b 61 00 00 00 ef ef ef', header + '0a 02 83 78 00 00 ef',
  ]) {
    const result = parseMtef(sourceBytes(data));
    assert.equal(result.sourceCoverage, 'partial', data);
    assert.equal(result.provenance.ignoredDwordSlackRange, undefined, data);
  }
});

test('v3 uses confirmed text faces and wide symbols in the declared font repertoire', () => {
  const decode = (name, glyph, face = '7f') => {
    const font = name ? '08 01 00 ' + Buffer.from(name).toString('hex') + ' 00 ' : '';
    return parseMtef(sourceBytes('03 01 01 03 00 01 ' + font + '02 ' + face + ' ' + glyph + ' 00 00'));
  };
  assert.equal(decode('Bookman Old Style', '76 00').text, 'v');
  assert.equal(decode('Times New Roman', '6d 00').text, 'm');
  assert.equal(decode('Symbol', 'a8 03').text, '\\Psi');
  assert.equal(decode('', '0f 21', '8b').text, '\\hbar');
  for (const result of [decode('Undeclared', '76 00'), decode('Symbol', '00 4e'),
    decode('Times New Roman', 'ff 00'), decode('', '00 22', '8b')]) {
    assert.equal(result.sourceCoverage, 'partial');
    assert.equal(result.diagnostics[0].code, 'MTEF_CHAR_ENCODING');
  }
});

test('v3 integral templates account for every saved sign and enforce limit slots', () => {
  const sign = '02 86 2b 22 ';
  const decode = (id, variation, glyphs, lower = '11 ', upper = '11 ') =>
    parseMtef(sourceBytes('03 01 01 03 00 01 03 ' + id.toString(16) + ' 0' + variation
      + ' 00 01 02 83 78 00 00 ' + lower + upper + glyphs + '00 00 00'));
  const limit = '01 02 83 61 00 00 ';
  for (const [count, command] of [[1, '\\int'], [2, '\\iint'], [3, '\\iiint']]) {
    const glyphs = sign.repeat(count);
    const result = decode(20 + count, 0, glyphs);
    assert.equal(result.text, command + ' x');
    assert.equal(result.sourceCoverage, 'accounted');
    assert.equal(decode(23 + count, 1, glyphs, limit).text, command + '_a x');
    assert.equal(decode(20 + count, 0, glyphs, limit).sourceCoverage, 'partial');
    assert.equal(decode(20 + count, 0, glyphs.replace('2b 22', '11 22')).sourceCoverage, 'partial');
    assert.equal(decode(20 + count, 0, sign.repeat(count - 1)).sourceCoverage, 'partial');
    assert.equal(decode(20 + count, 0, glyphs + sign).sourceCoverage, 'partial');
  }
  assert.equal(decode(21, 2, sign, limit, limit).text, '\\int_a^a x');
  assert.equal(decode(23, 2, sign.repeat(3)).sourceCoverage, 'partial');
});
