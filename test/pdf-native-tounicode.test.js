import test from 'node:test';
import assert from 'node:assert/strict';
import { auditPdfToUnicodeCMap, pdfToUnicodeDecoder } from '../dist/pdf/pdf-native-tounicode.js';

const cmap = (codespaces, mappings = '', dictionary = {}) => ({ stream: Buffer.from(`
/CIDInit /ProcSet findresource begin
12 dict begin
begincmap
/CIDSystemInfo << /Registry (usecmap) /Ordering (UCS) /Supplement 0 >> def
% usecmap in a comment is metadata
${codespaces.length} begincodespacerange
${codespaces.join('\n')}
endcodespacerange
${mappings}
endcmap
CMapName currentdict /CMap defineresource pop
end
end`, 'latin1'), ...dictionary });
const oneByte = ['<00> <FF>'];
const mapCode = '1 beginbfchar <41> <03B1> endbfchar';
const decode = (font, hex) => pdfToUnicodeDecoder(font)?.(Buffer.from(hex, 'hex'));
const mapped = (byteOffset, sourceCode, text) => ({ byteOffset, byteLength: sourceCode.length / 2, sourceCode, status: 'mapped', text });
const failed = (byteOffset, sourceCode, status) => ({ byteOffset, byteLength: sourceCode.length / 2, sourceCode, status });

test('simple-font ToUnicode preserves byte offsets, UTF-16BE strings, and both bfrange forms', () => {
  const toUnicode = cmap(oneByte, String.raw`
4 beginbfchar
<20> <00 20>
<21> <D83DDE00>
<22> <FEFF0041>
<23> (\000Z)
endbfchar
2 beginbfrange
<30> <32> <00660069>
<40> <42> [<03B1><4E2D><D840DC3E>]
endbfrange`);
  assert.deepEqual(decode({ subtype: 'Type1', toUnicode }, '2021222330313240414243'), [
    mapped(0, '20', ' '), mapped(1, '21', '😀'), mapped(2, '22', '\uFEFFA'), mapped(3, '23', 'Z'),
    mapped(4, '30', 'fi'), mapped(5, '31', 'fj'), mapped(6, '32', 'fk'),
    mapped(7, '40', 'α'), mapped(8, '41', '中'), mapped(9, '42', '𠀾'), failed(10, '43', 'unmapped'),
  ]);
});

test('Type 0 framing uses per-byte Encoding codespace bounds and complete operand boundaries', () => {
  const codespaces = ['<00><7F>', '<8240><839F>', '<D800DC00><DBFFDFFF>'];
  const font = { subtype: 'Type0', encoding: cmap(codespaces, '1 begincidchar <8240> 1 endcidchar'),
    toUnicode: cmap(codespaces, '3 beginbfchar <00><0061> <8240><0062> <D800DC00><0063> endbfchar') };
  assert.deepEqual(decode(font, '008240D800DC008341'), [mapped(0, '00', 'a'), mapped(1, '8240', 'b'), mapped(3, 'D800DC00', 'c'),
    failed(7, '8341', 'unmapped')]);
  assert.equal(decode(font, '0082FF'), undefined);
  assert.equal(decode(font, '008240D800DC'), undefined);
  assert.equal(decode({ ...font, encoding: cmap(['<00><FF>', '<8240><839F>']) }, '008240'), undefined);
  assert.equal(decode({ ...font, encoding: cmap(['<00><FF>', '<8240><839F>']) }, '0082'), undefined);

  const identity = { subtype: 'Type0', encoding: { name: 'Identity-V' }, toUnicode: cmap(['<0000><FFFF>'], '1 beginbfchar <0041><03B1> endbfchar') };
  assert.deepEqual(decode(identity, '00410042'), [mapped(0, '0041', 'α'), failed(2, '0042', 'unmapped')]);
  assert.equal(decode(identity, '004100'), undefined);
  assert.deepEqual(decode({ ...identity, toUnicode: cmap(oneByte, mapCode) }, '0041'), [failed(0, '0041', 'invalid')]);
});

test('Type 0 ToUnicode accepts linear big-endian codespace ranges (e.g. PScript5) while preserving ambiguity and width checks', () => {
  const pscriptMap = cmap(['<0003><50AC>'], `
4 beginbfchar
<07B4> <51E0>
<1D00> <672C>
<1D64> <6790>
<3FB7> <89E3>
endbfchar`);
  const font = { subtype: 'Type0', encoding: { name: 'Identity-H' }, toUnicode: pscriptMap };
  assert.deepEqual(decode(font, '3FB71D6407B41D000004FFFF'), [
    mapped(0, '3FB7', '解'),
    mapped(2, '1D64', '析'),
    mapped(4, '07B4', '几'),
    mapped(6, '1D00', '本'),
    failed(8, '0004', 'unmapped'),
    failed(10, 'FFFF', 'invalid'),
  ]);

  // Low byte of start > low byte of end (<001F> <500A>) is valid for linear ToUnicode bounds
  // while still rejected for Encoding CMaps.
  const reversedLowByte = cmap(['<001F><500A>'], '1 beginbfchar <3FB7> <89E3> endbfchar');
  assert.deepEqual(decode({ subtype: 'Type0', encoding: { name: 'Identity-H' }, toUnicode: reversedLowByte }, '3FB7001E500B'), [
    mapped(0, '3FB7', '解'),
    failed(2, '001E', 'invalid'),
    failed(4, '500B', 'invalid'),
  ]);
  assert.equal(pdfToUnicodeDecoder({ subtype: 'Type0', encoding: reversedLowByte, toUnicode: reversedLowByte }), undefined);

  // Overlapping linear ToUnicode codespaces remain ambiguous.
  const overlappingLinear = cmap(['<0003><50AC>', '<2000><6000>'], '1 beginbfchar <3FB7> <89E3> endbfchar');
  assert.deepEqual(decode({ subtype: 'Type0', encoding: { name: 'Identity-H' }, toUnicode: overlappingLinear }, '3FB7'), [
    failed(0, '3FB7', 'ambiguous'),
  ]);
});

test('overlapping codespaces and duplicate Unicode rules cannot establish a mapping', () => {
  const font = { subtype: 'TrueType', toUnicode: cmap(['<00><80>', '<70><FF>', '<4140><4140>'], `
2 beginbfrange <30><34><0061> <32><33>[<0063><00DF>] endbfrange
3 beginbfchar <35><005A> <41><03B1> <72><0062> endbfchar`) };
  assert.deepEqual(decode(font, '303132333435414072'), [mapped(0, '30', 'a'), mapped(1, '31', 'b'),
    failed(2, '32', 'ambiguous'), failed(3, '33', 'ambiguous'), mapped(4, '34', 'e'), mapped(5, '35', 'Z'),
    failed(6, '41', 'ambiguous'), failed(7, '40', 'unmapped'), failed(8, '72', 'ambiguous')]);

  // A later non-null bfchar overrides an earlier <0000> NUL placeholder (e.g. Illustrator/Skia CMaps),
  // whereas two conflicting non-null targets remain ambiguous.
  const placeholderOverride = {
    subtype: 'Type0',
    encoding: { name: 'Identity-H' },
    toUnicode: cmap(['<0000><FFFF>'], `
2 beginbfchar <026C> <0000> <026F> <0033> endbfchar
2 beginbfchar <026C> <0030> <026F> <0036> endbfchar`),
  };
  assert.deepEqual(decode(placeholderOverride, '026C026F'), [
    mapped(0, '026C', '0'),
    failed(2, '026F', 'ambiguous'),
  ]);
});

test('invalid Unicode destinations and malformed ranges retain source code coverage while 16-bit UTF-16BE bfrange carry succeeds', () => {
  const font = { subtype: 'Type3', toUnicode: cmap(oneByte, `
4 beginbfchar <01><D800> <02><DC00> <03><00> <04><> endbfchar
3 beginbfrange <05><06>[<0041>] <07><08><FFFF> <09><0A>[<0042><0063D800>] endbfrange`) };
  assert.deepEqual(decode(font, '0102030405060708090A0B'), [
    ...Array.from({ length: 8 }, (_, index) => failed(index, `0${index + 1}`, 'invalid')),
    mapped(8, '09', 'B'), failed(9, '0A', 'invalid'), failed(10, '0B', 'unmapped'),
  ]);
  const wide = ['<00000000><FFFFFFFF>'];
  assert.deepEqual(decode({ subtype: 'Type0', encoding: cmap(wide),
    toUnicode: cmap(wide, '1 beginbfrange <00000000><FFFFFFFF><0000> endbfrange') }, 'FFFFFFFD'),
  [failed(0, 'FFFFFFFD', 'invalid')]);

  // Multi-byte UTF-16BE carry inside BMP bfrange (e.g. MuPDF/Fitz CJK maps)
  const carryFont = {
    subtype: 'Type0',
    encoding: { name: 'Identity-H' },
    toUnicode: cmap(['<0000><FFFF>'], '2 beginbfrange <0074><00D1><00B6> <0800><08FF><4F82> endbfrange'),
  };
  assert.deepEqual(decode(carryFont, '00BD00BE0897'), [
    mapped(0, '00BD', 'ÿ'),
    mapped(2, '00BE', 'Ā'),
    mapped(4, '0897', '候'),
  ]);
});

test('unsupported or inherited CMaps leave Unicode unavailable without guessing Type 0 framing', () => {
  const simple = { subtype: 'Type1' };
  assert.deepEqual(decode(simple, '41'), [failed(0, '41', 'unmapped')]);
  for (const toUnicode of [
    { name: 'Identity-H' }, { unsupported: true }, cmap(oneByte, mapCode, { useCMap: '7 0 R' }),
    cmap(oneByte, `/Parent usecmap\n${mapCode}`), cmap(oneByte, '2 beginbfchar <41><0041> endbfchar'),
    cmap([], mapCode),
  ]) assert.deepEqual(decode({ ...simple, toUnicode }, '41'), [failed(0, '41', 'unavailable')]);

  for (const encoding of [undefined, { name: 'Unknown-H' }, { unsupported: true }, cmap(oneByte, '', { useCMap: '7 0 R' }),
    cmap(oneByte, '/Identity-H usecmap')]) {
    assert.equal(pdfToUnicodeDecoder({ subtype: 'Type0', encoding, toUnicode: cmap(oneByte, mapCode) }), undefined);
  }
});

test('audits corrupt ToUnicode CMaps with control targets or duplicate 0xFF mappings while accepting clean maps', () => {
  const corrupt = cmap(oneByte, `
6 beginbfrange
<21><21><007f>
<22><22><00ff>
<23><23><00ff>
<24><24><007f>
<25><25><00ff>
<26><26><00ff>
endbfrange`);
  const clean = cmap(oneByte, `
4 beginbfrange
<21><21><004c>
<22><22><0069>
<23><23><0074>
<24><24><0065>
endbfrange`);
  assert.equal(auditPdfToUnicodeCMap(corrupt), 'corrupt-tounicode');
  assert.equal(auditPdfToUnicodeCMap(clean), undefined);
});
