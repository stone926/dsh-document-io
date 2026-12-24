import test from 'node:test';
import assert from 'node:assert/strict';
import { decodeSymbol, symbolFontTable } from '../dist/font/symbol-maps.js';
import { materializeSymbol, materializeText } from '../dist/word/word-symbols.js';
import { omitWordSoftHyphens } from '../dist/word/word-projection-core.js';
import { build, objectsOf } from './word-docx-fixture.js';

for (const [font, byte, expected] of [
  ['Symbol', 'F0CD', '⊆'], ['Symbol', 'F0E6', '⎛'], ['Symbol', '6EB6', '溶'], ['Wingdings', 'F043', '👍'], ['Wingdings 2', 'F043', '👉'],
  ['Wingdings', 'F0FC', '✓'], ['Wingdings', '00FC', '✓'], ['Wingdings', 'F0FE', '🗹'], ['wingdings 3', 'F021', '⭠'], ['Wingdings 2', 'F050', '🗸'],
  ['Wingdings', 'F0FF'], ['Wingdings', 'F07F'], ['Symbol', 'D800'], ['Webdings', 'F079', '⊖'], ['My Symbol', 'F0CD'],
  ['Webdings', 'F779'], ['Webdings', 'F069', '🛈'], ['Webdings', 'F07F'], ['ZapfDingbats', 'F028', '✈'], ['Zapf Dingbats', '0090'],
  ['Monotype Sorts', 'F034', '✔'], ['Monotype Sorts', '0038', '✘'], ['Monotype Sorts', 'F033'], ['Monotype Sorts 2', 'F038'],
]) test(`${font} 的 ${byte} 保留字表的映射边界`, () => {
  const [text, proof] = decodeSymbol(font, byte);
  assert.equal(text, expected);
  if (byte === '6EB6') assert.equal(proof.basis, 'source-unicode-codepoint');
  else if (expected) {
    assert.equal(proof.mappedByte, Number.parseInt(byte.slice(-2), 16));
    assert.equal(proof.mapSha256, symbolFontTable(font).evidence.mapSha256);
  }
});

test('archived private-use positions resolve only within the declared encoding', () => {
  for (const [font, code, expected, byte] of [
    ['SymbolMT', 'F8EB', '⎛', 0xe6], ['Symbol', 'F8F4', '⎪', 0xef],
    ['ZapfDingbats', 'F8D7', '❨', 0x80], ['Zapf Dingbats', 'F8E4', '❵', 0x8d],
  ]) {
    const [decoded, evidence] = decodeSymbol(font, code);
    assert.equal(decoded, expected);
    assert.equal(evidence.mappedByte, byte);
    assert.match(evidence.encodingReduction, /archived/);
  }
  for (const [font, code] of [['Wingdings', 'F8EB'], ['Symbol', 'F8D7'], ['Symbol', 'F8FF'], ['Zapf Dingbats', '10F8D7']]) {
    assert.equal(decodeSymbol(font, code)[0], undefined);
  }
});

test('Word preserves Monotype Sorts symbol provenance alongside unresolved bytes', async () => {
  const graph = await build('<x:p><x:r><x:sym x:font="Monotype Sorts" x:char="F034"/><x:sym x:font="Monotype Sorts" x:char="F038"/><x:sym x:font="Monotype Sorts" x:char="F033"/></x:r></x:p>');
  const symbols = objectsOf(graph, 'symbol');
  const reading = symbols.map(object => graph.representations.find(rep => object.representationIds.includes(rep.id) && rep.admission === 'accepted'));
  assert.deepEqual(reading.map(rep => rep.text), ['✔', '✘', '[unknown symbol]']);
  assert.equal(reading[0].provenance.mapVersion, 'sas-graph-9.2-monotype-sorts-v2');
  assert.equal(reading[2].sourceCoverage, 'partial');
});

const ledger = () => ({ issues: [], representations: [] });
const owner = (kind, id, attributes) => ({ kind, sourceId: id, route: `body/${kind}s/1`, locator: { part: 'word/document.xml', nodePath: [0] },
  attributes, issueIds: [], representationIds: [] });

for (const [text, style, expected, disposition] of [
  ['AB', { effectiveFont: { status: 'resolved', name: 'Symbol' } }, 'A⊆B', 'represented'],
  ['前后', { fonts: { eastAsia: '楷体', hint: 'eastAsia' } }, '前[unknown symbol]后', 'unresolved'],
  ['量程0～200A', { fonts: { eastAsia: '宋体', ascii: 'Symbol', hAnsi: 'Symbol', hint: 'eastAsia' } }, '量程0～200µA', 'represented'],
  ['200A', {
    fonts: { eastAsia: '宋体', ascii: 'Symbol', hAnsi: 'Symbol', hint: 'eastAsia' },
    directFonts: { ascii: 'Symbol', hAnsi: 'Symbol' },
    conditionalTableStyle: true,
  }, '200µA', 'represented'],
  ...[0xf0043, 0x100043].map(code => [`字😀${String.fromCodePoint(code)}尾`, {}, `字😀[unknown symbol]尾`, 'unresolved']),
]) test(`文字 ${text} 的源副本和准入表示分别保留`, () => {
  const obj = owner('text', 't', { text, style }), out = ledger(), copy = { id: 'copy', kind: 'text', admission: 'accepted', text };
  obj.representationIds.push(copy);
  materializeText(out, obj);
  assert.equal(copy.admission, 'rejected');
  assert.equal(obj.attributes.text, text);
  assert.equal(obj.attributes.disposition, disposition);
  const [reading] = out.representations;
  assert.equal(reading.text, expected);
  assert.equal(reading.admission, 'accepted');
  if (expected.includes('😀')) assert.equal(reading.provenance.unresolvedCharacters[0].scalarIndex, 2);
  else if (disposition === 'represented') assert.match(reading.provenance.mappings[0].mapSha256, /^[0-9a-f]{64}$/);
});

test('普通字体不触发替换；重复符号的来源身份和顺序不会合并', async () => {
  const obj = owner('text', 't', { text: '4mü', style: { fonts: { ascii: 'Wingdings', hAnsi: 'Symbol' } } }), out = ledger();
  materializeText(out, obj);
  assert.deepEqual(out, ledger());
  const symbols = [0, 1, 2].map(i => owner('symbol', `s${i}`, { font: 'Symbol', char: 'F0CD' }));
  for (let i = 0; i < 2; i++) for (const symbol of symbols) materializeSymbol(out, symbol);
  assert.deepEqual(out.representations.map(({ sourceId, text }) => [sourceId, text]), [['s0', '⊆'], ['s1', '⊆'], ['s2', '⊆']]);
  assert.equal(out.issues.length, 3);
  const graph = await build('<x:p><x:r><x:t>前后</x:t><x:sym x:font="Symbol" x:char="F0CD"/></x:r></x:p>');
  const read = obj => graph.representations.filter(rep => obj.representationIds.includes(rep.id) && rep.admission === 'accepted').map(rep => rep.text);
  assert.deepEqual(read(objectsOf(graph, 'text')[0]), ['前[unknown symbol]后']);
  assert.deepEqual(read(objectsOf(graph, 'symbol')[0]), ['⊆']);
  assert.equal(graph.coverage.dispositions.unresolved, 1);
});

test('PUA symbol codepoint uses the selected slot for its actual script', () => {
  const obj = owner('text', 't-cs', {
    text: '波长\uf06c=500nm',
    style: { fonts: { ascii: 'Times New Roman', hAnsi: 'Times New Roman', eastAsia: '宋体', cs: 'Symbol' } },
  });
  const out = ledger();
  materializeText(out, obj);
  assert.equal(obj.attributes.disposition, 'unresolved');
  assert.equal(out.representations[0].text, '波长[unknown symbol]=500nm');
  assert.equal(out.representations[0].provenance.unresolvedCharacters[0].fontResolution.slot, 'hAnsi');
  const complex = owner('text', 'bidi', { ...obj.attributes, text: '\uf06c', style: { ...obj.attributes.style, cs: true } });
  const bidi = ledger();
  materializeText(bidi, complex);
  assert.equal(bidi.representations[0].text, 'λ');
});

test('Word projection preserves contextual CJK/numeric soft hyphens and source CJK character identities', () => {
  assert.equal(omitWordSoftHyphens('pro­gram'), 'program');
  assert.equal(omitWordSoftHyphens('3,3­二甲基丁烷'), '3,3-二甲基丁烷');
  assert.equal(omitWordSoftHyphens('2­3'), '2-3');
  assert.equal(omitWordSoftHyphens('摘⾃ ⾃ 塚'), '摘⾃ ⾃ 塚');
});

test('Marlett 0x6E and Monotype Sorts 0x6C decode to black circle bullets', () => {
  assert.equal(decodeSymbol('Marlett', 'F06E')[0], '●');
  assert.equal(decodeSymbol('Monotype Sorts', '6C')[0], '●');
});

