import test from 'node:test';
import assert from 'node:assert/strict';
import { convertEq, convertEqField } from '../dist/word/word-eq.js';

const eq = String.raw;

test('EQ renders complete fractions, roots, bars, arrows, arrays and brackets', () => {
  for (const [instruction, text] of [
    [eq` EQ \f(1,2) `, eq`\frac{1}{2}`],
    [eq`eq \F(1;\r(3,x))`, eq`\frac{1}{\sqrt[3]{x}}`],
    [eq`EQ \r(n],x)`, eq`\sqrt[{n]}]{x}`],
    [eq`EQ \r(x)`, eq`\sqrt{x}`],
    [eq`EQ \r(,a+b)`, eq`\sqrt{a+b}`],
    [eq`EQ \x\to(z)`, eq`\overline{z}`],
    [eq`EQ \o(AB,\s\up6(→))`, eq`\overrightarrow{AB}`],
    [eq`EQ \o\ac(v,\s\up(→))`, eq`\overrightarrow{v}`],
    [eq`EQ \o(v,\s\up١٢٧(→))`, eq`\overrightarrow{v}`],
    [eq`EQ \a\vs4\al\co1(x,y)`, eq`\begin{array}{l}x \\ y\end{array}`],
    [eq`EQ \a\co𝟚\ar\hs4(a,b,c,d)`, eq`\begin{array}{rr}a & b \\ c & d\end{array}`],
    [eq`EQ \b\bc\[(x)`, eq`[x]`],
    [eq`EQ \b\lc\(\rc\)(\a\vs4\al\co1(1－\f(1,i)))`, eq`\left(\begin{array}{l}1-\frac{1}{i}\end{array}\right)`],
    [eq`EQ \f(\,\(\),2)`, eq`\frac{,()}{2}`],
    [eq`EQ \f(M,2(m+M))`, eq`\frac{M}{2(m+M)}`],
    [eq`EQ \S(3,1)`, eq`{}^3_1`],
    [eq`EQ \a(label(x\,y),z)`, eq`\begin{array}{c}label(x,y) \\ z\end{array}`],
  ]) {
    const result = convertEq(instruction);
    assert.equal(result.status, 'converted', instruction);
    assert.equal(result.text, text, instruction);
    assert.equal(result.sourceText, instruction.trim());
    assert.deepEqual(result.diagnostics, []);
  }
});

test('EQ records the original text and the readability evidence for nested mathematics', () => {
  const instruction = eq`EQ \f(α,β+中文)`;
  assert.deepEqual(convertEq('\u2007' + instruction + '\u2007'), {
    status: 'converted',
    text: eq`\frac{\alpha}{\beta+\text{中文}}`,
    sourceText: instruction,
    diagnostics: [],
    provenance: {
      backend: 'word-eq-static-latex',
      activation: 'none',
      reference: 'https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/1ed1a602-444f-40a4-a056-47f49f911a0a',
      correctness: 'not-independently-verified',
      layout: 'not-reconstructed',
      readability: {
        inputSha256: '121c9b001bbc8e9a20422cdb500e8608ba939a14f47d4505488dfa11424fc4e0',
        changes: { 'remove-symbol-terminator': 2 },
        status: 'applied',
      },
    },
  });
  const array = eq`eq \b\lc\{\rc\ (\a\vs4\al\co1(实数(b＝0),虚数(b≠0)\b\lc\{\rc\ (\a\vs4\al\co1(纯虚数(a＝0),非纯虚数(a≠0)))))`;
  assert.equal(convertEq(array).text,
    eq`\left\{\begin{array}{l}\text{实数}(b=0) \\ \text{虚数}(b\neq0)\left\{\begin{array}{l}\text{纯虚数}(a=0) \\ \text{非纯虚数}(a\neq0)\end{array}\right.\end{array}\right.`);
  const control = convertEq('\u0085' + instruction);
  assert.equal(control.sourceText, instruction);
  assert.equal(control.diagnostics[0].code, 'EQ_CHARACTER_UNRESOLVED');
});

test('EQ keeps invalid instructions and reports the first diagnostic at its scalar offset', () => {
  for (const [code, offset, instructions] of [
    ['EQ_FIELD_TYPE_INVALID', 0, ['REF x', 'EQα', 'EQⅫ', 'EQ_']],
    ['EQ_CHARACTER_UNRESOLVED', 0, ['EQ x\u200ey', 'EQ \uf001', 'EQ \u{f0000}', 'EQ \ud800', 'EQ \u0000']],
    ['EQ_LENGTH_LIMIT', 0, ['EQ ' + '😀'.repeat(65_534)]],
    ['EQ_NODE_LIMIT', 20_483, ['EQ ' + eq`\r(x)`.repeat(4097)]],
    ['EQ_DEPTH_LIMIT', 102, ['EQ ' + eq`\r(`.repeat(33) + 'x' + ')'.repeat(33)]],
    ['EQ_SWITCH_INVALID', 3, [eq`EQ \1`]],
    ['EQ_SWITCH_UNSUPPORTED', 9, [eq`EQ \input(secret)`]],
    ['EQ_OPTION_INVALID', 5, [eq`EQ \f\1(1,2)`]],
    ['EQ_BRACKET_CHARACTER_INVALID', 9, [eq`EQ \b\lc1(x)`]],
    ['EQ_ARGUMENTS_MISSING', 5, [eq`EQ \f1,2`]],
    ['EQ_ARGUMENTS_UNTERMINATED', 10, [eq`EQ 😀\f(1,2`]],
    ['EQ_UNESCAPED_PARENTHESIS', 6, [eq`EQ \f((x),y)`]],
    ['EQ_UNESCAPED_PARENTHESIS', 13, [eq`EQ \a(label(x`]],
    ['EQ_SEPARATOR_AMBIGUOUS', 12, [eq`EQ \f(1,2;3)`]],
    ['EQ_SEPARATOR_AMBIGUOUS', 13, [eq`EQ \a(label(x,y)`]],
    ['EQ_CONTENT_EMPTY', 2, ['EQ', 'EQ \t\r\n']],
    ['EQ_PATTERN_UNSUPPORTED', 0, [
      eq`EQ \f(x)`, eq`EQ \f(,x)`, eq`EQ \r(3,)`, eq`EQ \x(z)`, eq`EQ \x\to\bo(z)`,
      eq`EQ \s\up6(2)`, eq`EQ \o(x,y)`, eq`EQ \o\al(n,1)`, eq`EQ \o(x,\s\do6(→))`,
      eq`EQ \o(x,\s\up0(→))`, eq`EQ \o(x,\s\up6(¯))`, eq`EQ \o(x,\s\up` + '9'.repeat(4500) + '(→))',
      eq`EQ \a\co2(x,y,z)`, eq`EQ \a\co0(x)`, eq`EQ \a\vs128(x)`, eq`EQ \a\vs-1(x)`,
      eq`EQ \a\al\ar(x)`, eq`EQ \a\co1\co2(x,y)`, eq`EQ \a(x,)`,
      eq`EQ \b(x,y)`, eq`EQ \b\lc\q(x)`, eq`EQ \b\lc\{(x)`, eq`EQ \b\rc\)(x)`, eq`EQ \b\lc\(\bc\[(x)`,
    ]],
  ]) {
    for (const instruction of instructions) {
      const result = convertEq(instruction);
      assert.equal(result.status, 'partial', instruction);
      assert.equal('text' in result, false, instruction);
      assert.equal(result.sourceText, instruction.trim());
      assert.equal(result.diagnostics.length, 1);
      assert.deepEqual([result.diagnostics[0].code, result.diagnostics[0].offset], [code, offset], instruction);
      assert.ok(result.diagnostics[0].message);
    }
  }
});

function runs(instruction, spans) {
  const output = [];
  let offset = 0;
  for (const [start, end, style] of spans) {
    output.push({ start: offset, end: start, style: {} }, { start, end, style });
    offset = end;
  }
  return [...output, { start: offset, end: Array.from(instruction).length, style: {} }];
}

test('EQ overstrikes use circled numbers only for centered, baseline digits', () => {
  const one = eq`EQ \o\ac(○,1)`;
  assert.equal(convertEq(one).text, '①');
  assert.equal(convertEq(eq`EQ \o(○,20)`).text, '⑳');
  for (const invalid of [eq`EQ \o(○,0)`, eq`EQ \o(○,21)`, eq`EQ \o\al(○,1)`, eq`EQ \o(○,01)`]) {
    assert.equal(convertEq(invalid).status, 'partial', invalid);
  }
  assert.equal(convertEq(one, runs(one, [[11, 12, { position: '2' }]])).text, '①');
  assert.equal(convertEq(one, runs(one, [[9, 10, { position: '-4' }]])).text, '①');
  for (const style of [{ vertAlign: 'subscript' }, { position: '8' }, { position: '-1' }]) {
    assert.equal(convertEq(one, runs(one, [[11, 12, style]])).status, 'partial');
  }
});

test('EQ binds script styles to source ranges and distinguishes literal and structural diagnostics', () => {
  const overstrike = eq`EQ \o\al(n,1)`;
  const superscript = { vertAlign: 'superscript' }, subscript = { vertAlign: 'subscript' };
  const styled = runs(overstrike, [[9, 10, superscript], [11, 12, subscript]]);
  assert.equal(convertEq(overstrike, styled).text, '{}^n_1');
  assert.equal(convertEq(eq`EQ \o\al(1,n)`, runs(overstrike, [[9, 10, subscript], [11, 12, superscript]])).text, '{}^n_1');
  styled[1].style = { ...superscript, position: '2' };
  assert.equal(convertEq(overstrike, styled).diagnostics[0].message, 'EQ script overstrike contains additional run displacement.');
  styled[1].start++;
  assert.deepEqual(convertEq(overstrike, styled).diagnostics[0], {
    code: 'EQ_STYLE_SPAN_INVALID', message: 'Instruction run ranges must cover the source in order.', offset: 9,
  });

  const fraction = eq`EQ \f(😀i2,1)`, index = 8;
  const script = convertEq(fraction, runs(fraction, [[index, index + 1, superscript]]));
  assert.match(script.text, /i\^2/);
  assert.equal(script.provenance.instructionStyleSource, 'source-run-character-ranges');
  for (const [style, code] of [
    [{ position: '1' }, 'EQ_TEXT_POSITION_UNSUPPORTED'],
    [{ vertAlign: 'unknown' }, 'EQ_TEXT_STYLE_UNSUPPORTED'],
  ]) {
    const result = convertEq(fraction, runs(fraction, [[index, index + 1, style]]));
    assert.equal(result.status, 'partial');
    assert.deepEqual([result.diagnostics[0].code, result.diagnostics[0].offset], [code, index]);
  }
  const prefixStyle = convertEq(fraction, runs(fraction, [[0, 1, superscript]]));
  assert.equal(prefixStyle.diagnostics[0].code, 'EQ_STRUCTURE_STYLE_UNSUPPORTED');
  const short = convertEq(fraction, [{ start: 0, end: 2 }]);
  assert.deepEqual(short.diagnostics[0], {
    code: 'EQ_STYLE_SPAN_INVALID', message: 'Instruction run ranges do not cover the complete source.', offset: 2,
  });
  const escaped = eq`EQ \f(\,,1)`;
  assert.equal(convertEq(escaped, runs(escaped, [[6, 7, superscript]])).text, eq`\frac{,}{1}`);
});

test('unresolved field structure retains conversion provenance and appends its own diagnostic', () => {
  const instruction = eq`EQ \f(1,2)`;
  const admitted = convertEqField({ instruction, runs: null });
  const partial = convertEqField({ instruction, structureUnresolved: true });
  assert.equal(partial.status, 'partial');
  assert.equal('text' in partial, false);
  assert.deepEqual(partial.provenance, admitted.provenance);
  assert.deepEqual(partial.diagnostics, [{
    code: 'EQ_FIELD_STRUCTURE_UNRESOLVED',
    message: 'Nontext instruction content, nested fields or uncertain field boundaries remain source evidence; the assembled text is incomplete.',
    offset: 0,
  }]);
  const invalid = convertEqField({ instruction: eq`EQ \f(x)`, structureUnresolved: true });
  assert.deepEqual(invalid.diagnostics.map(({ code }) => code), ['EQ_PATTERN_UNSUPPORTED', 'EQ_FIELD_STRUCTURE_UNRESOLVED']);
});
