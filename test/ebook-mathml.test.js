import test from 'node:test';
import assert from 'node:assert/strict';
import { parseFragment } from 'parse5';
import { readMathML } from '../dist/ebook/ebook-mathml.js';

function read(body, attrs = '') {
  return readMathML(parseFragment(`<math ${attrs}>${body}</math>`).childNodes[0]);
}

test('presentation MathML preserves grouping, operators, limits and font changes', () => {
  for (const [input, text] of [
    ['<mfrac><mi>a</mi><mi>b</mi></mfrac><mo>+</mo><msup><mi>x</mi><mn>2</mn></msup>', '\\frac{a}{b}+x^2'],
    ['<mover><mrow><mi>A</mi><mi>B</mi></mrow><mo>→</mo></mover>', '\\overrightarrow{AB}'],
    ['<mroot><mi>x</mi><mn>3</mn></mroot><mo>≤</mo><msqrt><mi>α</mi></msqrt>', '\\sqrt[3]{x}\\leq\\sqrt{\\alpha}'],
    ['<mmultiscripts><mi>C</mi><mprescripts/><mn>6</mn><mn>14</mn></mmultiscripts>', '{}_6^{14}C'],
    ['<munderover><mo>∑</mo><mrow><mi>i</mi><mo>=</mo><mn>1</mn></mrow><mi>n</mi></munderover>'
      + '<mfrac><msub><mi>x</mi><mi>i</mi></msub><mi>n</mi></mfrac>', '\\sum_{i=1}^n\\frac{x_i}{n}'],
    ['<mi>sin</mi><mo>⁡</mo><mi>x</mi>', '\\sin x'],
    ['<mi>x</mi><mtext> hello 50% &amp; $x </mtext>', 'x\\text{hello 50\\% \\& \\$x}'],
    ['<mstyle mathvariant="bold"><mi>𝐚</mi><mo>=</mo><mi mathvariant="double-struck">R</mi><mi mathvariant="normal">m</mi></mstyle>',
      '\\mathbf{a}=\\mathbb{R}\\mathrm{m}'],
    ['<mfenced open="" close="|" separators=""><mi>a</mi><mi>b</mi></mfenced>', '\\left.ab\\right|'],
    ['<mo>(</mo><mfrac linethickness="0"><mi>n</mi><mi>k</mi></mfrac><mo>)</mo>', '(\\substack{n\\\\k})'],
    ['<mfenced><mtable><mtr><mtd><mn>1</mn></mtd><mtd><mn>2</mn></mtd></mtr>'
      + '<mtr><mtd><mi>x</mi></mtd><mtd><mi>y</mi></mtd></mtr></mtable></mfenced>',
      '\\begin{pmatrix}1&2\\\\x&y\\end{pmatrix}'],
  ]) assert.deepEqual(read(input), { text, incomplete: false }, input);
});

test('select one MathML representation, leave holes visible and distinguish literal alternatives', () => {
  assert.deepEqual(read('<semantics><mi>x</mi><annotation encoding="application/x-tex">duplicate</annotation></semantics>'
    + '<mphantom><mi>hidden</mi></mphantom>', 'alttext="another"'), { text: 'x', incomplete: false });
  assert.deepEqual(read('<mfrac><mi>x</mi></mfrac>'), { text: '\\frac{x}{\\text{[missing denominator]}}', incomplete: true });
  assert.deepEqual(read('<merror><mi>V</mi></merror>', 'alttext="Volume &lt; Area"'), {
    text: 'Volume < Area', alternative: true, incomplete: true,
  });
  assert.deepEqual(read('<maction actiontype="toggle" selection="2"><mi>A</mi><mi>B</mi></maction>'), {
    text: 'B', incomplete: true,
  });
  assert.deepEqual(read('<mi>A\uE122B</mi>'), { text: 'A\\text{[unknown symbol]}B', incomplete: true });
  const merged = read('<mtable><mtr><mtd columnspan="2"><mi>z</mi></mtd></mtr></mtable>');
  assert.ok(merged.incomplete);
  assert.match(merged.text, /unknown layout.*z/u);
  assert.doesNotMatch(merged.text, /matrix|columnspan/u);
});
