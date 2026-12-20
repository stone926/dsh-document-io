import { test } from 'node:test';
import assert from 'node:assert/strict';
import { inlineFormula, delimitedFormula, formulaCaption } from '../dist/office/formula-reading.js';
import { formulaPieces } from '../dist/office/formula-wrapping.js';
import { linePieces } from '../dist/resource-projection-utils.js';
import { slideView, viewLines } from '../dist/pptx/pptx-serializer.js';
import { orderSlideBlocks } from '../dist/pptx/pptx-positioned-math.js';
import { pptxProvenance } from '../dist/pptx/pptx-types.js';

const l = String.raw;
test('a value and condition in every brace row yield cases while systems, arguments and unpaired rows keep their layout', () => {
  const cases = rows => l`f(x)=\left\{\begin{gathered}${rows}\end{gathered}\right.`;
  assert.equal(inlineFormula(cases(l`a^x,\quad x\leq0,\\(\frac{1}{a})^x\,,\mspace{6mu}x>0`)),
    l`$f(x)=\begin{cases}a^x, & x\leq0, \\ (\frac{1}{a})^x, & x>0\end{cases}$`);
  for (const row of [l`x+y=3\\x-y=2`, l`a,\quad x<0\\b`, l`a(x,\quad y>0)\\b,\quad x\geq0`]) {
    assert.equal(inlineFormula(cases(row)), '$' + cases(row) + '$');
  }
  assert.equal(inlineFormula(l`\cos{}C,\hspace{2bp}a`), l`$\cos C, a$`);
});

test('prose around a formula is readable without flattening math groups or changing authored punctuation', () => {
  assert.equal(inlineFormula(l`\text{第}15\text{组}`), '第15组');
  assert.ok(inlineFormula(l`\text{第}n^2\text{次操作}`).includes('n^2'));
  const expression = l`\text{设}\,f(x)\text{在}U^0(x_0;\delta)\text{内有定义}，\text{若}\lim_{x\to x_0}f(x)=0,`;
  assert.equal(inlineFormula(expression), l`设 $f(x)$ 在 $U^0(x_0;\delta)$ 内有定义，若 $\lim_{x\to x_0}f(x)=0$,`);
  assert.equal(inlineFormula(l`\text{类似可以定义其它极限过程的无穷小}.`), '类似可以定义其它极限过程的无穷小.');
  assert.equal(inlineFormula(l`\text{实验组} \text{对照组}`), '实验组 对照组');
  assert.equal(inlineFormula(l`\text{since every point }x>0`), 'since every point $x>0$');
  assert.equal(inlineFormula(l`x^{\mu}(\mu>0)\text{在}(0，+\infty)\text{的一致连续性}?`),
    l`$x^{\mu}(\mu>0)$ 在 $(0，+\infty)$ 的一致连续性?`);
  assert.equal(inlineFormula(l`f(x)=x^2，\text{在}[0,+\infty)\text{上不一致连续}.`), l`$f(x)=x^2$，在 $[0,+\infty)$ 上不一致连续.`);
});

test('spacing at edges and punctuation is separated from spacing inside expressions', () => {
  assert.equal(inlineFormula(l`\mspace{6mu}\lim_{x\to\infty}x\quad`), l`$\lim_{x\to\infty}x$`);
  assert.equal(inlineFormula(l`p_{i\centerdot}=1\mspace{6mu},\mspace{6mu}i=1,2`), l`$p_{i\centerdot}=1, i=1,2$`);
  assert.equal(inlineFormula(l`H_0\:\:\:\:\:\:H_1`), l`$H_0\quad H_1$`);
  for (const expr of [l`a\quad b`,l`a\mspace{6mu}b`,l`1\ 2`, l`a\,b`,l`\text{未解码}^2`,l`\text{合格率}=\frac{1}{2}`,
    l`\frac{\text{通过人数}}{\text{报名人数}}`,l`\text{实验组}\leq x`,l`x+\text{未知}=y`,l`x_\text{最大}`,l`x_{\text{最大}}`,
    l`\left(\text{上界}\right)`,l`\begin{matrix}\text{上行}\\\text{下行}\end{matrix}`,
    l`\text{[missing term]}\text{其余部分}`,l`\text{双重\{嵌套\}}`,l`\text{不完整`,l`\custom\text{命令}`]) {
    assert.equal(inlineFormula(expr), '$' + expr + '$', expr);
  }
  assert.equal(delimitedFormula(l`x \text{设} $y$`),l`x \text{设} $y$`);
});

test('connective words stay in prose around absolute values but the contents of a norm stay mathematical', () => {
  assert.equal(inlineFormula(l`\text{又}∵\mspace{6mu}\left|x\right|\mspace{6mu}=|y|`), l`又 $∵ \left|x\right| =|y|$`);
  assert.equal(inlineFormula(l`\text{即}\mspace{6mu}|x-y|=0,`), l`即 $|x-y|=0$,`);
  assert.equal(inlineFormula(l`\text{以}\vec{a}\text{代入，}\text{得}`), l`以 $\vec{a}$ 代入，得`);
  for (const value of [l`\left|\text{得分}\right|`, l`|\text{又}|`, l`\left|\text{又}`, l`\frac{\text{得}}{2}`]) {
    assert.equal(inlineFormula(value), '$' + value + '$');
  }
});

test('a timing target ends on a complete mathematical boundary', () => {
  const prefix = l`\lim_{n\to\infty} \frac{n^2+1}{n^2+2}`;
  assert.equal(formulaCaption('$' + prefix + '=' + 'x'.repeat(100) + '$'), '$' + prefix + '$ …');
  assert.equal(formulaCaption(l`$\begin{gathered}a_{2^k-1}=` + 'y'.repeat(100) + l`\end{gathered}$`), '$a_{2^k-1}$ …');
  assert.equal(formulaCaption(l`A $\frac{a=b}{` + 'y'.repeat(100) + '}$'), 'A…');
});

test('narrow rows preserve inline figure names and keep the closing delimiter with the radical', () => {
  const line = '  on click · entrance · group "给定近似解 [figure 5]，形成并求解线性方程组" · show (1 ms)';
  const fields = [...linePieces(line, 32, false, true)].map(p => p.prefix + line.slice(p.start, p.end));
  assert.ok(fields.some(chunk => chunk.includes('[figure 5]')));
  assert.equal(fields.map(chunk => chunk.replace(/^\[continued\] /u, '')).join(''), line);
  const math = l`$d=\frac{|Ax_0+By_0+Cz_0+D|}{\sqrt{A^2+B^2+C^2}}$`;
  const chunks = [...viewLines(math, 32)];
  assert.ok(chunks.at(-1).endsWith(l`\sqrt{A^2+B^2+C^2}}$`), chunks.join('\n'));
  assert.equal(chunks.map(chunk => chunk.replace(/^\[continued\] /u, '')).join(''), math);
  assert.ok([...chunks, ...fields].every(chunk => chunk.length <= 32));
});

test('wrapping preserves every source position and keeps short formulas and long control words intact', () => {
  const formula = l`$\lim_{n\to\infty} \frac{n^8+3n^5+2}{n^9+10n^8+3n}=\lim_{n\to\infty} \frac{\frac{1}{n}+\frac{3}{n^4}+\frac{2}{n^9}}{1+\frac{10}{n}+\frac{3}{n^8}}=0$`;
  const lines = ['（2） ' + formula, '前缀 😀 ' + 'a'.repeat(46) + l`$\frac{1}{x}$ 尾部`, '甲 $x+𝛼$ 乙 $β$ 丙',
    l`$x^{12}\text{a} [U+1234] \sqrt{\frac{\frac{x}{y}}{z}}$`, 'A <sub>123</sub> $n^2$'];
  for (let width = 14; width <= 82; width++) {
    for (const line of lines) {
      const chunks = [...viewLines(line, width)];
      assert.ok(chunks.every(s => s.length <= width && s.isWellFormed()));
      assert.equal(chunks.map(s => s.replace(/^\[continued\] /u, '')).join(''), line);
      const parts = [...linePieces(line, width)];
      assert.equal(parts.map(p => line.slice(p.start, p.end)).join(''), line);
      assert.ok(parts.every(p => p.prefix.length + p.end - p.start <= width && line.slice(p.start, p.end).isWellFormed()));
      assert.equal([...formulaPieces(line, width)].map(t => t.text).join(''), line);
    }
  }
  assert.equal([...viewLines(lines[1], 64)].filter(v => v.includes(l`$\frac{1}{x}$`)).length, 1);
  const wrapped = [...viewLines(formula, 64)].join('\n');
  for (const command of ['frac','lim','infty']) assert.equal(wrapped.split('\\' + command).length, formula.split('\\' + command).length);
});

test('only an intact row joins its label to the formula and preserves source locations even in a narrow window', () => {
  const block = (id, box, text, formula = false) => {
    const item = { self_ref: '#/texts/' + id, label: 'paragraph', text, content_layer: 'body', prov: [pptxProvenance(1, box)] };
    return { items: [item], box, binaryBox: box, ...(formula && { formula: item }) };
  };
  const lead = block(1, [0, 100, 60, 140], '（1）');
  const term = block(2, [64, 80, 260, 160], l`$\frac{x}{2}=\frac{y}{4}$`, true);
  const right = block(3, [560, 100, 730, 140], 'other');
  const rows = orderSlideBlocks([term, right, lead]).flatMap(block => block.items);
  const read = hidden => [...slideView({ page_no: 1 }, rows, hidden)].slice(1);
  const [first, other] = read(new Set());
  assert.equal(first.text, '（1） ' + term.formula.text);
  assert.deepEqual(first.block.mergedBlockIds, ['#/texts/2']);
  assert.equal(first.block.locations.length, 2);
  assert.equal(other.text, 'other');
  assert.equal(read(new Set(['#/texts/2']))[0].text, '（1）');
  assert.equal(read(new Set(['#/texts/1']))[0].text, term.formula.text);
  const lines = [...viewLines(first.text, 18)];
  assert.ok(lines.every(s => s.length <= 18));
  assert.equal(lines.map(v => v.replace(/^\[continued\] /u, '')).join(''), first.text);
});
