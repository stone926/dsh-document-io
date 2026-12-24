import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import test from 'node:test';
import { latexText, mathFence, normalizeLatex, rootIndex, scriptBase } from '../dist/office/office-math-latex.js';
import { convertOmml, OMML_MAX_DEPTH, OMML_NAMESPACES, OmmlSourceError, renderOmml } from '../dist/office/office-math-omml.js';
import { readXmlTree, serializeXmlFragment, XmlBudget, xmlFragmentExceedsByteLimit } from '../dist/word/word-xml.js';

const [M, M_STRICT] = OMML_NAMESPACES;
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const raw = String.raw;
const element = (tag, body) => '<m:' + tag + '>' + body + '</m:' + tag + '>';
const run = text => element('r', element('t', text));
const wrap = (body, namespace = M, tag = 'oMath') => '<m:' + tag + ' xmlns:m="' + namespace + '" xmlns:w="' + W + '" xmlns:fill="' + W14 + '">' + body + '</m:' + tag + '>';
const slot = (tag, value) => element(tag, run(value));
const properties = (tag, body) => element(tag + 'Pr', body);
const value = (tag, attribute) => '<m:' + tag + ' m:val="' + attribute + '"/>';

async function xmlTree(xml) {
  const fail = message => { throw new Error(message); };
  async function* source() { yield Buffer.from(xml); }
  return readXmlTree(source(), new XmlBudget({ corrupt: fail, tooLarge: fail }, 1_000, 256, 1_000_000));
}

test('LaTeX cleanup preserves style and script binding, and records the changes', () => {
  const source = raw`\frac{\mathrm{a}\mathrm{b}}{\text{长}\text{度}}+x_{{1}}\pm{}z+\mathrm{\pi{}}^{2}`;
  const expected = raw`\frac{\mathrm{ab}}{\text{长度}}+x_1\pm z+\mathrm{\pi}^2`;
  const result = normalizeLatex(source);
  assert.equal(result.text, expected);
  assert.deepEqual(result.provenance, {
    inputSha256: createHash('sha256').update(source).digest('hex'),
    changes: {
      'merge-mathrm': 1, 'merge-text': 1, 'remove-single-script-braces': 3,
      'replace-infix-terminator': 1, 'remove-symbol-terminator': 1,
    },
    status: 'applied',
  });
  assert.deepEqual(normalizeLatex(expected).provenance.changes, {});
  for (const unchanged of [
    raw`\mathrm{a}\mathrm{b}'`, raw`x_{i}9+x_{12}+x^{2}.5`, 'x_{i}\u0301',
    raw`\alpha{}E+\alpha{}汉+\alpha{}'`, raw`\text{[OMML unknown]}\text{汉字}`,
    raw`\operatorname* {x_{1}}`, raw`\begin {array}[t]{c@{$x_{1}$}}y_{2}\end{array}`,
  ]) assert.equal(normalizeLatex(unchanged).text, unchanged);
});

test('LaTeX lexical and resource limits leave source text intact', () => {
  for (const [source, reason] of [
    [raw`\custom{a}{\text{甲}\text{乙}}`, 'unknown-command'],
    [raw`\begin{verbatim}x_{1}\end{verbatim}`, 'unsupported-environment'],
    [raw`\alpha{}%comment`, 'unsupported-comment'],
    [raw`\verb|{x}|`, 'unsupported-lexical-command'],
    [raw`\text{甲}\text{乙`, 'unbalanced-braces'],
    ['x\\', 'unfinished-escape'],
    ['{'.repeat(129) + 'x' + '}'.repeat(129), 'nesting-budget'],
    ['{}'.repeat(100_001), 'token-budget'],
    ['α'.repeat(1_000_001), 'text-budget'],
  ]) {
    const result = normalizeLatex(source);
    assert.equal(result.text, source);
    assert.equal(result.provenance.status, 'skipped');
    assert.equal(result.provenance.reason, reason);
  }
});

test('LaTeX joins adjacent bold atoms and compacts repeated math spaces within style scopes', () => {
  const source = raw`\mathbf{a}\mathbf{b}+\boldsymbol{l}\boldsymbol{o}\boldsymbol{g}+\mathrm{0,\ \ \ \ k=5}+\text{a\ \ \ \ b}`;
  const result = normalizeLatex(source);
  assert.equal(result.text, raw`\mathbf{ab}+\boldsymbol{log}+\mathrm{0,\quad k=5}+\text{a\ \ \ \ b}`);
  assert.deepEqual(result.provenance.changes, { 'merge-mathbf': 1, 'merge-boldsymbol': 2, 'collapse-spacing': 3 });
});

test('LaTeX text escapes literal input and preserves mathematical alphabets', () => {
  assert.equal(latexText(raw`\input{bad}_%&#$`), raw`\backslash{}input\{bad\}\_\%\&\#\$`);
  assert.equal(latexText('ℱ⊆ℝ'), raw`\mathcal{F}\subseteq{}\mathbb{R}`);
  assert.equal(latexText('𝐀+𝑥+𝜶+𝘼+ℎ+°+中文'), raw`\mathbf{A}+x+\boldsymbol{\alpha{}}+\boldsymbol{\mathsf{A}}+h+°+\text{中文}`);
  assert.equal(latexText('\u{f0000}'), raw`\text{[unknown symbol]}`);
  assert.equal(latexText('5Ω+ᵝᵟᵡᶿ+\u0374+Ω'), raw`5\text{Ω}+\text{ᵝᵟᵡᶿ}+ʹ+\Omega{}`);
  assert.equal(scriptBase('x'), 'x');
  assert.equal(scriptBase("x'"), "{x'}");
  assert.equal(rootIndex('3'), '[3]');
  assert.equal(rootIndex('n]'), '[{n]}]');
  assert.equal(mathFence(raw`\langle`, 'x', raw`\rangle`) + 'y', raw`\left\langle x\right\rangle y`);
});

test('mathematical Greek font bases preserve variant identity in every alphabet', () => {
  const variants = [
    [17, 7, 'ϴ', raw`\Theta`],
    [52, 30, raw`\epsilon`, raw`\varepsilon`],
    [53, 33, raw`\vartheta`, raw`\theta`],
    [54, 35, raw`\varkappa`, raw`\kappa`],
    [55, 47, raw`\phi`, raw`\varphi`],
    [56, 42, raw`\varrho`, raw`\rho`],
    [57, 41, raw`\varpi`, raw`\pi`],
  ];
  for (const [start, style] of [
    [0x1d6a8, body => raw`\mathbf{${body}}`],
    [0x1d6e2, body => body],
    [0x1d71c, body => raw`\boldsymbol{${body}}`],
    [0x1d756, body => raw`\boldsymbol{\mathsf{${body}}}`],
    [0x1d790, body => raw`\boldsymbol{\mathsf{${body}}}`],
  ]) {
    for (const [variant, regular, variantLatex, regularLatex] of variants) {
      const project = offset => normalizeLatex(latexText(String.fromCodePoint(start + offset))).text;
      assert.equal(project(variant), style(variantLatex));
      assert.equal(project(regular), style(regularLatex));
    }
  }
});

test('transitional and strict OMML preserve nested formula structure', async () => {
  const script = element('sSup', slot('e', 'xy') + slot('sup', '2'));
  const radical = element('rad', slot('deg', 'n+1') + slot('e', 'y'));
  const source = element('f', element('num', script) + element('den', radical));
  for (const namespace of [M, M_STRICT]) {
    const result = await convertOmml(wrap(source, namespace));
    assert.equal(result.text, raw`\frac{{xy}^2}{\sqrt[{n+1}]{y}}`);
    assert.equal(result.sourceCoverage, 'accounted');
    assert.deepEqual(result.diagnostics, []);
  }
  const para = await convertOmml(wrap(element('oMath', run('α+β')), M_STRICT, 'oMathPara'));
  assert.equal(para.text, raw`\alpha+\beta`);
});

test('OMML honors fractions, script visibility, limit placement and structural functions', async () => {
  for (const [type, expected] of [
    ['bar', raw`\frac{n}{k}`], ['noBar', raw`\genfrac{}{}{0pt}{}{n}{k}`], ['lin', '{n}/{k}'], ['skw', raw`{}^n\! / \!{}_k`],
  ]) {
    const result = await convertOmml(wrap(element('f', properties('f', value('type', type)) + slot('num', 'n') + slot('den', 'k'))));
    assert.equal(result.text, expected);
    assert.deepEqual(result.diagnostics, []);
  }
  const hidden = element('sSub', properties('sSub', '<m:subHide/>') + slot('e', 'A') + slot('sub', 'hidden'));
  const nary = element('nary', properties('nary', value('chr', '∑') + value('limLoc', 'undOvr') + '<m:supHide/>') + slot('sub', 'i=1') + slot('sup', 'hidden') + slot('e', 'x'));
  const upward = [...'sin'].map(char => element('r', properties('r', value('sty', 'p')) + element('t', char))).join('');
  const func = element('func', element('fName', upward) + slot('e', 'x'));
  const result = await convertOmml(wrap(hidden + nary + func));
  assert.equal(result.text, raw`A\sum_{i=1} {x}\sin {x}`);
  assert.deepEqual(result.provenance.layoutNotes, ['naryPr/limLoc=undOvr: placement/typography not exactly reconstructed']);
});

test('OMML recognizes a function with Word appearance properties and a split parenthesis', async () => {
  const fill = '<fill:textFill><fill:solidFill><fill:schemeClr fill:val="tx1"/></fill:solidFill></fill:textFill>';
  const appearance = '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>'
    + '<w:color w:val="000000"/>' + fill + '</w:rPr>';
  const name = element('fName', element('r', properties('r', value('sty', 'p')) + appearance + element('t', 'exp'))
    + element('ctrlPr', appearance.replace('</w:rPr>', '<w:i/></w:rPr>')));
  const split = element('func', name + slot('e', '(')) + run('ilθ)');
  const result = await convertOmml(wrap(split));
  assert.equal(result.text, raw`\exp(il\theta)`);
  assert.deepEqual(result.diagnostics, []);
  assert.ok(result.provenance.layoutNotes.includes('Word run property: rFonts'));
  assert.ok(result.provenance.layoutNotes.includes('Word run property: color'));
  assert.ok(result.provenance.layoutNotes.includes('Word run property: i'));
  assert.deepEqual(result.provenance.wordRunAppearance.map(record => record.paths), [[[0, 0, 0, 1, 2], [0, 0, 1, 0, 2]]]);

  const full = await convertOmml(wrap(element('func', name + slot('e', 'x+y'))));
  assert.equal(full.text, raw`\exp {x+y}`);

  const styled = element('fName', element('r', properties('r', value('sty', 'b')) + appearance + element('t', 'exp')));
  const bold = await convertOmml(wrap(element('func', styled + slot('e', 'x'))));
  assert.equal(bold.text, raw`\boldsymbol{\exp} {x}`);
  const letters = await convertOmml(wrap(element('r', properties('r', value('sty', 'b')) + element('t', 'exp'))));
  assert.equal(letters.text, raw`\mathbf{exp}`);
});

test('OMML represents delimiters, matrix cells, equation arrays and decorations', async () => {
  const matrix = element('m', element('mr', slot('e', 'a') + slot('e', 'b')) + element('mr', slot('e', 'c') + slot('e', 'd')));
  const delimiters = element('d', properties('d', value('begChr', '[') + value('endChr', ']')) + element('e', matrix));
  const array = element('eqArr', slot('e', 'a=b') + slot('e', 'c=d'));
  const result = await convertOmml(wrap(delimiters + array));
  assert.equal(result.text, raw`\begin{bmatrix}a & b \\ c & d\end{bmatrix}\begin{gathered}a=b \\ c=d\end{gathered}`);
  for (const [source, expected] of [
    [element('acc', properties('acc', value('chr', '\u0305')) + slot('e', 'x')), raw`\overline{x}`],
    [element('bar', '<m:barPr/>' + slot('e', 'x')), raw`\underline{x}`],
    [element('groupChr', slot('e', 'x+y')), raw`\underbrace{x+y}`],
    ...[['\u20d7', 'top', 'overrightarrow'], ['\u20d6', 'top', 'overleftarrow'], ['\u20e1', 'top', 'overleftrightarrow'],
      ['\u20ef', 'bot', 'underrightarrow'], ['\u20ee', 'bot', 'underleftarrow'], ['↔', 'bot', 'underleftrightarrow']]
      .map(([glyph, position, command]) => [
        element('groupChr', properties('groupChr', value('chr', glyph) + value('pos', position)) + slot('e', 'AB')),
        '\\' + command + '{AB}',
      ]),
    [element('sPre', slot('sub', 'i') + slot('sup', 'j') + slot('e', 'x')), raw`{}_i^j{x}`],
    [element('limUpp', slot('e', 'lim') + slot('lim', 'n→∞')), raw`\overset{n\to\infty}{lim}`],
    [element('borderBox', slot('e', 'x')), raw`\boxed{x}`],
    [element('phant', properties('phant', value('show', '0')) + slot('e', 'x')), raw`\phantom{x}`],
  ]) {
    const decorated = await convertOmml(wrap(source));
    assert.equal(decorated.text, expected);
    assert.deepEqual(decorated.diagnostics, []);
  }
});

test('OMML flattens one equation row and retains array placement evidence', async () => {
  const array = element('eqArr', properties('eqArr', value('maxDist', '1') + value('baseJc', 'top')) + slot('e', 'x=1'));
  for (const source of [wrap(array), wrap(element('oMath', array), M, 'oMathPara')]) {
    const single = await convertOmml(source);
    assert.equal(single.text, 'x=1');
    assert.deepEqual(single.provenance.layoutNotes, [
      'eqArrPr/baseJc=top: placement/typography not exactly reconstructed',
      'eqArrPr/maxDist=1: placement/typography not exactly reconstructed',
    ]);
    assert.deepEqual(single.diagnostics, []);
  }

  for (const property of ['<m:aln/>', '<m:brk m:alnAt="1"/>']) {
    const alignedRun = element('r', properties('r', property) + element('t', '=1'));
    const aligned = await convertOmml(wrap(element('eqArr', element('e', run('x') + alignedRun))));
    assert.equal(aligned.text, raw`\begin{gathered}x=1\end{gathered}`);
    assert.deepEqual(aligned.diagnostics, []);
  }

  const matrix = await convertOmml(wrap(element('m', element('mr', slot('e', 'a') + slot('e', 'b')))));
  assert.equal(matrix.text, raw`\begin{matrix}a & b\end{matrix}`);

  const operand = await convertOmml(wrap(run('z-') + array));
  assert.equal(operand.text, raw`z-\begin{gathered}x=1\end{gathered}`);
  const subscript = await convertOmml(wrap(element('sSub', element('e', array) + slot('sub', 'i'))));
  assert.equal(subscript.text, raw`{\begin{gathered}x=1\end{gathered}}_i`);
});

test('OMML applies matching run and character font layers once', async () => {
  const alphabetRun = (text, alphabet = 'script', style = 'i') => element('r',
    properties('r', value('scr', alphabet) + value('sty', style)) + element('t', text));
  for (const [source, expected] of [
    [alphabetRun('ℱ'), raw`\mathcal{F}`],
    [alphabetRun('ℱ𝒜B'), raw`\mathcal{FAB}`],
    [alphabetRun('ℱ', 'script', 'b'), raw`\boldsymbol{\mathcal{F}}`],
    [alphabetRun('ℱ𝓕'), raw`\mathcal{F\boldsymbol{\mathcal{F}}}`],
    [alphabetRun('ℝ', 'double-struck'), raw`\mathbb{R}`],
    [alphabetRun('A', 'double-struck'), raw`\mathbb{A}`],
    [alphabetRun('𝔄', 'fraktur'), raw`\mathfrak{A}`],
    [alphabetRun('𝚡', 'monospace'), raw`\mathtt{x}`],
    [alphabetRun('𝖠', 'sans-serif'), raw`\mathsf{A}`],
    [alphabetRun('𝐀', 'roman', 'b'), raw`\mathbf{A}`],
    [alphabetRun('𝑨', 'roman', 'bi'), raw`\boldsymbol{A}`],
    [alphabetRun('𝓕ℱAℝ', 'script', 'b'), raw`\boldsymbol{\mathcal{FFA\mathbb{R}}}`],
    [alphabetRun('𝝕+𝝅', 'roman', 'bi'), raw`\boldsymbol{\varpi+\pi}`],
    [run('ℱ+B'), raw`\mathcal{F}+B`],
  ]) {
    const result = await convertOmml(wrap(source));
    assert.equal(result.text, expected);
    assert.deepEqual(result.diagnostics, []);
  }
});

test('OMML leaves default upright math atoms bare and keeps meaningful run styles', async () => {
  const upright = (text, extra = '') => element('r', properties('r', value('sty', 'p') + extra) + element('t', text));
  const power = element('sSup', element('e', upright('12')) + slot('sup', '3'));
  const source = upright('0') + upright('=') + upright('⋯') + upright('+') + power
    + upright('x=0') + upright('π') + upright('0', '<m:nor/>') + upright('≤∞·2');
  const result = await convertOmml(wrap(source));
  assert.equal(result.text, raw`0=\cdots+{12}^3\mathrm{x}=0\mathrm{\pi}0\leq\infty\cdot2`);
  assert.deepEqual(result.diagnostics, []);
});

test('OMML retains namespace-aware appearance and declared symbol font evidence', async () => {
  const fill = '<fill:textFill><fill:solidFill><fill:schemeClr fill:val="tx1"/></fill:solidFill></fill:textFill>';
  const font = '<w:rFonts w:ascii="SymbolMT" w:hAnsi="SymbolMT"/>';
  const styled = (text, props) => element('r', '<w:rPr>' + props + '</w:rPr>' + element('t', text));
  const result = await convertOmml(wrap(styled('x', fill) + styled('y', fill) + styled('\uf0ce\uf0cd\uf0ec', font)));
  assert.equal(result.text, raw`xy\in\subseteq{}⎧`);
  assert.equal(result.sourceCoverage, 'accounted');
  assert.deepEqual(result.provenance.wordRunAppearance.map(record => record.paths), [[[0, 0, 0], [1, 0, 0]]]);
  assert.match(result.provenance.wordRunAppearance[0].sourceXml, /xmlns:fill=/);
  const mappings = result.provenance.symbolMappings;
  assert.deepEqual(mappings.map(item => [item.path, item.scalarIndex, item.decoded]), [
    [[2, 1], 0, '∈'], [[2, 1], 1, '⊆'], [[2, 1], 2, '⎧'],
  ]);
  assert.equal(mappings[2].component, true);
  assert.match(mappings[2].mapSha256, /^[a-f0-9]{64}$/);
});

test('OMML keeps required prefix declarations in validated appearance and complete scope for unknown markup', async () => {
  const runWithFill = color => '<m:r xmlns:shade="' + W14 + '" xmlns:alias="urn:qname-value"><w:rPr>'
    + '<fill:textFill xmlns:unused="urn:unused"><shade:solidFill>' + color + '</shade:solidFill></fill:textFill></w:rPr><m:t>x</m:t></m:r>';
  const supported = await convertOmml(wrap(runWithFill('<shade:schemeClr fill:val="tx1"/>')));
  assert.equal(supported.sourceCoverage, 'accounted');
  assert.equal(supported.provenance.wordRunAppearance[0].sourceXml,
    '<fill:textFill xmlns:fill="' + W14 + '" xmlns:shade="' + W14 + '"><shade:solidFill><shade:schemeClr fill:val="tx1"/></shade:solidFill></fill:textFill>');
  const unknown = await convertOmml(wrap(runWithFill('<shade:schemeClr fill:val="tx1" fill:future="alias:item"/>')));
  assert.equal(unknown.sourceCoverage, 'partial');
  for (const evidence of [unknown.provenance.wordRunAppearance[0], unknown.diagnostics[0]]) {
    assert.match(evidence.sourceXml, /xmlns:alias="urn:qname-value"/);
    assert.match(evidence.sourceXml, /fill:future="alias:item"/);
  }
});

test('OMML reports literal XML, unknown namespaces, and invalid properties with paths', async () => {
  const body = element('f', slot('num', 'x'))
    + element('rad', properties('rad', '<m:ctrlPr/>PROPERTY_TAIL' + value('degHide', 'maybe')) + slot('e', 'y'))
    + '<f xmlns="urn:foreign">visible</f>' + run('\uf779');
  const result = await convertOmml(wrap(body));
  assert.equal(result.sourceCoverage, 'partial');
  assert.match(result.text, /PROPERTY\\_TAIL/);
  assert.match(result.text, /visible/);
  assert.deepEqual(result.diagnostics.map(item => [item.path, item.message]), [
    [[0], 'missing den'],
    [[1, 0, 0], 'unexpected XML tail text'],
    [[1, 0, 1], 'unsupported property degHide'],
    [[2], 'uninterpreted f'],
    [[3, 0], 'unresolved U+F779'],
  ]);
  assert.match(result.diagnostics[3].sourceXml, /xmlns="urn:foreign"/);
  assert.equal(result.diagnostics[4].code, 'SYMBOL_PUA_UNMAPPED');
  assert.equal((await convertOmml(wrap(''))).diagnostics[0].code, 'MATH_SOURCE_EMPTY');
});

test('OMML direct XML tree conversion binds paths to the formula subtree', async () => {
  const document = await xmlTree('<wrapper xmlns:m="' + M + '"><before/>' + element('oMath', element('future', run('x'))) + 'foreign tail</wrapper>');
  const result = renderOmml(document.children[1]);
  assert.deepEqual(result.diagnostics[0].path, [0]);
  assert.match(result.diagnostics[0].sourceXml, /xmlns:m=/);
  assert.doesNotMatch(result.text, /foreign/);
  assert.doesNotMatch(JSON.stringify(result.diagnostics), /foreign tail/);
});

test('OMML rejects unsafe parse input and bounds native tree conversion', async () => {
  await assert.rejects(convertOmml('<!DOCTYPE x [<!ENTITY y "x">]>' + wrap('&y;')), OmmlSourceError);
  await assert.rejects(convertOmml(wrap(run('中'.repeat(333_334)))), OmmlSourceError);
  await assert.rejects(convertOmml('<not-math/>'), RangeError);
  const nesting = OMML_MAX_DEPTH + 1;
  const tree = await xmlTree(wrap('<m:e>'.repeat(nesting) + 'x' + '</m:e>'.repeat(nesting)));
  assert.throws(() => renderOmml(tree), /OMML nesting exceeds the conversion budget/);
});

test('OMML applies the escaped UTF-8 fragment budget before the conversion depth limit', async () => {
  const nesting = OMML_MAX_DEPTH + 1;
  const tree = await xmlTree(wrap('<m:e>'.repeat(nesting) + '>'.repeat(250_000) + '</m:e>'.repeat(nesting)));
  assert.throws(() => renderOmml(tree), OmmlSourceError);
});

test('fragment byte measurement includes inherited declarations and escapes, with optional root tail', async () => {
  const tree = await xmlTree('<root xmlns:m="' + M + '" xmlns:other="urn:example?x&amp;y"><m:oMath other:val="💡&#9;&quot;">&lt;测试&gt;&#13;<m:t/>follow &amp; tail</m:oMath>外部&amp;</root>');
  const math = tree.children[0];
  const xml = serializeXmlFragment(math, false);
  assert.match(xml, /xmlns:other="urn:example\?x&amp;y"/);
  assert.match(xml, /other:val="💡&#9;&quot;"/);
  assert.match(xml, /&lt;测试&gt;&#13;<m:t\/>follow &amp; tail/);
  for (const includeTail of [false, true]) {
    const byteLength = Buffer.byteLength(serializeXmlFragment(math, includeTail));
    assert.equal(xmlFragmentExceedsByteLimit(math, byteLength, includeTail), false);
    assert.equal(xmlFragmentExceedsByteLimit(math, byteLength - 1, includeTail), true);
  }
  math.tail = '外'.repeat(333_334);
  assert.equal(renderOmml(math).sourceCoverage, 'partial');
});

test('LaTeX cleanup handles MTEF arrows, OMML genfrac, math function groups, quantifiers, and command-headed script bases', () => {
  assert.equal(
    normalizeLatex(raw`\overset{\text{浓}\text{硫}\text{酸}}{\underset{\mathrm{\Delta{}}}{\rightarrow}}`).text,
    raw`\overset{\text{浓硫酸}}{\underset{\mathrm{\Delta}}{\rightarrow}}`,
  );
  assert.equal(
    normalizeLatex(raw`\mathrm{C}{\mathrm{H}}_{3}\mathrm{C}\mathrm{O}\mathrm{O}\mathrm{C}{\mathrm{H}}_{3}\overset{\text{碱}}{\rightarrow}\mathrm{C}{\mathrm{H}}_{3}\mathrm{O}\mathrm{H}`).text,
    raw`\mathrm{C}\mathrm{H}_3\mathrm{COOC}\mathrm{H}_3\overset{\text{碱}}{\rightarrow}\mathrm{C}\mathrm{H}_3\mathrm{OH}`,
  );
  assert.equal(
    normalizeLatex(raw`\exp {\left(\frac{1\times{}F\times{}\left(1.36-0.4\right)}{298R}\right)}`).text,
    raw`\exp {\left(\frac{1\times F\times(1.36-0.4)}{298R}\right)}`,
  );
  assert.equal(
    normalizeLatex(raw`\forall{}k,\exists{}N_1,{\lim}_{n\to\infty}a_n+\frac{4{\pi}^{2}km}{r^2}+{\Delta}_{r}H_m+{\overline{x}}_A+\genfrac{}{}{0pt}{}{n}{k}`).text,
    raw`\forall k,\exists N_1,\lim_{n\to\infty}a_n+\frac{4\pi^{2}km}{r^2}+\Delta_{r}H_m+\overline{x}_A+\genfrac{}{}{0pt}{}{n}{k}`,
  );
  const chemical = normalizeLatex(raw`\mathrm{C}\mathrm{H}_3\mathrm{COOC}\mathrm{H}_3`);
  assert.deepEqual(chemical.provenance.changes, {});
  assert.equal(normalizeLatex(raw`\frac{1}{2}^2+{xy}^2`).text, raw`\frac{1}{2}^2+{xy}^2`);
});

test('LaTeX cleanup simplifies flat fences and symmetric matrix fences while preserving tall, bar, and TeX boundaries', () => {
  const cases = [
    [raw`\mathrm{O}\left(f\left(n\right)\right)+\mathrm{O}\left(g\left(n\right)\right)`, raw`\mathrm{O}(f(n))+\mathrm{O}(g(n))`],
    [raw`\left[a,b\right)+\left(0,1\right]`, raw`[a,b)+(0,1]`],
    [raw`\left\lfloor n/2\right\rfloor `, raw`\lfloor n/2\rfloor`],
    [raw`\left\langle x\right\rangle y`, raw`\langle x\rangle y`],
    [raw`{{{\left\Vert r_{ij}\right\Vert }_2}^2}`, raw`{{{\Vert r_{ij}\Vert}_2}^2}`],
    [raw`\left|O\right|+\left|x\right|`, raw`|O|+|x|`],
    [raw`\left(\begin{matrix}a & b \\ c & d\end{matrix}\right)`, raw`\begin{pmatrix}a & b \\ c & d\end{pmatrix}`],
    [raw`\left\{\begin{matrix}a \\ b\end{matrix}\right\}`, raw`\begin{Bmatrix}a \\ b\end{Bmatrix}`],
    [raw`\left|\begin{matrix}a & b \\ c & d\end{matrix}\right|`, raw`\begin{vmatrix}a & b \\ c & d\end{vmatrix}`],
    [raw`\left\Vert \begin{matrix}a \\ b\end{matrix}\right\Vert `, raw`\begin{Vmatrix}a \\ b\end{Vmatrix}`],
    [raw`{\left(\begin{matrix}a \\ b\end{matrix}\right)}^T`, raw`{\begin{pmatrix}a \\ b\end{pmatrix}}^T`],
    [
      raw`\left(\left(\begin{matrix}a \\ b\end{matrix}\right),\left(\begin{matrix}c \\ d\end{matrix}\right)\right)`,
      raw`\left(\begin{pmatrix}a \\ b\end{pmatrix},\begin{pmatrix}c \\ d\end{pmatrix}\right)`,
    ],
  ];
  for (const [source, expected] of cases) {
    const first = normalizeLatex(source);
    assert.equal(first.text, expected, source);
    const second = normalizeLatex(first.text);
    assert.equal(second.provenance.status, 'unchanged', source);
    assert.deepEqual(second.provenance.changes, {}, source);
  }

  for (const unchanged of [
    raw`\left(\frac{a}{b}\right)`,
    raw`\left(\sqrt{x}\right)`,
    raw`\left(\sum_{i=1}^n x_i\right)`,
    raw`\left(∯_S f\right)`,
    raw`\left(\overline{X}-\mu\right)`,
    raw`\left(\widehat{\theta}_1,\widehat{\theta}_2\right)`,
    raw`\left\{\begin{matrix}x \\ y\end{matrix}\right.`,
    raw`\left.x\right|`,
    raw`\left(x\middle|y\right)`,
    raw`\left]a,b\right[`,
    raw`\left|x\right)`,
    raw`\left|-x\right|`,
    raw`\left|+x\right|`,
    raw`\left|\pm x\right|`,
    raw`\left|x+\right|`,
    raw`\left|a-|b|\right|`,
    raw`|\left|x\right|`,
    raw`\left|x\right||`,
    raw`\left|\right|`,
    raw`\left(\begin{matrix}a \\ b\end{matrix}\right)^T`,
    raw`\left(x`,
    raw`x\right)`,
    raw`\backslash{}left(x\backslash{}right)`,
    raw`\overline{A}\overline{C}`,
  ]) {
    const result = normalizeLatex(unchanged);
    assert.equal(result.text, unchanged, unchanged);
    assert.equal(result.provenance.status, 'unchanged', unchanged);
  }
});

test('LaTeX cleanup merges exact mu spacing, resolves U+2061 functions, unwraps pure numeric text, and guards diagnostics', () => {
  const cases = [
    [raw`\mspace{6mu}\mspace{6mu}`, raw`\mspace{12mu}`],
    [raw`a\mspace{6mu}\mspace{6mu}\mspace{6mu}b`, raw`a\quad b`],
    [raw`a\mspace{6mu}\mspace{6mu}\mspace{6mu}+1`, raw`a\quad+1`],
    [raw`a` + raw`\mspace{6mu}`.repeat(6) + 'b', raw`a\qquad b`],
    [raw`0` + raw`\mspace{6mu}`.repeat(14) + 'z<0', raw`0\mspace{84mu}z<0`],
    [raw`\mathrm{max}` + '\u2061(0,x)', raw`\max(0,x)`],
    [raw`\mathrm{m}\mathrm{a}\mathrm{x}` + '\u2061x', raw`\max x`],
    [raw`)=0,\mathrm{Var}` + '\u2061(', raw`)=0,\operatorname{Var}(`],
    [raw`\mathrm{f}` + '\u2061(x)+g\u2061(y)', raw`\mathrm{f}(x)+g(y)`],
    [raw`a_{\text{11}}+a_{\text{1}}+0\text{.6673}+5\text{000}+I_m\text{.}+\text{4.6.4}`, raw`a_{11}+a_1+0.6673+5000+I_m.+4.6.4`],
    [raw`\text{第}\text{1}\text{次}+x^{2}\text{.5}+\text{10}^{-12}+a_\text{11}+\text{.}^2+\text{0}^2`, raw`\text{第1次}+x^{2}.5+{10}^{-12}+a_{11}+{.}^2+0^2`],
    [raw`\text{[U+F0000]}\text{中文}+\text{[symbol]}\text{后}`, raw`\text{[U+F0000]}\text{中文}+\text{[symbol]}\text{后}`],
  ];
  for (const [source, expected] of cases) {
    const first = normalizeLatex(source);
    assert.equal(first.text, expected, source);
    const second = normalizeLatex(first.text);
    assert.equal(second.provenance.status, 'unchanged', source);
    assert.deepEqual(second.provenance.changes, {}, source);
  }

  for (const unchanged of [
    raw`\mspace{6mu}`,
    raw`\mspace{6mu}\mspace{6mu}^2`,
    raw`\mathrm{sin}`,
    raw`a_{\text{ij}}+\text{和}+\text{ 11}+\text{0,}+\text{...}`,
    raw`x\text{[MTEF\ trailing\ data]}`,
    raw`\text{[MTEF\ extra\ template\ slots]}`,
    raw`\text{[OMML missing den]}`,
    raw`\text{[U+F0000]}\text{中文}`,
  ]) {
    const result = normalizeLatex(unchanged);
    assert.equal(result.text, unchanged, unchanged);
    assert.equal(result.provenance.status, 'unchanged', unchanged);
  }
});

test('OMML scopes upright style to letters, resolves U+2061, normalizes fullwidth math operators, and unwraps numeric normal runs', async () => {
  const upright = (text, extra = '') => element('r', properties('r', value('sty', 'p') + extra) + element('t', text));
  const logic = await convertOmml(wrap(upright('：') + upright('F=BC+') + element('acc', properties('acc', value('chr', '\u0305')) + slot('e', 'A'))));
  assert.equal(logic.text, raw`：\mathrm{F}=\mathrm{BC}+\overline{A}`);

  const arrayAndGreek = await convertOmml(wrap(
    upright('A[1,…,') + run('n') + upright(']') + run('+') + upright('Ω(') + run('n/3)') + upright('{') + run('x') + upright('}') + upright('此时'),
  ));
  assert.equal(arrayAndGreek.text, raw`\mathrm{A}[1,\ldots,n]+\mathrm{\Omega}(n/3)\{x\}\text{此时}`);

  const functions = await convertOmml(wrap(
    upright('max') + upright('\u2061') + upright('(0,') + upright('c') + upright(')') + run('+') + upright(')=0,Var\u2061(') + run('X)'),
  ));
  assert.equal(functions.text, raw`\max(0,\mathrm{c})+)=0,\operatorname{Var}(X)`);

  const numericNormal = await convertOmml(wrap(
    element('sSub', slot('e', 'a') + element('sub', upright('11', '<m:nor/>')))
    + run('+0') + upright('.6673', '<m:nor/>') + run('+5') + upright('000', '<m:nor/>')
    + run('+') + upright('第', '<m:nor/>') + upright('1', '<m:nor/>') + upright('次', '<m:nor/>')
    + run('+') + upright('甲＝乙', '<m:nor/>'),
  ));
  assert.equal(numericNormal.text, raw`a_{11}+0.6673+5000+\text{第1次}+\text{甲＝乙}`);

  const fullwidth = await convertOmml(wrap(run('a＋b－c＝d＜e＞f，g：h')));
  assert.equal(fullwidth.text, raw`a+b-c=d<e>f，g：h`);
});

test('OMML handles ctrlPr/m:rPr, lowercase nobar, oMathPara comment ranges, double overline, double-arrow groupChr, and zeroWid negation slash', async () => {
  const ctrl = '<m:ctrlPr><m:rPr/><w:rPr><w:rFonts w:ascii="Cambria Math"/></w:rPr></m:ctrlPr>';
  const binom = await convertOmml(wrap(
    element('f', properties('f', value('type', 'nobar') + ctrl) + slot('num', 'n') + slot('den', '3')),
  ));
  assert.deepEqual(binom.diagnostics, []);
  assert.equal(binom.text, raw`\genfrac{}{}{0pt}{}{n}{3}`);

  const commented = await convertOmml(`<m:oMathPara xmlns:m="${M}" xmlns:w="${W}">`
    + '<w:commentRangeStart w:id="1"/>' + element('oMath', run('x')) + '<w:commentRangeEnd w:id="1"/></m:oMathPara>');
  assert.deepEqual(commented.diagnostics, []);
  assert.equal(commented.text, 'x');

  const doubleOver = await convertOmml(wrap(element('acc', properties('acc', value('chr', '\u033f')) + slot('e', 'A'))));
  assert.deepEqual(doubleOver.diagnostics, []);
  assert.equal(doubleOver.text, raw`\overline{\overline{A}}`);

  const groupArrow = await convertOmml(wrap(
    element('groupChr', properties('groupChr', value('chr', '⇒')) + slot('e', 'x=2y')),
  ));
  assert.deepEqual(groupArrow.diagnostics, []);
  assert.equal(groupArrow.text, raw`\underset{\Rightarrow}{x=2y}`);

  const negated = await convertOmml(wrap(
    run('AD') + element('phant', properties('phant', value('zeroWid', '1')) + slot('e', '⧸')) + run('⊂'),
  ));
  assert.deepEqual(negated.diagnostics, []);
  assert.equal(negated.text, raw`AD\not \subset`);

  const badPhant = await convertOmml(wrap(
    element('phant', properties('phant', value('zeroWid', '1')) + slot('e', 'x')) + run('⊂'),
  ));
  assert.equal(badPhant.diagnostics.length, 1);
  assert.equal(badPhant.diagnostics[0].message, 'unsupported phantom dimensions');
});

