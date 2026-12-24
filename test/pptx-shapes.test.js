import assert from 'node:assert/strict';
import test from 'node:test';
import { projectTable } from '../dist/grid.js';
import { slideView } from '../dist/pptx/pptx-serializer.js';
import { compactScripts } from '../dist/office/office-scripts.js';
import { isObjectMarker, PptxCompatibility } from '../dist/pptx/pptx-compat.js';
import { shapeTree } from '../dist/pptx/pptx-geometry.js';
import { detectShapeGrid } from '../dist/pptx/pptx-shape-grid.js';
import { fillPptxTableCells } from '../dist/pptx/pptx-table-fill.js';
import { nativeTable, tableCell, tableRecord } from '../dist/pptx/pptx-tables.js';
import { furnitureEvidence, paragraphFormulaColumn, shapeParagraphs } from '../dist/pptx/pptx-text.js';
import { DrawingTextStyles } from '../dist/pptx/pptx-text-styles.js';
import { pptxProvenance } from '../dist/pptx/pptx-types.js';
import { A, A14, M, MC, P, R, descendants } from '../dist/pptx/pptx-xml.js';
import { readXmlTree, XmlBudget } from '../dist/word/word-xml.js';

const SLIDE = 'ppt/slides/slide7.xml';
const fail = message => { throw new Error(message); };

test('dense superscripts and subscripts compact only with an exact character mapping', () => {
  const text = 'A<sub>1</sub>∩A<sub>2</sub>∩A<sub>n </sub>=X<sup>2</sup>';
  assert.equal(compactScripts(text), 'A₁∩A₂∩Aₙ =X²');
  assert.equal(compactScripts('µ<sub>1</sub>, µ<sub>2</sub>'), 'µ₁, µ₂');
  assert.equal(compactScripts('(x−y)<sup>T</sup>V<sup>−1</sup>'), '(x−y)ᵀV⁻¹');
  for (const value of ['H<sub>2</sub>O', text + 'A<sub>Q</sub>', '<sup>3</sup>' + text, text + 'X<sup>k+2</sup>']) {
    assert.equal(compactScripts(value), value);
  }
  const cell = tableCell(0, 0, text, 1, 1);
  assert.ok(projectTable({ num_rows: 1, num_cols: 1, table_cells: [cell] }).lines.join().includes('A₁∩A₂∩Aₙ =X²'));
  assert.equal(cell.text, text);
});

test('code in one text frame keeps indentation and literal comparison marks, with independent line sources', () => {
  const code = ['int main() {', '\tint item = 20;', '\twhile (item < 3) {', '\t\titem++;', '\t}', '}'];
  const source = code.map((text, i) => ({
    text, prov: [pptxProvenance(7)], label: 'paragraph', content_layer: 'body', self_ref: 't' + i,
    sourceObject: SLIDE + '#shape-2/paragraph-' + (i + 1), ...(i > 3 && { accentColors: ['#346682'] }),
  }));
  const view = (rows, width = 200) => [...slideView({ page_no: 7 }, rows, new Set(), width)].slice(1);
  const result = view(source);
  assert.deepEqual(result.map(e => e.block.blockId), source.map(e => e.self_ref));
  assert.equal(result.map(e => e.text).join('\n'), '```text\n' + code.join('\n').replaceAll('\t','    ') + '\n```');
  assert.ok(!view(source, 16).some(e => e.text.includes('```')));
  const title = { ...source[0], text: '程序示例(example)的标题', self_ref: 'heading' };
  const captioned = view([title, ...source]);
  assert.equal(captioned[0].text, title.text);
  assert.equal(captioned[1].text, '```text\nint main() {');
  assert.equal(view([{ ...title, text: '// sample' }, ...source])[0].text, '```text\n// sample');
  for (const invalid of [{ text: '```' }, { highlights: [{}] }, { readingText: '$x$' }, { label: 'list_item' }]) {
    const altered = source.map((row,i) => i === 2 ? { ...row, ...invalid } : row);
    assert.ok(!view(altered).some(e => e.text.startsWith('```text')));
  }
});

function xml(tag, body, extras = '') {
  return `<p:${tag} xmlns:p="${P}" xmlns:a="${A}" xmlns:r="${R}" xmlns:mc="${MC}" xmlns:d="${A14}" xmlns:m="${M}" ${extras}>${body}</p:${tag}>`;
}

async function parse(source) {
  async function* bytes() { yield Buffer.from(source); }
  return readXmlTree(bytes(), new XmlBudget({ corrupt: fail, tooLarge: fail }, 100_000, 100, 100_000));
}

const transform = (tag, [x, y, w, h], extra = '', inner = '') =>
  `<${tag} ${extra}><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/>${inner}</${tag}>`;
const textbox = (id, paragraphs, xfrm = '', placeholder = '', list = '') => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Box"/>
  <p:cNvSpPr/><p:nvPr>${placeholder}</p:nvPr></p:nvSpPr><p:spPr>${xfrm}</p:spPr><p:txBody><a:lstStyle>${list}</a:lstStyle>${paragraphs}</p:txBody></p:sp>`;
const paragraph = (text, properties = '') => `<a:p>${properties}<a:r><a:t>${text}</a:t></a:r></a:p>`;
const drawingRun = (text, baseline, style = '') => `<a:r>${baseline === undefined ? ''
  : `<a:rPr baseline="${baseline}" ${style}/>`}<a:t>${text}</a:t></a:r>`;
const mathRun = text => `<m:r><m:t>${text}</m:t></m:r>`;
const drawingMath = body => `<d:m><m:oMath>${body}</m:oMath></d:m>`;
const slide = body => parse(xml('sld', `<p:cSld><p:spTree>${body}</p:spTree></p:cSld>`));
const group = (shapes, extra = '') => `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="8"/></p:nvGrpSpPr><p:grpSpPr>${transform('a:xfrm', [1000, 2000, 800000, 400000], extra,
  '<a:chOff x="0" y="0"/><a:chExt cx="400000" cy="200000"/>')}</p:grpSpPr>${shapes}</p:grpSp>`;

test('model previews require a matching alternate branch and refer to its embedded relation', async () => {
  const ns = 'http://schemas.microsoft.com/office/drawing/2017/model3d';
  const frame = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="15"/></p:nvGraphicFramePr>
    <a:graphic><a:graphicData uri="${ns}"><m3:model3d r:embed="m"/></a:graphicData></a:graphic></p:graphicFrame>`;
  for (const [index, expected] of [[15, 'm'], [27, undefined]]) {
    const root = await slide(`<mc:AlternateContent><mc:Choice xmlns:m3="${ns}" Requires="m3">${frame}</mc:Choice>
      <mc:Fallback><p:pic><p:nvPicPr><p:cNvPr id="${index}" name="3D Model 2"/></p:nvPicPr></p:pic></mc:Fallback></mc:AlternateContent>`);
    const compatibility = new PptxCompatibility();
    await compatibility.normalize(root, SLIDE, 7);
    assert.equal(compatibility.modelPreview([...descendants(root, P, 'pic')][0]), expected);
  }
});

test('PPTX OMML retains row evidence for a whole single-column formula', async () => {
  const matrix = rows => `<m:m>${rows.map(row => `<m:mr>${row.map(value => `<m:e>${mathRun(value)}</m:e>`).join('')}</m:mr>`).join('')}</m:m>`;
  const column = matrix([['1,02'], ['a+b']]);
  const paragraphs = [column, matrix([['1', '2'], ['3', '4']]), `<m:d><m:e>${column}</m:e></m:d>`]
    .map(source => `<a:p>${drawingMath(source)}</a:p>`).join('')
    + `<a:p>${drawingRun('label', 0)}${drawingMath(column)}</a:p>`;
  const root = await slide(textbox(2, paragraphs));
  await new PptxCompatibility().normalize(root, SLIDE, 2);
  const [shape] = shapeTree(root);
  const result = shapeParagraphs(shape.element, new DrawingTextStyles(SLIDE));
  assert.deepEqual(result.map(({ element }) => paragraphFormulaColumn(element)), [['1,02', 'a+b'], undefined, undefined, undefined]);
  assert.match(result[0].text, /begin\{matrix\}/u);
});

function legacyOverlayFixture({ incomplete = false } = {}) {
  const cells = Array.from({ length: 12 }, (_, index) => tableCell(Math.floor(index / 4), index % 4, '', 1, 1,
    { sourceObject: `native-${index}` }));
  const table = tableRecord(1, [0, 0, 400, 300], 3, 4, cells, 'table',
    { columnWidths: [100, 100, 100, 100], rowHeights: [60, 140, 100], geometryTrusted: true });
  const texts = [];
  function add(text, column, top, bottom, formulaColumnRows) {
    const left = column * 100 + 25;
    const item = { self_ref: `#/texts/${texts.length}`, label: 'paragraph', content_layer: 'body', text,
      prov: [pptxProvenance(1, [left, top, left + 50, bottom])], formulaColumnRows };
    texts.push(item);
    return item;
  }
  for (let column = 0; column < 4; column++) {
    add(`Header ${column}`, column, 5, 15);
    add(`$H_${column}$`, column, 20, 30);
    const rows = incomplete && column === 3 ? ['1'] : ['1', '\\text{009,}'];
    add('$\\begin{matrix}' + rows.join(' \\\\ ') + '\\end{matrix}$', column, 66, 112, rows);
    add('$\\begin{matrix}3 \\\\ 4\\end{matrix}$', column, 120, 166, ['3', '4']);
    add('$5$', column, 174, 188);
    if (column === 3) add('$T=9$', column, 248, 258);
    else for (const center of [220, 242, 264, 286]) add(`$S_{${center}}$`, column, center - 5, center + 5);
  }
  return { table, texts };
}

test('legacy overlay tables retain positional row spans and formula source cells', () => {
  const { table, texts } = legacyOverlayFixture();
  const measured = fillPptxTableCells({ tables: [table], texts }, new Map([[texts[2], '#/pictures/0']]), true);
  assert.equal(new Set(measured.sources).size, texts.length);
  assert.equal(table.formulaOverlaySources, undefined);
  assert.equal(table.data.num_rows, 10);
  assert.equal(table.geometryTrusted, false);
  assert.deepEqual(table.reconstruction.nativeRows, [{ height: 60, projectedRows: 1 }, { height: 140, projectedRows: 5 }, { height: 100, projectedRows: 4 }]);
  const cell = (row, col) => table.data.table_cells.find(value => value.start_row_offset_idx === row && value.start_col_offset_idx === col);
  assert.deepEqual(cell(0, 0).textSources, ['#/texts/0', '#/texts/1']);
  assert.equal(cell(0, 0).text, 'Header 0\n$H_0$');
  assert.equal(cell(2, 0).text, '$\\text{009,}$');
  assert.equal(cell(2, 0).formulaRow, 2);
  assert.equal(cell(2, 0).formulaSource, '#/texts/2');
  assert.equal(cell(2, 0).sourceObject, 'native-4');
  assert.equal(cell(6, 3).row_span, 4);
  assert.deepEqual(table.formulaPreviews, [{ row: 1, column: 0, picture: '#/pictures/0' }]);
  assert.match(projectTable(table).lines[6], /r7c4:r10c4="\$T=9\$"/u);
});

test('legacy overlay row inference retains the original grid on conflicting matrix evidence', () => {
  const { table, texts } = legacyOverlayFixture({ incomplete: true });
  fillPptxTableCells({ tables: [table], texts }, undefined, true);
  assert.equal(table.reconstruction, undefined);
  assert.equal(table.data.num_rows, 3);
  assert.ok(table.formulaOverlaySources.includes('#/texts/2'));
});

test('PPTX compatibility chooses namespace URIs and audits symbol scalars before projecting OMML', async () => {
  const properties = '<a:pPr><a:defRPr><a:sym typeface="Symbol"/></a:defRPr></a:pPr>';
  const math = '<d:m><m:oMath><m:f><m:num><m:r><m:t>1</m:t></m:r></m:num><m:den><m:r><m:t>x</m:t></m:r></m:den></m:f></m:oMath></d:m>';
  const first = textbox(2, '<a:p>' + properties + '<a:r><a:rPr><a:latin typeface="Arial"/></a:rPr><a:t>😀A&#xF0AE;B</a:t></a:r>' + math + '</a:p>');
  const unknown = textbox(3, paragraph('前😀&#xE076;后'));
  const root = await slide(`<mc:AlternateContent><mc:Choice Requires="d" xmlns:d="urn:unsupported">${textbox(9, paragraph('ignored'))}</mc:Choice>
  <mc:Choice Requires="d m">${first}</mc:Choice><mc:Fallback>${textbox(5, paragraph('fallback'))}</mc:Fallback></mc:AlternateContent>${unknown}`);
  const compatibility = new PptxCompatibility();
  await compatibility.normalize(root, SLIDE, 2);
  const styles = new DrawingTextStyles(SLIDE);
  assert.deepEqual(shapeTree(root).map(shape => shapeParagraphs(shape.element, styles)[0]?.text), ['😀A→B $\\frac{1}{x}$', '前😀[unknown symbol]后']);
  assert.deepEqual([compatibility.alternateCount, compatibility.mathCount, compatibility.mathPartial], [1, 1, 0]);
  assert.deepEqual(compatibility.audit.alerts.map(({ code, slide, sourceIds }) => [code, slide, sourceIds]), [
    ['SYMBOL_PUA_DECODED', 2, [`${SLIDE}:text:0`]], ['SYMBOL_PUA_UNMAPPED', 2, [`${SLIDE}:text:3`]],
  ]);
  assert.equal(compatibility.audit.mappings[0].scalarIndex, 2);
  assert.match(compatibility.audit.mappings[0].mapSha256, /^[a-f0-9]{64}$/);
  assert.equal(compatibility.audit.unmapped[0].scalarIndex, 2);
});

test('PPTX projects intact OMML using Word and DrawingML font declarations and records original evidence', async () => {
  const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const wordRun = `<m:r xmlns:q="${word}"><q:rPr><q:rFonts q:ascii="Arial" q:hAnsi="Symbol"/></q:rPr><m:t>A&#xF0AE;</m:t></m:r>`;
  const drawingRun = '<m:r><a:rPr lang="en-US"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill>'
    + '<a:latin typeface="Arial"/><a:sym typeface="Symbol"/></a:rPr><m:t>B&#xF0AE;</m:t></m:r>';
  const unknown = '<future:future xmlns:future="urn:future"><m:r><m:t>&#xE076;x&#xE076;</m:t></m:r></future:future>';
  const wrongAttribute = `<m:r xmlns:q="${word}" xmlns:future="urn:future"><q:rPr><q:rFonts future:hAnsi="Symbol"/></q:rPr><m:t>&#xF0AE;</m:t></m:r>`;
  const root = await slide(textbox(2, [wordRun, drawingRun, unknown, wrongAttribute].map(run => '<a:p>' + drawingMath(run) + '</a:p>').join('')));
  const source = [...descendants(root, M, 't')];
  const compatibility = new PptxCompatibility();
  await compatibility.normalize(root, SLIDE, 7);
  const [shape] = shapeTree(root);
  const output = shapeParagraphs(shape.element, new DrawingTextStyles(SLIDE)).map(({ text }) => text);
  assert.deepEqual(output.slice(0, 2), ['$A\\to$', '$B\\to$']);
  assert.match(output[2], /\[unreadable part\].*\[unknown symbol\].*x.*\[unknown symbol\]/);
  assert.match(output[3], /\[unknown font\].*\[unknown symbol\]/);
  assert.deepEqual(source.map(node => node.text), ['A\uF0AE', 'B\uF0AE', '\uE076x\uE076', '\uF0AE']);
  assert.deepEqual([compatibility.mathCount, compatibility.mathPartial], [4, 2]);

  const audit = compatibility.orderedAudit([SLIDE]);
  assert.deepEqual(audit.mappings.map(({ sourceId, sourceCodepoint, path, scalarIndex, decoded }) =>
    [sourceId, sourceCodepoint, path, scalarIndex, decoded]), [0, 1].map(index => [`${SLIDE}:math:${index}`, 'U+F0AE', [0, 1], 1, '→']));
  assert.deepEqual(audit.mappings[0].fontResolution, { status: 'resolved', slot: 'hAnsi', name: 'Symbol' });
  assert.deepEqual(audit.mappings[1].fontResolution.fontSource,
    { part: SLIDE, scope: 'run', property: 'rPr', slot: 'sym', declaredTypeface: 'Symbol', themePart: undefined });
  assert.ok(audit.mappings.every(entry => /^[a-f0-9]{64}$/.test(entry.mapSha256)));
  assert.deepEqual(audit.unmapped.map(({ sourceId, sourceCodepoint, path, scalarIndex, marker }) =>
    [sourceId, sourceCodepoint, path, scalarIndex, marker]), [
    [`${SLIDE}:math:2`, 'U+E076', [0, 0, 0], 0, '[U+E076]'], [`${SLIDE}:math:2`, 'U+E076', [0, 0, 0], 2, '[U+E076]'],
    [`${SLIDE}:math:3`, 'U+F0AE', [0, 1], 0, '[U+F0AE]'],
  ]);
  assert.deepEqual(audit.alerts.filter(entry => entry.code.startsWith('SYMBOL')).map(({ code, characterCount }) => [code, characterCount]),
    [['SYMBOL_PUA_DECODED', 2], ['SYMBOL_PUA_UNMAPPED', 3]]);
  assert.match(audit.mathDiagnostics[0].diagnostics[0].sourceXml, /xmlns:future="urn:future"/);
});

test('PPTX DrawingML baselines preserve typography and source boundaries', async () => {
  const x = drawingMath(mathRun('x')), sub = drawingRun('1', '-25000'), sup = drawingRun('2', '+30.0%');
  const scripted = drawingMath(`<m:sSub><m:e>${mathRun('x')}</m:e><m:sub>${mathRun('i')}</m:sub></m:sSub>`);
  const paragraphs = [
    drawingMath(mathRun('𝝕')) + sub + drawingRun(':', 0),
    x + sub + drawingRun('2', '-25%', 'b="1"') + sup + drawingRun('3'),
    x + drawingRun('1') + sup,
    x + drawingRun(' 1', -25000),
    x + '<a:br/>' + sub,
    x + sub + '<a:fld type="slidenum"><a:rPr baseline="-25000"/><a:t>5</a:t></a:fld>' + sub,
    drawingRun('$x$') + sub,
    drawingMath('') + sub,
    scripted + sub,
    x + drawingRun(String.raw`{a}\b^$&lt;sup&gt;&amp;µ`, -25000),
    drawingRun('H') + drawingRun('2', -25000) + drawingRun('O'),
    '<a:pPr><a:defRPr baseline="30000"/></a:pPr>' + x + drawingRun('b', 0) + drawingRun('c'),
    x + drawingRun('，  ', -25000) + drawingRun('结果'),
    drawingRun('&lt;su') + drawingRun('b&gt;literal&lt;/sub&gt; 1 &lt; 2'),
    drawingRun('a&#xA;b', 30000),
  ];
  const root = await slide(textbox(3, paragraphs.map(contents => `<a:p>${contents}</a:p>`).join('')));
  const compatibility = new PptxCompatibility();
  await compatibility.normalize(root, SLIDE, 13);
  const [shape] = shapeTree(root);
  assert.deepEqual(shapeParagraphs(shape.element, new DrawingTextStyles(SLIDE)).map(({ text }) => text), [
    '$\\boldsymbol{\\varpi}$<sub>1</sub>:', '$x$<sub>12</sub><sup>2</sup>3', '$x$1<sup>2</sup>',
    '$x$<sub> 1</sub>', '$x$\n<sub>1</sub>', '$x$<sub>1</sub><sub>5</sub><sub>1</sub>',
    '$x$<sub>1</sub>', '[equation unavailable: source empty]<sub>1</sub>', '$x_i$<sub>1</sub>',
    String.raw`$x$<sub>{a}\b^$&lt;sup&gt;&amp;µ</sub>`, 'H<sub>2</sub>O', '$x$b<sup>c</sup>',
    '$x$<sub>，  </sub>结果', '&lt;sub&gt;literal&lt;/sub&gt; 1 < 2', '<sup>a</sup>\n<sup>b</sup>',
  ]);
  assert.equal(compatibility.audit.alerts[0].code, 'MATH_SOURCE_EMPTY');
});

test('a blank math spacer and a genuinely empty object are distinct', async () => {
  const root = await slide(textbox(3, [
    paragraph('Before'),
    '<a:p>' + drawingRun('    ') + drawingMath('<m:r><a:rPr lang="en-US"/><m:t>&#160;</m:t></m:r>') + '</a:p>',
    '<a:p>' + drawingRun('Prefix') + drawingMath('<m:r><a:rPr lang="en-US"/><m:t>&#160;</m:t></m:r>') + drawingRun('Suffix') + '</a:p>',
    '<a:p>' + drawingMath('') + '</a:p>',
    paragraph('After'),
  ].join('')));
  const compatibility = new PptxCompatibility();
  await compatibility.normalize(root, SLIDE, 1);
  const [shape] = shapeTree(root);
  assert.deepEqual(shapeParagraphs(shape.element, new DrawingTextStyles(SLIDE)).map(row => row.text),
    ['Before', 'Prefix Suffix', '[equation unavailable: source empty]', 'After']);
  assert.equal(compatibility.audit.alerts.length, 1);
  assert.equal(compatibility.audit.alerts[0].code, 'MATH_SOURCE_EMPTY');
});

test('aligned headings and multiple rows can expose a wide math gap while ordinary spaces stay in the formula', async () => {
  const wide = ' '.repeat(24);
  const root = await slide(textbox(3, [
    paragraph('Proof:' + wide + 'Reason:'),
    paragraph('First' + wide + 'Given'),
    '<a:p>' + drawingMath(mathRun('P' + '\u00a0'.repeat(18) + 'R')) + '</a:p>',
    paragraph('Stop'),
    paragraph('Lone:' + wide + 'Heading:'),
    paragraph('One' + wide + 'Row'),
  ].join('')));
  await new PptxCompatibility().normalize(root, SLIDE, 1);
  const [shape] = shapeTree(root);
  const rows = shapeParagraphs(shape.element, new DrawingTextStyles(SLIDE));
  assert.deepEqual(rows.map(row => row.alignedColumns), [
    { cells: ['Proof', 'Reason'], heading: true }, { cells: ['First', 'Given'] }, { cells: ['$P$', '$R$'] },
    undefined, undefined, undefined,
  ]);
  assert.match(rows[2].text, /\\quad/u);
});

const preview = (id, relId) => `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Preview" descr="Formula preview"/></p:nvPicPr>
  <p:blipFill><a:blip r:embed="${relId}"/></p:blipFill><p:spPr>${transform('a:xfrm', [10, 10, 20, 20])}</p:spPr></p:pic>`;
const ole = (id, program, inner = '') => `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Equation"/></p:nvGraphicFramePr>
  ${transform('p:xfrm', [100, 300, 100, 200])}<a:graphic><a:graphicData><p:oleObj progId="${program}">${inner}</p:oleObj></a:graphicData></a:graphic></p:graphicFrame>`;

test('PPTX OLE previews use frame identity and mapped group bounds and preserve selected marker positions', async () => {
  const root = await slide(`<mc:AlternateContent><mc:Choice Requires="d">${group(ole(4, 'Equation.DSMT4'))}</mc:Choice>
  <mc:Fallback>${preview(5, 'available')}${ole(6, 'Equation.DSMT4')}</mc:Fallback></mc:AlternateContent>
  ${ole(7, 'Equation.DSMT4', preview(9, 'unavailable'))}`);
  const compatibility = new PptxCompatibility();
  await compatibility.normalize(root, SLIDE, 1, async id => id === 'available');
  const shapes = shapeTree(root);
  assert.deepEqual(shapes.map(node => [node.shapeId, node.element.local, node.box]), [
    [4, 'pic', [1200, 2600, 1400, 3000]], [7, 'sp', [100, 300, 200, 500]],
  ]);
  assert.equal(isObjectMarker(shapes[1].element), true);
  assert.equal(shapeParagraphs(shapes[1].element, new DrawingTextStyles(SLIDE))[0].text, '[equation object not decoded]');
  assert.deepEqual(compatibility.audit.oleObjects.map(({ sourceId, disposition }) => [sourceId, disposition]), [
    [`${SLIDE}:oleObject:0`, 'fallback-picture'], [`${SLIDE}:oleObject:2`, 'text-marker'],
  ]);
  assert.equal(compatibility.audit.alerts[0].objectCount, 1);
});

for (const available of [true, false]) test(`PPTX empty Office Math gives ${available ? 'a verified image fill' : 'a located empty-source marker'}`, async () => {
  const choice = textbox(4, '<a:p><d:m><m:oMath/></d:m></a:p>');
  const fallback = '<p:sp><p:nvSpPr><p:cNvPr id="4"/></p:nvSpPr><p:spPr>'
    + transform('a:xfrm', [10, 20, 30, 40]) + '<a:blipFill><a:blip r:embed="formula"/></a:blipFill></p:spPr></p:sp>';
  const root = await slide(`<mc:AlternateContent><mc:Choice Requires="d">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`);
  const compatibility = new PptxCompatibility();
  await compatibility.normalize(root, SLIDE, 3, async id => available && id === 'formula');
  const [shape] = shapeTree(root);
  assert.equal(compatibility.mathCount, 1);
  assert.equal(compatibility.audit.alerts[0].fallback, available ? 'embedded-image' : 'image-part-empty-or-unavailable');
  if (available) assert.deepEqual([shape.shapeId, shape.element.local, shape.box], [4, 'pic', [10, 20, 40, 60]]);
  else assert.equal(shapeParagraphs(shape.element, new DrawingTextStyles(SLIDE))[0].text, '[equation unavailable: source empty]');
});

test('PPTX preserves placeholder dimensions, list hierarchy and inherited slide furniture', async () => {
  const source = await slide(textbox(1, [
    paragraph('start', '<a:pPr><a:buAutoNum startAt="7"/></a:pPr>'),
    paragraph('nested', '<a:pPr lvl="3"/>'), paragraph('continue'), paragraph('body', '<a:pPr><a:buNone/></a:pPr>'),
  ].join(''), '', '<p:ph idx="2"/>') + textbox(2, '<a:p><a:fld type="slidenum"><a:t>9</a:t></a:fld></a:p>', '', '<p:ph idx="5"/>'));
  const layout = await parse(xml('sldLayout', `<p:cSld><p:spTree>${textbox(8, '', '', '<p:ph type="obj" idx="2"/>', '<a:lvl1pPr><a:buAutoNum/></a:lvl1pPr>')}
    ${textbox(9, '', '', '<p:ph type="sldNum" idx="5"/>')}</p:spTree></p:cSld>`));
  const master = await parse(xml('sldMaster', `<p:cSld><p:spTree>${textbox(11, '', transform('a:xfrm', [50, 60, 800, 400]), '<p:ph type="body"/>')}</p:spTree></p:cSld>`));
  const [first, second] = shapeTree(source, [layout, master]);
  assert.deepEqual(first.box, [50, 60, 850, 460]);
  const part = 'ppt/slideLayouts/layout.xml', styles = new DrawingTextStyles(SLIDE, {
    layout: { root: layout, part }, master: { root: master, part: 'ppt/slideMasters/master.xml' },
  });
  assert.deepEqual(shapeParagraphs(first.element, styles).map(({ text, marker, depth }) => [text, marker, depth]), [
    ['start', '7.', 1], ['nested', '-', 2], ['continue', '8.', 1], ['body', undefined, undefined],
  ]);
  assert.deepEqual(furnitureEvidence(second.element, shapeParagraphs(second.element, styles)[0].element, styles),
    { kind: 'placeholder', role: 'slide-number', placeholderType: 'SLIDE_NUMBER', inheritedFrom: part });
});

test('PPTX native table merge, image and uniquely positioned text retain independent source references', async () => {
  const frame = await parse(xml('graphicFrame', `<a:graphic><a:graphicData><a:tbl><a:tblGrid><a:gridCol w="70"/><a:gridCol w="30"/></a:tblGrid>
    <a:tr h="50"><a:tc gridSpan="2"><a:txBody><a:p>${drawingRun('H')}${drawingRun('2', -25000)}${drawingRun('O')}</a:p></a:txBody></a:tc><a:tc hMerge="1"/></a:tr>
    <a:tr h="50"><a:tc><a:tcPr><a:blipFill><a:blip r:embed="image"/></a:blipFill></a:tcPr></a:tc><a:tc/></a:tr>
    </a:tbl></a:graphicData></a:graphic>`));
  const part = 'ppt/media/first.png', source = `${SLIDE}#shape-4/table`;
  const table = nativeTable(frame, 1, [0, 0, 100, 100], source, true, new Map([['image', { part, external: false }]]));
  assert.deepEqual(table.data.table_cells.map(({ text, col_span }) => [text, col_span]), [['H<sub>2</sub>O', 2], ['[image cell]', 1], ['', 1]]);
  const item = (id, text, box) => ({ self_ref: `#/texts/${id}`, content_layer: 'body', label: 'paragraph', text, prov: [pptxProvenance(1, box)] });
  const texts = [item(0, '$x$', [35, 40, 50, 105]), item(1, '$y$', [75, 65, 95, 85]), item(2, '$z$', [75, 65, 95, 85]), item(3, 'inside merge', [80, 12, 90, 18])];
  assert.deepEqual(fillPptxTableCells({ tables: [table], texts }), { filled: 1, sources: ['#/texts/0'] });
  const [, formula, empty] = table.data.table_cells;
  assert.deepEqual([formula.text, formula.sourceObject, formula.formulaSource, formula.associationConfidence, formula.visualOnly],
    ['$x$', `${source}/r2c1`, '#/texts/0', 'geometry-center-unique', false]);
  assert.equal(table.imageCells[0].imageSources[0].part, part);
  assert.equal(empty.text, '');
  const sparse = tableRecord(1, [0, 0, 20000000, 20000000], 100_000, 100_000, [], 'sparse');
  assert.deepEqual(fillPptxTableCells({ tables: [sparse], texts: [item(4, 'located', [410, 610, 450, 650])] }), { filled: 1, sources: ['#/texts/4'] });
  assert.deepEqual(sparse.data.table_cells.map(({ start_row_offset_idx: row, start_col_offset_idx: column }) => [row, column]), [[3, 2]]);
});

test('native highlights follow character ranges without entering stored cell values or CSV', async () => {
  const { exportDelimited } = await import('../dist/grid.js');
  const { tableMarkdown, tableHtml } = await import('../dist/portable-text.js');
  const { scriptText, scriptHtml } = await import('../dist/office/office-scripts.js');
  const { highlighted } = await import('../dist/office/office-highlights.js');
  const mark = (value, color) => `<a:r><a:rPr><a:highlight><a:srgbClr val="${color}"/></a:highlight></a:rPr><a:t>${value}</a:t></a:r>`;
  const body = mark(' 文', 'FFFF00') + mark('字 ', 'ffff00') + drawingRun('and ') + mark('X', '00FFFF');
  const cells = `<a:tc><a:txBody><a:p>${body}</a:p>${paragraph('line two')}</a:txBody></a:tc><a:tc/>`;
  const frame = await parse(xml('graphicFrame', `<a:graphic><a:graphicData><a:tbl><a:tblGrid><a:gridCol w="50"/><a:gridCol w="50"/></a:tblGrid>
    <a:tr h="100">${cells}</a:tr></a:tbl></a:graphicData></a:graphic>`));
  const table = nativeTable(frame, 1, [0, 0, 100, 100], SLIDE + '#shape-4/table', true);
  const [cell] = table.data.table_cells;
  assert.equal(cell.text, '文字 and X\nline two');
  assert.equal(highlighted(cell.text, cell.highlights), '<mark>文字</mark> and <mark data-highlight="cyan">X</mark>\nline two');
  assert.match(projectTable(table).lines[0], /<mark>文字<\/mark>/u);
  assert.equal(exportDelimited(table).bytes.toString().trim(), '"文字 and X\nline two",');
  for (const render of [tableHtml, tableMarkdown]) {
    assert.match(render(table), /<mark style="background-color:#FFFF00">文字<\/mark> and <mark style="background-color:#00FFFF">X<\/mark>/u);
  }
  assert.equal(scriptHtml('&lt;mark data-highlight=&quot;cyan&quot;&gt;X&lt;/mark&gt;'), '<mark style="background-color:#00FFFF">X</mark>');
  assert.equal(scriptText('<mark>X</mark>'), '&lt;mark&gt;X&lt;/mark&gt;');
  assert.doesNotMatch(scriptHtml('&lt;mark onclick=&quot;x&quot;&gt;X&lt;/mark&gt;'), /<mark/u);
});

test('PPTX table previews truncate between complete script tokens in native and filled cells', async () => {
  const contents = drawingRun('tags &lt;sub&gt;') + drawingRun('shift', -25000) + drawingRun('x'.repeat(70));
  const frame = await parse(xml('graphicFrame', `<a:graphic><a:graphicData><a:tbl><a:tblGrid><a:gridCol w="50"/><a:gridCol w="50"/></a:tblGrid>
    <a:tr h="100"><a:tc><a:txBody><a:p>${contents}</a:p></a:txBody></a:tc><a:tc/></a:tr></a:tbl></a:graphicData></a:graphic>`));
  const table = nativeTable(frame, 1, [0, 0, 100, 100], `${SLIDE}#shape-4/table`, true);
  const [native, filled] = table.data.table_cells;
  const source = { self_ref: '#/texts/0', content_layer: 'body', label: 'paragraph', text: native.text,
    prov: [pptxProvenance(1, [55, 5, 95, 95])] };
  assert.deepEqual(fillPptxTableCells({ tables: [table], texts: [source] }), { filled: 1, sources: ['#/texts/0'] });
  assert.deepEqual(filled.readingAtoms, native.readingAtoms);
  assert.deepEqual(native.readingAtoms.map(({ start, end }) => native.text.slice(start, end)), ['&lt;', '&gt;', '<sub>', '</sub>']);

  const path = 'meta/slides/1/tables/1/record.json';
  const { cuts, lines } = projectTable(table, { maxLineChars: path.length + 64, cellPath: () => path });
  assert.equal(cuts, 2);
  assert.deepEqual(lines.map(line => line.split('…')[0]), ['r1c1="tags "', 'r1c2="tags "']);
});

test('PPTX group grid requires verified geometry and does not consume object markers', async () => {
  const boxes = [0, 1, 2, 3].map(i => textbox(10 + i, paragraph(`cell ${i}`), transform('a:xfrm', [i % 2 * 200000, Math.floor(i / 2) * 100000, 200000, 100000]))).join('');
  const source = await slide(group(boxes) + group(boxes, 'rot="5400000"') + group(boxes + ole(9, 'Equation.DSMT4')));
  await new PptxCompatibility().normalize(source, SLIDE, 1);
  const [first, second, third] = shapeTree(source);
  const grid = detectShapeGrid(first);
  assert.deepEqual(grid.box, [1000, 2000, 801000, 402000]);
  assert.deepEqual(grid.cells.map(({ row, column, shapeId }) => [row, column, shapeId]), [[0, 0, 10], [0, 1, 11], [1, 0, 12], [1, 1, 13]]);
  assert.equal(detectShapeGrid(second), null);
  assert.equal(detectShapeGrid(third), null);
});
