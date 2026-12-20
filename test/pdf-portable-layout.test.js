import test from 'node:test';
import assert from 'node:assert/strict';
import { projectNativePdfPage } from '../dist/pdf/pdf-native-projection.js';
import { renderPdfInlineStyles } from '../dist/pdf/pdf-native-inline-styles.js';
import { pdfProjectionPolicy } from '../dist/pdf/pdf-native-policy.js';
import { pdfPortableText } from '../dist/pdf/pdf-portable-text.js';
import { projectPdfLineText } from '../dist/pdf/pdf-native-line-text.js';
import { projectLineForSearch } from '../dist/view/search-projection.js';

const policy = pdfProjectionPolicy({ lineWidth: 64 });
const portable = (format, rows, text) =>
  pdfPortableText(format, 'Page', rows.map(r => r[0]), rows.map(r => r[1]), [{ text, page: 1 }]);

test('a wrapped PDF row retains one cell grid, exact continuation and separate right-hand note in portable views', () => {
  const long = 'repeated words '.repeat(7) + 'last';
  const text = 'Title\n' + long + '\nA | <tag>\nB\ncontinued          NOTE';
  const row = (y, first, last, cells, more = {}) => ({ bbox: [1,y,180,y+30], sourceLineRange: [first, last], cells, ...more });
  const table = [
    row(10, 1, 2, [[[1,0,5]], []], { cellSpans: [[1,2],null] }),
    row(40, 2, 4, [[[2,0,long.length]], [[3,0,9]]]),
    row(70, 4, 6, [[[4,0,1]], [[5,0,9]]], { aside: { span: [5,19,23], box: [185,72,220,93] }}),
  ];
  const rows = [...projectNativePdfPage(text, 1, policy, { mappings: [], unmappedMarkers: [] }, undefined, undefined, false, table)];
  assert.ok(rows.every(([line]) => line.length <= 64));
  assert.equal(rows.filter(([,map]) => map.cells).length, 3);
  assert.ok(rows.some(([line,map]) => line.startsWith('[continued] ') && !map.cells));
  for (const format of ['html','markdown']) {
    const html = portable(format, rows, text);
    assert.equal(html.match(/<tr>/gu)?.length, 3);
    assert.match(html, /colspan="2">Title<\/td>/u);
    assert.ok(html.includes(long));
    assert.ok(html.includes('A | &lt;tag&gt;'));
    assert.ok(html.indexOf('[right of row 3] NOTE') > html.indexOf('</table>'));
    assert.doesNotMatch(html, /\[continued\]|<tag>/u);
  }
});

test('diagram labels rebuild styled HTML only from recorded UTF-16 ranges and keep authored source tags inert', () => {
  const text = 'P <test>\n' + 'abc'.repeat(40), chunks = text.split('\n');
  const input = '[flow] ' + chunks[0] + ' → ' + chunks[1];
  const styles = [{ kind: 'bold', start: 7, end: 15 }];
  const line = renderPdfInlineStyles(input, styles).text;
  const map = { page: 1, sourceLine: 1, origin: 'source', bboxScope: 'source-figure-labels',
    bbox: [0,0,100,50], transformationScope: 'source-line-before-wrap', diagram: { kind: 'flow', gaps: ['arrow'] },
    figureLabels: chunks.map((s,i) => ({ spans: [[i+1,0,s.length]], bbox: [i*30,0,i*30+20,20] })),
    inlineStyles: styles };
  const rows = [...projectPdfLineText(line, policy, false)].map(p => [p.value, {
    ...(p.continued ? { page: 1, origin: 'source', sourceLine: 1 } : map), rules: [...p.rules, 'inline-style-annotation'] }]);
  const result = portable('html', rows, text);
  assert.match(result, /\[flow\] <strong>P &lt;test&gt;<\/strong> → abc/u);
  assert.ok(result.includes('abc'.repeat(40)));
  assert.doesNotMatch(result, /<test>|\[continued\]/u);
  assert.doesNotMatch(portable('html', rows, text.replace('P', 'Q')), /<strong>/u);
});

test('line-wide color is expressed once, while literal labels and PDF continuation text stay searchable', () => {
  const text = 'abc ' + '𝟏'.repeat(51);
  const style = { start: 0, end: text.length, kind: 'red' };
  const colored = renderPdfInlineStyles(text, [style]).text;
  assert.equal(colored, '[red] ' + text);
  assert.equal(projectLineForSearch(colored, 'pdf').variants[0].text, text);
  assert.equal(projectLineForSearch(colored, 'docx').variants[0].text, text);
  assert.equal(projectLineForSearch('\\' + colored, 'docx').variants[0].text, colored);
  assert.equal(projectLineForSearch(colored, 'pptx').variants[0].text, text);
  assert.equal(projectLineForSearch('\\' + colored, 'pptx').variants[0].text, colored);
  assert.equal(renderPdfInlineStyles('[red] label', []).text, '\\[red] label');
  assert.equal(renderPdfInlineStyles('abc', [{ ...style, end: 1 }]).text, '<span style="color:red">a</span>bc');
  const raw = '[continued] literal';
  const parts = [...projectPdfLineText(raw, policy, false)];
  assert.equal(parts[0].value, '\\' + raw);
  assert.equal(projectLineForSearch(parts[0].value, 'pdf').variants[0].text, raw);
  const rows = [[parts[0].value, { page: 1, sourceLine: 1, origin: 'source', rules: parts[0].rules }]];
  assert.ok(portable('html', rows, raw).includes('<pre>[continued] literal'));
});
