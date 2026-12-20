import test from 'node:test';
import assert from 'node:assert/strict';
import { diagramReading } from '../dist/pdf/pdf-native-diagrams.js';
import { blockArrow } from '../dist/pdf/pdfium-engine-shapes.js';
import { columnDiagrams } from '../dist/pdf/pdf-native-column-diagrams.js';
import { PdfFigureValidation } from '../dist/pdf/pdf-native-figure-validation.js';
import { layoutNativePdfPage } from '../dist/pdf/pdf-native-layout.js';
import { projectNativePdfPage } from '../dist/pdf/pdf-native-projection.js';
import { pdfProjectionPolicy } from '../dist/pdf/pdf-native-policy.js';
import { uncoveredVectorRegions } from '../dist/pdf/pdf-native-visual-coverage.js';
import { pdfInlineStyles } from '../dist/pdf/pdf-native-inline-styles.js';
import { pdfScriptRuns } from '../dist/pdf/pdf-native-script-geometry.js';

const glyph = (text, x, y, size = 10) => ({ text, bbox: [x, y, x + size * .45, y + size * .8], fontSize: size,
  horizontalBaseline: 400 - y, generated: false, unicodeMapError: false });
function run(text, x, y, line = 1, start = 0) {
  const glyphs = Array.from(text, (s, i) => glyph(s, x + 5 * i, y));
  return { text, em: 10, baseline: 400 - y, glyphs, bbox: [x, y, glyphs.at(-1).bbox[2], y + 8],
    span: [line, start, start + text.length] };
}
const frame = (l, t, r, b, fill = true) => ({ box: [l,t,r,b], kind: 'rounded', fill, stroke: true });
const edge = (from, to, props) => ({ from, to, ...props });
function plan(lines, frames, links, width = 1200) {
  return diagramReading({ pageSize: { width: 600, height: 400 }, order: lines.map((_, i) => i + 1),
    shapes: { frames, lines: links } }, n => lines[n - 1], width);
}
const texts = items => items.flat().map(row => row.text ?? row);

test('tree branches retain layout groups, independent side labels, source lines and direction', () => {
  const lines = [run('III', 340, 150), run('II', 200, 150), run('I', 65, 150), run('Root', 197, 56), run('Other', 421, 157)];
  const boxes = [frame(145, 40, 265, 80), frame(30, 140, 110, 180), frame(170, 140, 250, 180),
    frame(310, 140, 390, 180), frame(160, 130, 410, 190, false)];
  const edges = [edge([150,80],[105,140]), edge([210,140],[210,80]), edge([260,80],[310,140])];
  const ordered = plan(lines, boxes, edges);
  assert.deepEqual(texts(ordered), ['[branches] Root', '  ├─ I', '  └─ [group] II · III', '[right] Other']);
  assert.deepEqual(ordered[0][2].labels.map(item => item.spans[0][0]), [2, 1]);
  assert.equal(plan(lines, boxes, [...edges, edge([210, 80], [402,212])]), undefined);
  assert.equal(plan(lines, boxes, edges.map((e, i) => i === 1 ? { ...e, dashed: true } : e)), undefined);
  assert.equal(plan(lines, boxes, edges, 12), undefined);
});

test('a filled arrow requires matching arms, shoulder and shaft, and reverse chains follow their tips', () => {
  const contour = [[70,15], [60,25], [60,21], [45,21], [45,9], [60,9], [60,5]];
  const arrow = blockArrow(contour, [45,5,70,25]);
  assert.deepEqual(arrow, { from: [45,15], to: [70,15], blockArrow: true });
  assert.equal(blockArrow(contour.slice(1), [45,5,70,25]), undefined);
  assert.equal(blockArrow([[69,13], ...contour.slice(1)], [45,5,70,25]), undefined);
  const boxes = [frame(0,0,45,30), frame(70,0,115,30)];
  const a = [run('A', 10,10), run('B', 90,10)];
  assert.deepEqual(texts(plan(a, boxes, [arrow])), ['[flow] A → B']);
  assert.deepEqual(texts(plan(a, boxes, [{ ...arrow, from: arrow.to, to: arrow.from }])), ['[flow] B → A']);
  assert.deepEqual(texts(plan(a, boxes, [edge(arrow.from, arrow.to)])), ['[connected] A — B']);
});

test('unboxed repeated labels retain separate levels and refuse a competing edge', () => {
  const labels = [run('A', 198, 40), run('B', 118, 100), run('A', 278, 100), run('B', 218, 160), run('C', 338, 160)];
  const segments = [edge([200,52],[120,98]),edge([200,52],[280,98]),edge([280,114],[220,158]),edge([280,114],[340,158])];
  const result = texts(plan(labels, [], segments));
  assert.deepEqual(result, ['[tree] A', '  ├─ B', '  └─ A', '    ├─ B', '    └─ C']);
  assert.equal(plan(labels, [], [...segments, edge([120,112],[340,158])]), undefined);
});

test('a divided page reconstructs a split line, aligns columns and accounts for every source span', () => {
  const sources = new Map(), locations = new Map(), raw = [];
  function add(s, x, y) {
    const n = raw.push(s), item = run(s, x, y, n);
    sources.set(n, [item]);
    locations.set(n, { contentLayer: 'body', bbox: item.bbox });
  }
  for (let i = 0; i < 4; i++) add(String(i), 310, 50 + i * 16);
  for (let i = 0; i < 4; i++) add('A', 245, 50 + i * 16);
  for (let i = 0; i < 4; i++) add('B', 30, 50 + i * 16);
  raw.push('first last');
  sources.set(13, [run('first', 258, 150, 13), run('last', 60, 150, 13, 6)]);
  locations.set(13, { contentLayer: 'body', bbox: [60,150,283,158] });
  const column = x => Array.from({ length: 30 }, (_, i) => edge([x, 18 + i * 6],[x,21 + i * 6]));
  const input = { order: Array.from(sources.keys()), lines: locations, vectorRegions: [[0,0,120,120],[215,0,360,120]],
    shapes: { lines: column(200) }, pageSize: { width: 400, height: 220 } };
  const ordered = columnDiagrams(input, sources, 100);
  assert.deepEqual(ordered.filter(value => value.column).map(item => item.column), ['left','right']);
  const rows = ordered.flatMap(v => Array.isArray(v) ? v : []);
  assert.deepEqual(rows.map(r => r.text), ['last', '[aligned] A │ 0', '  A │ 1', '  A │ 2', '  A │ 3', 'first']);
  const checked = new PdfFigureValidation(raw);
  for (const row of rows) {
    const block = { sourceLine: row.labels[0].spans[0][0], bbox: row.bbox, bboxScope: 'source-figure-labels',
      transformationScope: 'source-line-before-wrap', figureLabels: row.labels, diagram: row.layout };
    assert.equal(checked.row(block, false).text, row.text);
  }
  assert.deepEqual(checked.finish(), [1,2,3,4,5,6,7,8,13]);
  assert.equal(columnDiagrams({ ...input, shapes: { lines: [...column(200), ...column(220)] } }, sources, 100), undefined);
  assert.equal(columnDiagrams({ ...input, shapes: { lines: column(200).slice(0,12) } }, sources, 100), undefined);
  assert.equal(uncoveredVectorRegions(input.vectorRegions, rows.map(r => ({ diagram: r.layout, figureLabels: r.labels }))), 1);
});

test('literal glyphs and broad page decorations cannot independently trigger typographic changes', () => {
  const glyphs = [glyph('A', 10, 12), glyph('–', 15, 13, 5), glyph('B', 18, 12)];
  glyphs[1].horizontalBaseline = glyphs[0].horizontalBaseline + 4;
  assert.equal(pdfScriptRuns(glyphs).length, 0);
  const url = 'https://example.org';
  assert.ok(!pdfInlineStyles(url, run(url, 0, 30).glyphs, [[12,39,25,40]], 480).some(s => s.kind === 'underline'));
  const lines = ['2', 'Body', 'Title'], page = { width: 600, height: 400, rotation: 0, text: lines.join('\n'),
    shapes: { frames: [], lines: [edge([10,55],[550,55])] } };
  const characters = [[glyph('2', 570, 375, 8)], run('Body', 30, 90).glyphs, Array.from('Title', (s, i) => glyph(s, 50 + 10*i, 20, 22))]
    .flatMap((row, i) => i ? [{ text: '\n', generated: true }, ...row] : row);
  const { layout } = layoutNativePdfPage(page, lines, characters, undefined, 2);
  const reading = Array.from(projectNativePdfPage(page.text, 2, pdfProjectionPolicy({}),
    { mappings: [], unmappedMarkers: [] }, layout));
  assert.deepEqual(reading.map(row => row[0]), ['[page 2]', 'Title', 'Body']);
  assert.equal(reading[0][1].repeatedPage.line, 1);
  assert.equal(layoutNativePdfPage(page, lines, characters, undefined, 3).layout.repeatedPage, undefined);
});
