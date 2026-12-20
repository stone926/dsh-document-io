import test from 'node:test';
import assert from 'node:assert/strict';
import { mathRows } from '../dist/pdf/pdf-native-math-rows.js';
import { PdfFigureValidation } from '../dist/pdf/pdf-native-figure-validation.js';
import { figureRuns } from '../dist/pdf/pdf-native-figure-labels.js';
import { levelRows } from '../dist/pdf/pdf-native-levels.js';
import { diagramReading } from '../dist/pdf/pdf-native-diagrams.js';
import { compoundArrow, parenthesisPair } from '../dist/pdf/pdfium-engine-compound.js';
import { mathFences } from '../dist/pdf/pdf-native-math-fences.js';
import { pdfInlineStyles, renderPdfInlineStyles, validPdfInlineStyles } from '../dist/pdf/pdf-native-inline-styles.js';
import { collectShape } from '../dist/pdf/pdfium-engine-shapes.js';

test('triangle and filled shaft must coincide symmetrically on a common axis', () => {
  const shaft = [[0,1], [42,1], [42,-1], [0,-1]], head = [[40,4],[40,-4],[48,0]];
  assert.deepEqual(compoundArrow(shaft, head), { from: [0,0], to: [48,0], blockArrow: true });
  const rotate = ([x,y]) => [y - x, x + y];
  assert.deepEqual(compoundArrow(shaft.map(rotate), head.map(rotate)).to, [-48,48]);
  assert.equal(compoundArrow([shaft[0], shaft[2], shaft[1], shaft[3]], head), undefined);
  assert.equal(compoundArrow(shaft, head.map(([x,y]) => [x+6,y])), undefined);
  assert.equal(compoundArrow(shaft, [...head.slice(0,2),[48,3]]), undefined);
});

test('filled rules with extra vertices require collinear legs and a complete rectangle', () => {
  const shapes = { frames: [], lines: [] };
  const p = [[0,0], [10,0], [20,0], [20,1], [10,1], [0,1]];
  for (const points of [p, [p[0], [10,.3], ...p.slice(2)], [p[0], [25,0], ...p.slice(2)]]) {
    collectShape(shapes, points, new Set(), [0,0,20,1], true, { fill: true, stroke: false });
  }
  assert.deepEqual(shapes.bars, [[0,0,20,1]]);
});

const contour = left => {
  const vertices = [[.03,0], [.7,.19], [1,.5], [.7,.81], [.03,1], [0,.95], [.5,.78], [.72,.5], [.5,.22], [0,.05]];
  const points = vertices.map(([x,y]) => [left ? 16-6*x : 28+6*x, 20*y]);
  const curves = new Set(points.filter((_,i) => i !== 0 && i !== 5));
  return { points, curves, box: left ? [10,0,16,20] : [28,0,34,20] };
};
const glyph = (text, x) => ({ text, bbox: [x,3,x+8,16], fontName: 'AnyMath', fontSize: 20, horizontalBaseline: 204 });
const space = { text: ' ', generated: true, fontSize: 0, bbox: null };

test('mirrored cubic contours enclose only complete, unique math arguments', () => {
  const left = contour(true), right = contour(false);
  const pair = parenthesisPair(right, left);
  assert.deepEqual(pair, [left.box, right.box]);
  assert.equal(parenthesisPair(left, left), undefined);
  right.curves.clear();
  assert.equal(parenthesisPair(left, right), undefined);
  const argument = glyph('𝒙', 18), glyphs = [glyph('F', 1), space, argument];
  const fences = mathFences([pair], glyphs);
  const input = 'F 𝒙';
  const style = chars => pdfInlineStyles(chars.map(g => g.text).join(''), chars, [], 400, 220, undefined, undefined, fences);
  assert.equal(renderPdfInlineStyles(input, style(glyphs)).text, 'F(𝒙)');
  assert.equal(renderPdfInlineStyles(input, style([glyphs[0], { ...space, generated: false }, argument])).text, 'F (𝒙)');
  assert.equal(renderPdfInlineStyles(input, style(glyphs), [], text => text).text, 'F(𝒙)');
  assert.ok(validPdfInlineStyles(style(glyphs), input));
  assert.equal(validPdfInlineStyles([{ ...style(glyphs)[0], end: 3 }], input), false);
  assert.equal(validPdfInlineStyles(style(glyphs), 'F(𝒙'), false);
  assert.equal(style([argument]).length, 0);
  assert.equal(style([glyphs[0], space, { ...argument }]).length, 0);
  assert.ok(!mathFences([pair], [...glyphs, glyph('y', 18)])?.size);
  assert.ok(!mathFences([pair, pair], glyphs)?.size);
});

function term(text, x, y, n, em = 10) {
  const glyphs = Array.from(text, (s, i) => ({ text: s, bbox: [x + i * em / 2, y - .32 * em, x + (i + .9) * em / 2, y + .32 * em],
    fontSize: em, horizontalBaseline: 200 - y - .265 * em, fontName: 'Math', textRenderMode: 0 }));
  return figureRuns(n, { text, glyphs }, 10)[0];
}

test('stacked fractions bind to centered operands and retain nested bars and full source spans', () => {
  const pieces = [term('z=',0,50,1), term('x',15,42,2), term('y',11,60,3), term('2',19,54,4), term('3',19,66,5)];
  const bars = [[10,49.6,24,50.4], [18.5,59.6,24,60.4]];
  const [{ lines, rows: [row] }] = mathRows(pieces, bars, 200);
  assert.deepEqual(lines, [1,2,3,4,5]);
  assert.equal(row.text, 'z= \\frac{x}{y \\frac{2}{3}}');
  const check = mapping => {
    const verifier = new PdfFigureValidation(pieces.map(p => p.text));
    const { text } = verifier.row({ ...mapping, sourceLine: 1, bboxScope: 'source-figure-labels', transformationScope: 'source-line-before-wrap' }, false);
    verifier.finish();
    return text;
  };
  const mapping = { figureLabels: row.labels, bbox: row.bbox, diagram: row.layout };
  assert.equal(check(mapping), row.text);
  for (const edit of [
    t => { t.fractions[0].bar[1] = 51; },
    t => { t.fractions[0].end = 100; },
    t => { t.fractions[1].denominator = 4; },
    t => { t.fractions.reverse(); },
    t => { t.gaps[1] = 'arrow'; },
  ]) {
    const bad = structuredClone(mapping);
    edit(bad.diagram);
    assert.throws(() => check(bad));
  }
  assert.deepEqual(mathRows(pieces, [], 200), []);
  const two = [term('1',18,12,1), term('x',18,28,2)];
  const line = [[17,19.6,23,20.4]];
  assert.equal(mathRows(two, line, 200)[0].rows[0].text, '\\frac{1}{x}');
  assert.deepEqual(mathRows([...two, term('k',18,20,3)], line, 200), []);
  assert.deepEqual(mathRows([...two, term('y',18,28,3)], line, 200), []);
  assert.deepEqual(mathRows(two, [[15,19.6,31,20.4]], 200), []);
  for (const piece of two) for (const g of piece.glyphs) g.fontName = 'Plain';
  assert.deepEqual(mathRows(two, line, 200), []);
});

test('only the portion aligned over the bar becomes the numerator of a subscript', () => {
  const title = term('log', 0, 50, 1);
  const numerator = term('4', 16, 52, 1, 7), denominator = term('3', 16, 60, 2, 7);
  const glyphs = [...title.glyphs, ...numerator.glyphs];
  const combined = figureRuns(1, { text: 'log4', glyphs }, 4);
  const runs = [...combined, denominator, term('x',22,50,3)], bar = [[15.8,55.7,19.6,56.3]];
  const [{ rows: [row] }] = mathRows(runs, bar, 200);
  assert.equal(row.text, 'log_{4/3} x');
  assert.deepEqual(row.labels.map(l => l.spans[0]), [[1,0,3],[1,3,4],[2,0,1],[3,0,1]]);
  assert.equal(combined[0].text, 'log4');
});

test('a tall brace needs aligned cases on two or more rows', () => {
  const lines = [term('f={',0,40,1), term('x,',16,33,2), term('x>0',54,33,3),
    term('y,',16,47,4), term('x≤0',54,47,5)];
  lines[0].glyphs.at(-1).bbox = [10,28,14.5,52];
  const layout = { pageSize: { width: 140, height: 200 }, order: [1,2,3,4,5], shapes: { frames: [],
    lines: [{ from: [1,2], to: [130,2] }] } };
  const read = () => diagramReading(layout, n => lines[n-1], 64);
  assert.deepEqual(read()[0].map(r => r.text), ['f={', '  x, │ x>0', '  y, │ x≤0']);
  lines[4] = term('x≤0',45,47,5);
  assert.equal(read(), undefined);
});

test('ordered levels have directed branches and a separate dashed guide for each side label', () => {
  const xy = [[80,20], [40,60], [120,60], [20,100], [60,100], [100,100], [140,100]];
  const tiles = xy.map(([x,y], i) => ({ box: [x-12,y-9,x+12,y+9], labels: [term(String(i),x-2,y,i+1)] }));
  const arrows = xy.slice(1).map(([x,y],i) => ({ from: [xy[i>>1][0],y-31], to: [x,y-9], blockArrow: true }));
  const lines = [...arrows, ...[92,132,152].map((x,i) => ({ from: [x,20+i*40], to: [180,20+i*40], dashed: true }))];
  const labels = [20,60,100].map((y,i) => term('t',190,y,8+i));
  const read = () => levelRows(tiles,{ lines, frames: [] },labels);
  assert.deepEqual(read().map(row => row.text), ['[levels] 0  ┄  t', '  1 · 2  ┄  t', '  3 · 4 │ 5 · 6  ┄  t']);
  lines[0].blockArrow = false;
  assert.equal(read(), undefined);
  lines[0].blockArrow = true;
  lines.at(-1).dashed = false;
  assert.equal(read(), undefined);
});
