import test from 'node:test';
import assert from 'node:assert/strict';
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
