import assert from 'node:assert/strict';
import test from 'node:test';
import { slideView } from '../dist/pptx/pptx-serializer.js';
import { pptxProvenance } from '../dist/pptx/pptx-types.js';
import { binaryShapePreset } from '../dist/office/binary-art.js';

const box = (...coords) => coords.map(n => n * 12700);
const brace = (x, t, b, openRight = true) => ({ box: box(x, t, x + 10, b), tip: (t + b) * 6350, openRight });
const shape = (id, text, x, y, w = 60, h = 20) => ({
  self_ref: '#/texts/' + id, label: 'paragraph', content_layer: 'body', sourceObject: 'slide#shape-' + id, text,
  prov: [pptxProvenance(1, box(x, y - h / 2, x + w, y + h / 2))],
});
const picture = (id, x, y) => ({ ...shape(id, '', x, y, 90, 80), label: 'picture', self_ref: '#/pictures/' + id });
const entries = (items, layoutBraces, extras = {}) =>
  [...slideView({ page_no: 1, layoutBraces, ...extras }, items, new Set())].slice(1);
const read = (...args) => entries(...args).map(v => v.text);
const tree = [brace(90, 80, 240), brace(185, 40, 120)];

test('multi-paragraph node names fold once with complete provenance, retaining unrelated text', () => {
  const rows = ['词', '法', '分析'].map((name, i) => ({
    ...shape(i, name, 16, 45), sourceObject: 'slide#shape-61/paragraph-' + i,
  }));
  const diagram = { ...shape(21, '```mermaid\nflowchart LR\n  n1["词法分析"] --> n2["output"]\n```', 0, 0),
    diagram: 'connections', diagramMembers: [61], label: 'object_marker', generated: true };
  const slide = { sourcePart: 'slide', shapeGraph: {
    nodes: [{ id: 61, text: '词法分析', sourceObject: 'slide#shape-61' }], edges: [],
  } };
  const result = entries([...rows, shape(40, '词', 4, 80), diagram], [], slide);
  assert.deepEqual(result.map(v => v.text), [diagram.text, '词']);
  assert.deepEqual(result[0].block.mergedBlockIds, rows.map(r => r.self_ref));
  rows[1].partlyOccluded = true;
  assert.equal(entries([...rows, diagram], [], slide).length, 4);
});

test('brace layout follows the physical branches across groups, preserving source blocks and authored numbers', () => {
  const rows = [shape(0, 'Section #208', 22, 160), shape(1, '第一', 110, 80),
    { ...shape(1, '节', 110, 80), sourceObject: 'slide#shape-1/paragraph-2', self_ref: '#/texts/6' },
    shape(2, 'Second', 114, 240), shape(3, 'A', 210, 40), shape(4, 'B', 210, 120)];
  const before = structuredClone(rows);
  const result = entries(rows, tree);
  assert.deepEqual(result.map(v => v.text), ['[brace layout] Section #208', '  - 第一节', '    - A', '    - B', '  - Second']);
  assert.deepEqual(result[1].block.mergedBlockIds, ['#/texts/6']);
  assert.equal(result[1].block.locations.length, 2);
  assert.deepEqual(rows, before);
  assert.deepEqual([85, 86, 87, 88].map(binaryShapePreset), ['leftBracket', 'rightBracket', 'leftBrace', 'rightBrace']);
});

test('right and mirrored braces, missing items, multiple possible owners and connector diagrams', () => {
  const rows = [shape(0, 'L', 22, 160), shape(1, 'A', 110, 80), shape(2, 'B', 110, 240), shape(3, 'R', 205, 160)];
  const right = brace(185, 80, 240, false);
  assert.deepEqual(read(rows.slice(1), [right]), ['[brace layout] R', '  - A', '  - B']);
  assert.deepEqual(read(rows, [tree[0], right]), ['[brace layout] L', '  - A', '  - B', '  [right] R']);
  assert.deepEqual(read(rows.slice(0, 2), tree), ['L', 'A']);
  assert.deepEqual(read([...rows, shape(5, 'Another', 24, 160)], tree), ['L', 'A', 'B', 'R', 'Another']);
  assert.deepEqual(read(rows, tree, { shapeGraph: { edges: [] } }), ['L', 'A', 'B', 'R']);
  assert.deepEqual(read(rows, [tree[0], tree[0]]), ['L', 'A', 'B', 'R']);
  assert.deepEqual(read([rows[0], { ...rows[1], content_layer: 'hidden', shapeName: 'Picture 123' }, rows[2]], tree),
    ['L', '[hidden shape] A', 'B']);
});

test('a complete rectangular picture panel follows the labelled axis and keeps figure route identities', () => {
  const top = [shape(7, 'X', 115, 40), shape(8, 'Y', 215, 40)];
  const left = [shape(9, 'Before', 30, 100), shape(10, 'After', 30, 200)];
  const grid = [picture(1, 100, 100), picture(2, 100, 200), picture(3, 200, 100), picture(4, 200, 200)];
  const figures = grid.map(v => '  - [Figure ' + v.self_ref + ']');
  assert.deepEqual(read([...top, ...grid]), ['[column] X', figures[0], figures[1], '[column] Y', figures[2], figures[3]]);
  assert.deepEqual(read([...left, ...grid]), ['[row] Before', figures[0], figures[2], '[row] After', figures[1], figures[3]]);
  for (const input of [[...top, ...left, ...grid], [top[0], ...grid], [...top, ...grid.slice(1)],
    [...top, ...grid, shape(11, 'overlaid', 108, 100)], [...top, ...grid.slice(1), picture(5, 199, 101)]]) {
    assert.deepEqual(read(input), input.map(v => v.text || '[Figure ' + v.self_ref + ']'));
  }
});
