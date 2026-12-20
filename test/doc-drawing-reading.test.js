import assert from 'node:assert/strict';
import test from 'node:test';
import { schematicReading } from '../dist/word/word-drawing-reading.js';

const line = (bounds, ends) => ({ kind: 'line', bounds, line: { color: 0, width: 2, ...ends } });
const path = (...commands) => ({ kind: 'path', line: { width: 1, color: 0 }, bounds: [0, 0, 1000, 1000], path: commands });
const read = (items, captions = []) => schematicReading({ items, width: 1000, height: 1000 }, new Map(captions), 300);
const frame = (id, left, top) => ({ kind: 'textbox', id, textBox: 'box', bounds: [left, top, left + 60, top + 60] });

test('captions use their own row and column positions, preserve repeat values and keep the original image address', () => {
  const picture = { kind: 'image', picture: 'body/figures/7', id: 2044468584, bounds: [0, 0, 1000, 600] };
  const result = read([picture, frame(6, 480, 820), frame(5, 810, 650), frame(4, 420, 650), frame(3, 120, 640)],
    [[3,'A'], [4, 'B'], [5, 'C'], [6, '图2\nC']]);
  assert.deepEqual(result.lines, ['full width · image figures/7', 'bottom (left to right) · "A", "B", "C"', 'bottom · "图2 / C"']);
  const repeated = read([frame(8, 0, 20), frame(6, 0, 230), frame(5, 0, 450), frame(1, 120, 870), frame(2, 410, 870)],
    [[1,'5'],[2,'10'],[5,'30'],[6,'20'],[8,'10']]);
  assert.deepEqual(repeated.lines, ['left (top to bottom) · 10, 20, 30', 'bottom left (left to right) · 5, 10']);
  assert.equal((repeated.brief.match(/10/g) ?? []).length, 2);
});

test('end decorations, reversed coordinates, dashed strokes and paired marks have distinct readings', () => {
  const axis = line([998, 300, 0, 300], { start: 1 });
  const marks = [180, 400, 600].flatMap(x => [line([x - 20, 890 - x, x + 20, 890 - x]),
    line([x, 870 - x, x, 910 - x])]);
  const result = read([axis, ...marks, line([15, 0, 15, 1000], { end: 4, start: 3, dash: 1 })]);
  assert.match(result.geometry, /3 \+ marks \(rise left to right\)/);
  assert.match(result.geometry, /arrow →/);
  assert.match(result.geometry, /left dashed vertical line \(diamond and oval ends\)/);
  assert.doesNotMatch(result.geometry, /arrow ↓|arrow ↑/);
  const ambiguous = read([...marks, { ...marks[1] }, { ...marks[3] }]);
  assert.doesNotMatch(ambiguous.geometry, /marks/);
});

test('a uniform grid may be folded into two paths, separated into strokes, or rejected when extents or spacing disagree', () => {
  const snake = path(['M',0,0], ['L',1000,0], ['L',1000,500], ['L',0,500], ['L',0,1000], ['L',1000,1000]);
  const transposed = path(...snake.path.map(([kind,x,y]) => [kind,y,x]));
  const separate = [0, 500, 1000].flatMap(t => [line([t,0,t,1000]), line([0,t,1000,t])]);
  assert.equal(read([snake, transposed]).geometry, 'grid · 3 horizontal and 3 vertical strokes');
  assert.equal(read(separate).geometry, read([snake, transposed]).geometry);
  const inconsistent = [line([0,510,500,510]), line([0,700,1000,700])];
  for (const stroke of inconsistent) assert.doesNotMatch(read(separate.with(3, stroke)).geometry, /grid/);
});

test('crossings require a single spanning arrow and a monotone horizontal path with verified extrema', () => {
  const arch = path(['M',0,900], ['C',100,20,900,20,1000,900]);
  const axis = line([0,500,1000,500], { end: 5 });
  assert.match(read([arch,axis]).geometry, /rises, falls, crosses horizontal arrow 2 times/);
  for (const items of [[arch, axis, axis], [arch, line([0,500,900,500], { end: 2 })],
    [arch, line([0,500,1000,500], { end: 4 })]]) {
    assert.doesNotMatch(read(items).geometry, /crosses/);
  }
  for (const curve of [path(...arch.path,['Z']), path(['M',0,900],['C',900,20,100,20,1000,900])]) {
    assert.doesNotMatch(read([curve, axis]).geometry, /rises|falls|crosses/);
  }
});
