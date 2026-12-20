import assert from 'node:assert/strict';
import test from 'node:test';
import { schematicReading } from '../dist/word/word-drawing-reading.js';

const line = (bounds, ends) => ({ kind: 'line', bounds, line: { color: 0, width: 2, ...ends } });
const path = (...commands) => ({ kind: 'path', line: { width: 1, color: 0 }, bounds: [0, 0, 1000, 1000], path: commands });
const read = (items, captions = []) => schematicReading({ items, width: 1000, height: 1000 }, new Map(captions), 300);
const frame = (id, left, top) => ({ kind: 'textbox', id, textBox: 'box', bounds: [left, top, left + 60, top + 60] });

test('regular hatching, concentric outlines and arrows are visible independently of the full list of strokes', () => {
  const ticks = Array.from({ length: 8 }, (_, i) => line([i * 100 + 150, 800, i * 100 + 110, 850]));
  const base = line([0, 800, 1000, 800]);
  const rings = [10, 60].map(r => ({ ...line([170 - r, 500 - r, 170 + r, 500 + r]), kind: 'ellipse' }));
  const result = read([...ticks, base, ...rings, line([790, 450, 960, 452], { end: 1 }), line([210, 560, 470, 559])]);
  assert.match(result.brief, /2 concentric circles \(left\) · 8 hatch marks below horizontal line · arrow → \(right\)/);
  assert.match(result.geometry, /near-horizontal line/);
  assert.doesNotMatch(result.geometry, /slanted line/);
  const vertical = [base, ...ticks].map(({ bounds: [l, t, r, b] }) => line([t, l, b, r]));
  assert.match(read(vertical).geometry, /right of vertical line/);
  const irregular = ticks.slice();
  irregular.splice(3, 1);
  for (const rest of [irregular, ticks.map(t => line(t.bounds, { end: 1 })), [...ticks, line([0, 200, 800, 200])]]) {
    assert.doesNotMatch(read([...rest, base]).geometry, /hatch/);
  }
});

test('segmented bands use a measured scale, row-local labels and original preview references', () => {
  const spans = [line([0, 100, 800, 100]), line([800, 300, 600, 300]), line([0, 300, 200, 300]),
    line([0, 500, 100, 500]), line([300, 500, 400, 500]), line([700, 500, 800, 500])];
  const label = { kind: 'image', id: 84, picture: 'body/figures/1', bounds: [820, 262, 1000, 340] };
  const captions = [[84, '第1次操作'], [85, '第2次操作']];
  const labels = [label, frame(85, 840, 475)];
  const result = read([...spans, ...labels], captions);
  assert.deepEqual(result.lines.slice(1), ['1 × 1', '2 × 1/4 · "第1次操作" (figures/1)', '3 × 1/8 · "第2次操作"']);
  assert.ok(result.summary.every(s => !s.includes('figures/')));
  const unequal = [...spans.slice(0, -1), line([600, 500, 800, 500])];
  assert.match(read(unequal).lines.join(' '), /Horizontal segments ↓ 1 2 3/u);
  for (const extra of [line([400, 300, 780, 300]), line([0, 500, 200, 600]), line([0, 750, 800, 750], { end: 1 }),
    frame(86, 833, 280), frame(86, 833, 370), frame(86, 255, 270)]) {
    assert.doesNotMatch(read([...spans, ...labels, extra], [...captions, [86, 'A']]).lines.join(' '), /Horizontal segments ↓/u);
  }
});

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
  // Crossed controls alone are insufficient. The first curve's minimum
  // horizontal derivative is positive. Moving both ends inward reverses it.
  const crossed = path(['M',0,900],['C',900,20,100,20,1000,900]);
  assert.match(read([crossed, axis]).geometry, /crosses horizontal arrow 2 times/);
  for (const curve of [path(...arch.path,['Z']), path(['M',200,900],['C',900,20,100,20,800,900])]) {
    assert.doesNotMatch(read([curve, axis]).geometry, /rises|falls|crosses/);
  }
});

test('tiny closed terminal loops do not change a rising trace, genuine backtracking keeps a neutral caption', () => {
  const end = size => ['C', 1000 + size, 100, 1000 + size / 2, 100, 1000, 100];
  const body = [['M', 0, 900], ['L', 1000, 100]];
  assert.match(read([path(...body, end(.4))]).geometry, /overall rises/);
  assert.doesNotMatch(read([path(...body, end(5))]).geometry, /overall/);
  assert.doesNotMatch(read([path(...body, end(.4), ['L', 1005, 96])]).geometry, /overall/);
  const arch = path(['M',0,900], ['C',500,20,450,20,1000,900]);
  assert.match(read([arch]).geometry, /rises, falls/);
});

test('scales use increasing labels on a unique pair of arrows, dots need a spanning line', () => {
  const base = [line([100, 800, 980, 800], { end: 1 }), line([100, 800, 100, 20], { end: 2 }),
    frame(1, 920, 800), frame(2, 100, 20), frame(3, 510, 820), frame(4, 280, 820),
    frame(5, 20, 220), frame(6, 20, 700), frame(7, 20, 460)];
  const captions = [[1,'t/s'],[2,'d/m'],[3,'2'],[4,'1'],[5,'3'],[6,'1'],[7,'2']];
  const dots = [200, 400, 600].map(x => ({
    kind: 'ellipse', bounds: [x - 7, 893 - x, x + 7, 907 - x], fill: 0,
  }));
  const trace = line([170, 730, 720, 180]);
  const view = read([...base, ...dots, trace], captions);
  assert.match(view.lines[0], /t\/s → 1, 2 · d\/m ↑ 1, 2, 3/);
  assert.match(view.brief, /3 dots along a rising line/);
  assert.doesNotMatch(read([...base, ...dots, trace, trace], captions).brief, /along/);
  assert.doesNotMatch(read([...base, ...dots, base[0]], captions).brief, /d\/m ↑/);
  assert.doesNotMatch(read(base, captions.with(2, [3, '1'])).lines.join(' '), /Axis labels/);
});

test('two captions split independent panels in spatial order, a connecting stroke or missing geometry keeps one drawing', () => {
  const panels = [frame(1, 710, 900), frame(2, 210, 900), frame(3, 180, 140), frame(4, 680, 140),
    line([0, 600, 300, 600]), line([0, 650, 300, 650]), line([600, 300, 900, 300]), line([600, 360, 900, 360])];
  const labels = [[1,'乙'],[2,'甲'],[3,'A'],[4,'B']];
  const split = read(panels, labels);
  assert.ok(split.panels);
  assert.match(split.lines.join('\n'), /\[甲\][^]*"A"[^]*\[乙\][^]*"B"/u);
  assert.ok(!read([...panels, line([200, 200, 740, 200])], labels).panels);
  assert.ok(!schematicReading({ items: panels, width: 1000, height: 1000, partial: true }, new Map(labels), 300).panels);
});

test('overlaid arrows trace labeled points by position only with unambiguous dots, labels and segments', () => {
  const dot = (x, y) => ({ kind: 'ellipse', bounds: [x - 12, y - 12, x + 12, y + 12], fill: 0 });
  const items = [line([100, 800, 980, 800], { end: 1 }), line([100, 800, 100, 20], { end: 2 }),
    frame(1,920,800), frame(2,100,20), frame(3,290,600), frame(4,490,400), frame(5,690,400),
    dot(300,600), dot(500,400), dot(700,400), line([300,600,500,400]), line([500,400,700,400]),
    line([380,520,420,480], { end: 1 }), line([550,400,650,400], { end: 2 })];
  const names = [[1,'t'],[2,'v'],[3,'A'],[4,'B'],[5,'C']];
  assert.match(read(items, names).brief, /by position · A ↗ B → C/u);
  assert.doesNotMatch(read(items.slice(0, -1), names).brief, /A ↗/u);
  assert.doesNotMatch(read([...items, frame(6, 290, 610)], [...names, [6,'D']]).brief, /A ↗/u);
  assert.doesNotMatch(read(items.with(-1, line([550,530,650,530], { end: 1 })), names).brief, /A ↗/u);
});
