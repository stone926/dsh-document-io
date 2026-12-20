import test from 'node:test';
import assert from 'node:assert/strict';
import { pdfRuledTable, pdfTableSourceRange, renderPdfTableRow } from '../dist/pdf/pdf-native-ruled-table.js';
import { pdfSourceLines } from '../dist/pdf/pdf-native-source.js';

function extract(rules, rows) {
  const text = rows.map(row => row.map(([text]) => text).join('')).join('\n');
  return project(rules, text, rows.flatMap(row => [...row, ['\n']]));
}

function project(rules, text, parts, shapes) {
  const glyphs = parts.flatMap(([part, x, y, clip, textObjectIndex]) => Array.from(part, (text, offset) => ({
    text,
    bbox: /\s/u.test(text) ? null : [x + 5 * offset, y, x + 5 * offset + 4, y + 6],
    horizontalBaseline: 600 - y,
    fontSize: 8,
    generated: /\s/u.test(text),
    unicodeMapError: false,
    rectangularClip: clip, textObjectIndex,
  })));
  if (glyphs.at(-1)?.text === '\n') glyphs.pop();
  const lines = pdfSourceLines(text);
  const table = pdfRuledTable(rules, glyphs, lines, 1200, undefined, shapes);
  return { table, reading: table?.map(row => renderPdfTableRow(row, lines)) };
}

const horizontal = (y, left = 10, right = 110) => [left, y - 1, right, y + 1];
const vertical = (x, top, bottom) => [x - 1, top, x + 1, bottom];
const twoCells = (left, right, y) => [[left, 15, y], [' '], [right, 65, y]];

test('connects segmented rules through intersections and validates the split bottom edge', () => {
  const rows = [10, 30, 50, 70];
  const bottom = [horizontal(90, 11, 44), horizontal(90, 46, 109)];
  const bars = rows.map(y => horizontal(y, 11, 111));
  const posts = [10, 45, 110].flatMap(x => rows.map((y, i) => vertical(x, x === 10 ? y - 1 : y, i === 3 ? 91 : y + 19)));
  const text = rows.map((y, i) => twoCells('ABCD'[i], String(i + 1), y + 4));
  assert.deepEqual(extract([...bars, ...posts, ...bottom], text).reading, [
    '| A | 1 |', '| B | 2 |', '| C | 3 |', '| D | 4 |',
  ]);
  assert.equal(extract([...bars, ...posts, horizontal(90, 11, 40), bottom[1]], text).table, undefined);
  assert.equal(extract([...bars, ...posts.slice(0, -2), vertical(110, 50, 66), ...bottom], text).table, undefined);
});

test('emits the anchored cells and records the shape of merged titles, rows and notes', () => {
  const rules = [10, 30, 70, 90, 110, 130, 150].map(y => horizontal(y)).concat([
    horizontal(50, 45), vertical(10, 9, 151), vertical(45, 29, 131),
    vertical(75, 49, 131), vertical(110, 9, 151),
  ]);
  const parts = [
    ['[colspan=7]', 30, 15], [' '], ['A', 18, 45], [' '], ['Group', 60, 35], [' '],
    ['B', 55, 55], [' '], ['C', 85, 55], [' '],
    ...[75, 95, 115].flatMap((y, i) => [[String(i + 1), 15, y], [' '], ['X', 55, y], [' '], ['Y', 85, y], [' ']]),
    ['Full-width note', 18, 135],
  ];
  const text = parts.map(([value]) => value).join('');
  const { table, reading } = project(rules, text, parts);
  assert.deepEqual(reading, [
    '| [colspan=3] \\[colspan=7] |', '| [rowspan=2] A | [colspan=2] Group |', '| B | C |',
    '| 1 | X | Y |', '| 2 | X | Y |', '| 3 | X | Y |', '| [colspan=3] Full-width note |',
  ]);
  assert.deepEqual(table[1].cellSpans, [[2, 1], [1, 2], null]);
  assert.deepEqual(table[2].cellSpans, [null, [1, 1], [1, 1]]);
  assert.deepEqual(table[6].cellSpans, [[1, 3], null, null]);
  assert.deepEqual(pdfTableSourceRange(table), [1, 2]);
  assert.equal(project([...rules, horizontal(50, 30, 40)], text, parts).table, undefined);
});

test('keeps clipped glyphs in the cell proved by their clip and joins interrupted baselines', () => {
  const bars = [30, 50, 70, 90].map(y => horizontal(y));
  const posts = [10, 45, 110].map(x => vertical(x, 10, 91));
  const rows = [
    twoCells('A', '1', 15),
    [['B', 15, 35], ['i', 20, 29.5, [10, 10, 45, 31]], ['C', 24, 35], [' '], ['2', 65, 35]],
    twoCells('D', '3', 55), twoCells('E', '4', 75),
  ];
  const { table, reading } = extract([...bars, ...posts], rows);
  assert.deepEqual(reading, ['| A<br>i | 1 |', '| BC | 2 |', '| D | 3 |', '| E | 4 |']);
  assert.equal(table[0].openTop, true);
  assert.deepEqual(table[0].sourceLineRange, [1, 3]);
  assert.deepEqual(table[1].sourceLineRange, [2, 3]);
  assert.deepEqual(table[1].cells[0], [[2, 0, 1], [2, 2, 3]]);
  assert.deepEqual(table[1].cellLineContinuations, [[1], []]);
  assert.equal(extract([...bars, posts[0], vertical(45, 13, 91), posts[2]], rows).table, undefined);
  rows[1][1].pop();
  assert.equal(extract([...bars, ...posts], rows).table, undefined);
});

test('retains the physical gap of a complete blank row in source evidence', () => {
  const rows = [10, 30, 50, 70, 90];
  const rules = rows.map(y => horizontal(y)).concat([10, 45, 110].map(x => vertical(x, 9, 91)));
  const { table, reading } = extract(rules, [twoCells('A', '1', 15), twoCells('B', '2', 55), twoCells('C', '3', 75)]);
  assert.deepEqual(reading, ['| A | 1 |', '| B | 2 |', '| C | 3 |']);
  assert.equal(table[1].emptyRowsBefore, 1);
  assert.equal(table[1].bbox[1] - table[0].bbox[3], 20);
});

test('projects a closed table before its open continuation only at a real terminal rule and source boundary', () => {
  const bars = [10, 30, 50, 70, 90, 110].map(y => horizontal(y));
  const posts = [vertical(10, 9, 111), vertical(45, 9, 111), vertical(110, 9, 71)];
  const rows = [twoCells('A', '1', 15), twoCells('B', '2', 35), twoCells('C', '3', 55), [['Unclosed continuation', 15, 76]]];
  const { table, reading } = extract([...bars, ...posts], rows);
  assert.deepEqual(reading, ['| A | 1 |', '| B | 2 |', '| C | 3 |']);
  assert.deepEqual(pdfTableSourceRange(table), [1, 4]);
  assert.equal(extract([...bars, ...posts.slice(0, 2), vertical(110, 9, 65)], rows).table, undefined);
  const mixed = rows.slice(0, 2).concat([[...rows[2], [' '], ...rows[3]]]);
  assert.equal(extract([...bars, ...posts], mixed).table, undefined);
});

test('coalesces per-cell horizontal rules separated by flush vertical rules into one table grid', () => {
  const ys = [10, 30, 50, 70];
  const xs = [10, 40, 80, 120, 160];
  const rules = [];
  for (const y of ys) {
    for (let c = 0; c < xs.length - 1; c++) {
      rules.push([xs[c] + 0.36, y - 0.36, xs[c + 1] - 0.36, y + 0.36]);
    }
  }
  for (let r = 0; r < ys.length - 1; r++) {
    for (const x of xs) {
      rules.push([x - 0.36, ys[r] + 0.36, x + 0.36, ys[r + 1] - 0.36]);
    }
  }
  const rows = [
    [['島', 14, 15], [' '], ['トウ', 44, 15], [' '], ['しま', 84, 15], [' '], ['island', 124, 15]],
    [['村', 14, 35], [' '], ['ソン', 44, 35], [' '], ['town', 124, 35]],
    [['税', 14, 55], [' '], ['ゼ', 44, 55], [' '], ['tax', 124, 55]],
  ];
  const { table, reading } = extract(rules, rows);
  assert.equal(table.length, 3);
  assert.deepEqual(reading, [
    '| 島 | トウ | しま | island |',
    '| 村 | ソン |  | town |',
    '| 税 | ゼ |  | tax |',
  ]);
});

test('white stroked grids require matching fills, tolerate thick header intersections and keep a margin note outside cells', () => {
  const xs = [10, 50, 90, 130], ys = [10, 30, 50, 70];
  const frames = [];
  for (const y of ys.slice(0, -1)) for (const x of xs.slice(0, -1)) {
    if (y === 30 && x === 90) continue;
    const right = y === 30 && x === 50 ? 130 : x + 40;
    frames.push({ kind: 'rectangle', fill: true, stroke: false, box: [x, y, right, y + 20] });
  }
  const lines = ys.map(y => ({ from: [9.5, y], to: [130.5, y], white: true, width: y === 30 ? 3 : 1 }));
  for (const x of xs) {
    lines.push({ from: [x, 9.5], to: [x, x === 90 ? 31.5 : 70.5], white: true, width: 1 });
    if (x === 90) lines.push({ from: [x, 49.5], to: [x, 70.5], white: true, width: 1 });
  }
  const rows = (cfg = {}, last = 2) => project([], 'Item A B\nBoth same\nCost 2 3 extra', [
    ['Item', 15, 15], [' '], ['A', 65, 15], [' '], ['B', 95, 15], ['\n'],
    ['Both', 15, 35], [' '], ['same', 80, 35], ['\n'],
    ['Cost', 15, 55], [' '], ['2', 65, 55], [' '], ['3', 95, 55, undefined, 1],
    [' '], ['extra', 129, 55, undefined, last],
  ], { frames, lines, ...cfg });
  const ok = rows();
  assert.deepEqual(ok.reading, ['| Item | A | B |', '| Both | [colspan=2] same |', '| Cost | 2 | 3 |  [right] extra']);
  assert.deepEqual(ok.table[2].aside.span, [3, 9, 14]);
  assert.equal(rows({ frames: frames.slice(1) }).table, undefined);
  assert.equal(rows({ lines: lines.slice(1) }).table, undefined);
  assert.equal(rows({ overflow: true }).table, undefined);
  assert.equal(rows({}, 1).table, undefined);
});
