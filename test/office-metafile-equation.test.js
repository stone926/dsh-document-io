import assert from 'node:assert/strict';
import test from 'node:test';
import { placedEquation } from '../dist/office/office-metafile-equation.js';
import { emfEquationReading } from '../dist/office/office-emf-equation.js';

const glyph = (text, x, y = 100, height = 100) => ({ text, x, y, height, font: 'Times New Roman', pos: 10 });
const read = (runs, rules = []) => placedEquation(runs, rules, true)?.text;

test('MathType positioned glyphs resolve nested accents, operators and scripts without guessing competing bases', () => {
  const x = glyph('X', 0), rule = { left: 12, right: 80, y: 32, width: 1, pos: 5 };
  assert.equal(read([x], [rule]), '$\\overline{X}$');
  assert.equal(read([x, glyph('ˆ', 27)], [rule]), '$\\hat{\\overline{X}}$');
  assert.equal(read([x, glyph('Y', 8)], [rule]), undefined);
  assert.equal(read([x], [{ ...rule, y: 100 }]), undefined);
  assert.equal(read([x, glyph('ˆ', 80)]), undefined);

  const sum = [glyph('∑', 0, 116, 132), glyph('i', 0, 182, 54), glyph('=', 23, 182, 54),
    glyph('1', 47, 182, 54), glyph('n', 21, 6, 54), glyph('k', 50, 17, 38), glyph('X', 112), glyph('i', 180, 125, 54)];
  assert.equal(read(sum.slice().reverse()), '$\\sum_{i=1}^{n_k}X_i$');
  assert.equal(read([...sum, glyph('∑', 38, 116, 132)]), undefined);
  assert.equal(read(sum.filter(x => x.y !== 182)), undefined);
  assert.equal(read([glyph('∫', 2, 120, 132), glyph('R', 0, 185, 54), glyph('f', 80)]), '$\\int_{R}f$');
});

test('a full left brace binds exactly two lines, and aligned CJK prose follows baseline order', () => {
  const parts = [glyph('⎧', 0, 100), glyph('⎨', 0, 180), glyph('⎩', 0, 260)];
  const rows = [glyph('y', 55, 245), glyph('x', 55, 90)];
  assert.equal(read([...parts, ...rows]), '$\\begin{cases}x\\\\y\\end{cases}$');
  assert.equal(read([...parts.slice(0, -1), ...rows]), undefined);
  assert.equal(read([...parts, ...rows, glyph('z', 80, 180)]), undefined);
  assert.equal(read([glyph('末尾', 0, 250), glyph('开始', 2)]), '开始\n末尾');
  assert.equal(read([glyph('末尾', 100, 250), glyph('开始', 2)]), undefined);
});

function record(type, bytes, ...args) {
  const data = Buffer.alloc(bytes);
  data.writeUInt32LE(type);
  data.writeUInt32LE(bytes, 4);
  args.forEach((n, i) => data.writeUInt32LE(n >>> 0, 8 + 4 * i));
  return data;
}

function emf(...parts) {
  const header = record(1, 108);
  header.write(' EMF', 40);
  header.writeUInt32LE(0x10000, 44);
  header.writeUInt16LE(4, 56);
  const bytes = Buffer.concat([header, ...parts, record(14, 20, 0, 16, 20)]);
  bytes.writeUInt32LE(bytes.length, 48);
  bytes.writeUInt32LE(parts.length + 2, 52);
  return bytes;
}

test('EMF previews accept a shared positive scale and reject mid-expression transforms, clipping, and glyph indexes', () => {
  const font = record(82, 332, 1, -100);
  font.write('Times New Roman', 40, 'utf16le');
  const scale = record(35, 32, 0x3f000000, 0, 0, 0x3f000000);
  const init = [scale, record(22, 12, 24), record(38, 28, 2, 0, 1, 0, 0), record(37, 12, 2),
    record(27, 16, 12, 36), record(54, 16, 80, 36), font, record(37, 12, 1)];
  const token = (x, ch, flags = 0) => {
    const data = record(84, 84);
    data.writeUInt32LE(1, 24);
    data.writeUInt32LE(x, 36);
    data.writeUInt32LE(100, 40);
    data.writeUInt32LE(1, 44);
    data.writeUInt32LE(76, 48);
    data.writeUInt32LE(flags, 52);
    data.writeUInt16LE(ch.charCodeAt(0), 76);
    return data;
  };
  const x = token(0, 'X'), y = token(130, 'Y');
  assert.equal(emfEquationReading(emf(...init, x, y)).text, '$\\overline{X}Y$');
  for (const bad of [emf(...init, x, scale, y), emf(...init, x, record(42, 24)), emf(...init, token(0, 'X', 16)),
    emf(...init, token(0, 'X', 4)), emf(...init, record(84, 16)), emf(...init, x).subarray(0, -1)]) {
    assert.equal(emfEquationReading(bad), undefined);
  }
});

test('two-row combinations consume complete paired Symbol parentheses and both aligned baselines', () => {
  const stack = (x, y, a, b) => [
    ...[...'⎛⎜⎝⎞⎟⎠'].map((text, i) => ({
      ...glyph(text, x + (i < 3 ? 0 : 140), y + 75 * (i % 3)), font: 'Symbol',
    })),
    glyph(a, x + 55, y - 10), glyph(b, x + 55, y + 140),
  ];
  const runs = [...stack(8, 20, 'A', 'a'), ...stack(190, 20, 'B', 'b'), ...stack(100, 300, 'C', 'c')];
  const bar = { left: 10, right: 355, y: 200, width: 2, pos: 3 };
  assert.equal(read([...runs].reverse(), [bar]), '$\\frac{\\binom{A}{a}\\binom{B}{b}}{\\binom{C}{c}}$');
  for (const changed of [
    runs.slice(1), runs.slice(0, -1), [{ ...runs[0], font: 'Unknown' }, ...runs.slice(1)],
    [...runs, glyph('a', 164, 100)], [...runs, glyph('M', 80, 101)],
    runs.map((g, i) => i === 3 ? { ...g, y: g.y + 1 } : g),
    runs.map((g, i) => i === 7 ? { ...g, x: 150 } : g),
  ]) assert.equal(read(changed, [bar]), undefined);
  assert.equal(read(runs, [bar, { ...bar, y: 95, left: 36, right: 121 }]), undefined);
  assert.equal(read([glyph('⎛', 1)]), undefined);
});
