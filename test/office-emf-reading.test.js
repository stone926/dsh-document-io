import assert from 'node:assert/strict';
import test from 'node:test';
import { placeableWmf } from '../dist/office/office-metafile.js';
import { emfParagraphs } from '../dist/office/office-emf-reading.js';
import { drawingLabels } from '../dist/office/office-preview-labels.js';
import { drawingEmf, fieldDiagram, emfLabel as label, emf, emfRecord as record, standardWmf } from './office-image-fixtures.js';

const mtef = Buffer.concat([Buffer.from([5, 1, 0, 6, 0]), Buffer.from('DSMT6\0\0'),
  Buffer.from([1, 0, 2, 0, 131, 120, 0, 0, 0])]);
function wmfComment(bytes) {
  const padded = Buffer.concat([bytes, Buffer.alloc(1)]);
  return [0x626, 15, bytes.length, ...Array.from({ length: Math.ceil(bytes.length / 2) }, (_, i) => padded.readInt16LE(i * 2))];
}
function image(id, corrupt) {
  const payload = Buffer.concat([Buffer.from('MathTypeUU'), Buffer.from([mtef.length, 0]), mtef]);
  const wmf = placeableWmf(standardWmf([[0x20b, 0, 0], [0x20c, 48, 48], wmfComment(Buffer.from('MathType\0\0a\0')),
    [0x214, 30, 6], [0x2fb, -20, 0, 0, 0, 400, 0, 0, 0, 0, 0x7241, 0x6169, 0x006c],
    [0x12d, 0], [0xa32, 0, 0, 1, 0, 120], wmfComment(payload), [0]]), [0, 0, 48, 48]);
  const length = wmf.length - 22;
  const b = record(0x4008 | (0x500 + id) << 16, 52 + length + length % 4, 40 + length + length % 4, 0xdbc01002, 2, 2, length);
  wmf.copy(b, 28, 0, 22);
  wmf.copy(b, 52, 22);
  if (corrupt) b[48] ^= 1;
  return b;
}
function draw(id, dx = 0, width = 48) {
  const b = record(0x401b | id << 16, 64, 52, 0xffffffff, 2);
  b.writeFloatLE(width, 28);
  b.writeFloatLE(48, 32);
  b.writeUInt32LE(3, 36);
  for (const [i, v] of [30 + dx, 5, 58, 5, 30, 35].entries()) b.writeFloatLE(v, 40 + i * 4);
  return b;
}
function scene({ ref = 7, delta, width, corrupt, text = 'x', x = 6, extra = [], line = [] } = {}) {
  const font = record(82, 332, 1, -20);
  font.write('Arial', 40, 'utf16le');
  const plus = Buffer.concat([image(7, corrupt), draw(ref, delta, width)]);
  const comment = record(70, 16 + plus.length, 4 + plus.length, 0x2b464d45);
  plus.copy(comment, 16);
  const publicId = 0x43494447;
  return emf(record(9, 16, 160, 100), record(22, 12, 24), font, record(37, 12, 1),
    label(10, 24, '令'), record(70, 40, 28, publicId, 2, 30, 5, 58, 35, 0), comment, record(33, 8),
    record(27, 16, x, 30), label(0, 0, text), ...extra, record(34, 12, -1), record(70, 20, 8, publicId, 3),
    label(58, 24, '。'), label(10, 80, '乙'), ...line);
}

test('inline GDI+ math needs a drawn full image, matching bounds, glyphs and strokes', () => {
  const b = scene();
  const result = emfParagraphs(b);
  assert.equal(result.text, '令$x$。\n乙');
  const [{ offset, length }] = result.equations;
  assert.deepEqual(b.subarray(offset, offset + length), mtef);
  for (const options of [{ ref: 8 }, { corrupt: true }, { delta: 5 }, { width: 44 }, { text: 'y' }, { x: 11 },
    { extra: [record(54, 16, 20, 40)] }, { line: [label(90, 34, '丙')] }, { line: [label(90, 24, '丙', 16)] },
    { line: [record(35, 32)] }, { line: [record(30, 24, 0, 0, 10, 20)] }]) {
    assert.equal(emfParagraphs(scene(options)), undefined, JSON.stringify(options));
  }
});

test('only complete rows are eligible in a vertically cropped picture', () => {
  const b = scene();
  assert.equal(emfParagraphs(b, 'original', [0, 0, 0, 50000]).text, '令$x$。');
  for (const crop of [[0, 0, 0, 75000], [0, 19000, 0, 0], [2000, 0, 0, 0]]) {
    assert.equal(emfParagraphs(b, 'original', crop), undefined);
  }
});

const font = (index, height) => {
  const r = record(82, 332, index, -height);
  r.write('Arial', 40, 'utf16le');
  return r;
};
const select = i => record(37, 12, i);
test('positioned preview labels follow physical rows, group baselines and the selected GDI origin', () => {
  const buffer = fieldDiagram();
  const { lines, textOffsets } = drawingLabels(buffer);
  assert.deepEqual(lines, ['6 │ 5 │ 6', '甲 │ 乙 │ 丙']);
  assert.equal(textOffsets.length, 6);
  for (const offset of textOffsets) assert.equal(buffer.readUInt32LE(offset), 84);
  const group = [record(70, 40, 28, 0x43494447, 2, 0, 0, 100, 100, 0),
    label(20, 32, 'f'), label(45, 32, '='), label(60, 32, 'x'), font(2, 12), select(2),
    label(73, 39, '1'), select(1), record(70, 20, 8, 0x43494447, 3)];
  const current = [record(22, 12, 25), record(27, 16, 100, 70), label(0, 0, 'Y')];
  assert.deepEqual(drawingLabels(drawingEmf(...group, ...current)).lines, ['f=x_{1} · Y']);
  const overlapped = label(100, 70, 'Y');
  overlapped.writeUInt32LE(76, 72);
  for (const extra of [
    [overlapped], [record(30, 24, 0, 69, 200, 95), label(100, 70, 'Y')],
    [record(22, 12, 25), label(100, 70, 'Y')], [record(35, 32), label(100, 70, 'Y')],
    [record(30, 24, 0, 0, 70, 80), label(100, 70, 'Y')], [label(100, 70, 'Y', 16)],
    [label(100, 70, 'Y'), label(100, 70, 'Y')], [record(75, 16), label(100, 70, 'Y')],
    [record(34, 12, -1), label(100, 70, 'Y')], [label(100, 70, '[')],
  ]) assert.equal(drawingLabels(drawingEmf(...group, ...extra)), undefined);
  assert.equal(drawingLabels(drawingEmf(label(10, 30, '3'), label(100, 60, '4'))), undefined);
  assert.equal(drawingLabels(buffer.subarray(0, -1)), undefined);
});
const stroke = points => [record(38, 28, 3, 0, 2), select(3),
  ...points.map(([x, y], i) => record(i ? 54 : 27, 16, x, y)), select(1)];
const head = () => [record(9, 16, 400, 600), record(22, 12, 24), font(1, 50), font(2, 32), select(1)];

test('solid bounds reconstruct nested fractions only on a unique line, with signed scripts measured once', () => {
  const rows = [...head(), label(10, 220, 'P'), label(30, 220, '='), label(60, 126, '1'),
    label(60, 181, '2'), label(80, 156, 'x'), label(70, 260, 'b'), label(124, 220, '='),
    label(144, 220, '2'), select(2), label(164, 202, '－'), label(184, 203, '3'), select(1)];
  const inner = stroke([[60, 136], [80, 136]]), outer = stroke([[55, 200], [105, 200]]);
  const data = emf(...rows, ...outer, ...inner);
  const result = emfParagraphs(data);
  assert.equal(result.text, '$P=\\frac{\\frac{1}{2}x}{b}=2^{-3}$');
  assert.equal(result.rules.length, 2);
  assert.equal(result.illustrated, true);
  for (const bad of [emf(...rows, ...inner, ...outer, ...outer), emf(...rows, ...inner, ...stroke([[55, 200], [105, 203]])),
    emf(...rows, ...inner, ...outer, label(111, 212, 'c')), emf(...rows, ...inner, record(27, 16, 55, 200), record(54, 16, 105, 200))]) {
    assert.equal(emfParagraphs(bad), undefined);
  }
});

test('a root requires both the rising leg and an overbar spanning the enclosed fraction', () => {
  const rows = [...head(), label(0, 200, 'I'), label(20, 200, '='), label(105, 165, 'm'),
    label(105, 225, 'k'), ...stroke([[105, 178], [125, 178]])];
  const root = stroke([[40, 179], [49, 173], [80, 246], [104, 124]]);
  const bar = stroke([[104, 124], [125, 124]]);
  assert.equal(emfParagraphs(emf(...rows, ...root, ...bar)).text, '$I=\\sqrt{\\frac{m}{k}}$');
  assert.equal(emfParagraphs(emf(...rows, ...root)), undefined);
  assert.equal(emfParagraphs(emf(...rows, ...bar)), undefined);
});

test('an illustration on the right keeps its source image and uses only disjoint prose labels', () => {
  const parts = [...head(), label(2, 100, '甲', 4), label(22, 100, 'ρ', 4), select(2), label(42, 105, '2', 4)];
  for (const r of parts.filter(p => p.readUInt32LE(0) === 84)) { r.writeInt32LE(400, 64); r.writeInt32LE(600, 68); }
  const out = emfParagraphs(emf(...parts, record(81, 80, 250, 20, 320, 160)));
  assert.equal(out.text, '甲ρ<sub>2</sub>');
  assert.equal(out.illustrated, true);
  assert.equal(emfParagraphs(emf(...parts, record(81, 80, 40, 50, 350, 200))), undefined);
});

test('an EMF text color belongs to a complete line and respects save and restore', () => {
  const data = emf(...head(), label(2, 100, '甲'), record(33, 8), record(24, 12, 0xff0000),
    label(2, 180, '乙'), record(34, 12, -1), label(2, 260, '丙'));
  const out = emfParagraphs(data);
  assert.equal(out.text, '甲\n乙\n丙');
  assert.deepEqual(out.accentColors, [undefined, '#0000FF', undefined]);
});
