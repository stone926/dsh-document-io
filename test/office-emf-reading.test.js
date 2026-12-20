import assert from 'node:assert/strict';
import test from 'node:test';
import { placeableWmf } from '../dist/office/office-metafile.js';
import { emfParagraphs } from '../dist/office/office-emf-reading.js';
import { emf, emfRecord as record, standardWmf } from './office-image-fixtures.js';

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
function label(x, y, ch, flags = 0) {
  const b = record(84, 84, x, y - 16, x + 18, y + 3);
  b.writeUInt32LE(x, 36);
  b.writeUInt32LE(y, 40);
  b.writeUInt32LE(1, 44);
  b.writeUInt32LE(76, 48);
  b.writeUInt32LE(flags, 52);
  b.writeUInt32LE(80, 72);
  b.writeUInt16LE(ch.charCodeAt(0), 76);
  b.writeUInt32LE(20, 80);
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
