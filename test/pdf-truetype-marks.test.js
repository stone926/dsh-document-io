import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { markContour } from '../dist/pdf/pdf-native-truetype-contour.js';
import { markText, trueTypeMarks } from '../dist/pdf/pdf-native-truetype-marks.js';
import { sfntTableBuffers } from '../dist/font/font-sfnt.js';
import { loadPdfDeclarationLibrary } from '../dist/pdf/pdf-native-declaration-package.js';
import { macByteCmap } from '../dist/font/font-cmap.js';
import { puaFont } from './pdf-native-fixture.js';

function outline(coords) {
  const n = coords.length;
  const bytes = Buffer.alloc(14 + 5 * n);
  const xs = coords.map(q => q[0]), ys = coords.map(q => q[1]);
  [1, Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys), n - 1].forEach((v, i) => bytes.writeInt16BE(v, 2 * i));
  coords.forEach(([x, y, on = 1], i) => {
    bytes[14 + i] = on;
    bytes.writeInt16BE(x - (xs[i - 1] ?? 0), 14 + n + 2 * i);
    bytes.writeInt16BE(y - (ys[i - 1] ?? 0), 14 + 3 * n + 2 * i);
  });
  return bytes;
}
const square = outline([[50, 100], [550, 100], [550, 600], [50, 600]]);

test('simple filled contours require a single full trace, reject broken glyphs and separate operators from bullets', () => {
  const round = outline(Array.from({ length: 16 }, (_, i) => {
    const angle = i * Math.PI / 8, r = i % 2 ? 65 : 60;
    return [Math.round(125 + r * Math.cos(angle)), Math.round(270 + r * Math.sin(angle)), 1 - i % 2];
  }));
  const dot = markContour(round);
  assert.equal(dot.shape, 'filled-circle');
  const math = { ...dot, units: 1000, advance: 250, family: 'math' };
  assert.equal(markText(math), '⋅');
  for (const overrides of [{ y: -40 }, { declared: '=' }, { family: 'dingbat' }, { height: 80 }]) {
    assert.equal(markText({ ...math, ...overrides }), undefined);
  }
  assert.equal(markContour(square).shape, 'filled-square');
  for (let n = 0; n < square.length; n++) assert.equal(markContour(square.subarray(0, n)), undefined);
  const duplicate = Buffer.from(square);
  duplicate.writeUInt16BE(2, 0);
  assert.equal(markContour(duplicate), undefined);
  const bow = outline([[0, 0], [100, 100], [0, 100], [100, 0]]);
  assert.equal(markContour(bow), undefined);
  const malformed = Buffer.from(square);
  malformed[14] |= 8;
  malformed[15] = 200;
  assert.equal(markContour(malformed), undefined);
});

test('a raised comma needs a head, a curved tail and upper placement', () => {
  const mark = outline([[70, 700], [170, 700], [170, 600], [170, 510, 0], [110, 470, 0], [70, 460],
    [70, 490], [126, 510, 0], [120, 580, 0], [120, 600], [70, 600]]);
  const shape = markContour(mark);
  assert.equal(shape.shape, 'raised-comma');
  const high = { ...shape, family: 'text', advance: 240, units: 1000 };
  assert.equal(markText(high), '’');
  assert.equal(markText({ ...high, y: -30 }), undefined);
  assert.equal(markText({ ...high, declared: '"' }), undefined);
  assert.equal(markContour(outline([[70, 700], [170, 700], [110, 460], [70, 460]])), undefined);
  const doubled = Buffer.from(mark);
  doubled.writeUInt16BE(2, 0);
  assert.equal(markContour(doubled), undefined);
});

test('symbolic subsets need a matching font program, solitary Macintosh character map, advance and drawn bounds', () => {
  const bytes = Buffer.from(puaFont), tables = sfntTableBuffers(bytes, 0);
  const cmap = tables.get(0x636d6170), loca = tables.get(0x6c6f6361), glyf = tables.get(0x676c7966);
  cmap.fill(0);
  [0, 1, 1, 0, 0, 12, 6, 12, 0, 33, 1, 2].forEach((v, i) => cmap.writeUInt16BE(v, i * 2));
  loca.fill(0);
  loca.writeUInt16BE(square.length / 2, 6);
  square.copy(glyf);
  const c = loadPdfDeclarationLibrary().PDFContext.create();
  const stream = c.register(c.stream(bytes));
  const descriptor = c.obj({ FontFile2: stream, FontName: 'ABCDXY+Wingdings' });
  const font = c.obj({ BaseFont: 'ABCDXY+Wingdings', FirstChar: 33, LastChar: 33, Widths: [600] });
  const mark = trueTypeMarks(font, descriptor, () => bytes);
  const digest = createHash('sha256').update(bytes).digest('hex');
  const char = { bbox: [25, 25, 35, 35], fontSize: 20, horizontalBaseline: 100, textRenderMode: 0 };
  assert.equal(mark(33, digest, char, '!').text, '■');
  assert.equal(mark(33, digest, char, '书'), undefined);
  assert.equal(mark(34, digest, char), undefined);
  assert.equal(mark(33, '0'.repeat(64), char), undefined);
  assert.equal(mark(33, digest, { ...char, fontSize: 15 }), undefined);
  assert.equal(mark(33, digest, { ...char, textRenderMode: 3 }), undefined);
  assert.equal(mark(33, digest, { ...char, generated: true }), undefined);
  assert.equal(macByteCmap(Buffer.from([0, 0, 0, 1])), undefined);
  const conflicting = Buffer.from(cmap);
  conflicting.writeUInt16BE(2, 2);
  assert.equal(macByteCmap(conflicting), undefined);
});
