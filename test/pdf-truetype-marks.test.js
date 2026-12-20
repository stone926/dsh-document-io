import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { equivalentSymbol } from '../dist/pdf/pdf-native-alternate-symbol.js';
import { braceContour, braceText, verticalAdvances } from '../dist/pdf/pdf-native-math-brace.js';
import { validatePdfDeclarations } from '../dist/pdf/pdf-declaration-validation.js';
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

test('an echoed math variant needs two matching brace tips, a waist and a vertical MATH measurement', () => {
  const half = [[400, 1000], [400, 950], [270, 940, 0], [157, 600], [156, 350, 0], [214, 240],
    [195, 90, 0], [100, 0], [0, 0], [0, 16], [200, 56, 0], [300, 240], [244, 400, 0], [244, 600], [350, 920, 0]];
  const vertices = [...half.slice(0, 8), ...half.slice(2, 7).reverse().map(([x, y, f]) => [x, -y, f]),
    [400, -950], [400, -1000], ...half.slice(9).reverse().map(([x, y, f]) => [x, -y, f]),
    ...half.slice(9)];
  for (const sign of [1, -1]) {
    const glyph = outline(vertices.map(([x, y, f]) => [sign * x + 500, y + 250, f]));
    assert.equal(braceContour(glyph)?.shape, sign > 0 ? 'left-brace' : 'right-brace');
    for (let n = 0; n < glyph.length; n++) assert.equal(braceContour(glyph.subarray(0, n)), undefined);
  }
  const broken = vertices.map(([x, y, f]) => [y > 920 ? 250 : x, y, f]);
  assert.equal(braceContour(outline(broken)), undefined);
  const math = Buffer.alloc(34);
  [1, 0, 0, 0, 10, 0, 0, 0, 1, 0, 12, 0, 2, 33, 1000, 1234, 2000].forEach((n, i) => math.writeUInt16BE(n, i * 2));
  assert.equal(verticalAdvances(math).get(1234), 2000);
  assert.equal(verticalAdvances(math).has(33), false);
  for (let n = 0; n < math.length; n++) assert.equal(verticalAdvances(math.subarray(0, n)), undefined);
});

test('the original declaration and the CID must both refer to the painted brace', () => {
  const declared = String.fromCharCode(1234);
  const source = { pageId: '1 0 R', streamId: '2 0 R', invocation: 'page:1 0 R', offset: 21, operator: 'TJ',
    fontId: '4 0 R', objectPath: [2], stringIndex: 0, operandRange: [10, 18], byteRange: [0, 2],
    sourceCode: '04D2', codeCount: 1, shape: 'left-brace', y: -750, width: 400, height: 2000, units: 1000,
    verticalAdvance: 2000, glyphId: 1234, fontProgramId: '6 0 R', embeddedFontSha256: 'a'.repeat(64),
    declared, cmapId: '7 0 R', showIndex: 1, alternate: { pageId: '1 0 R', type: 'structure-tree',
      location: { structureId: '3 0 R' }, objectPaths: [[2]], showRange: [1, 2] } };
  const check = (overrides = {}, native = declared) => validatePdfDeclarations('{', native, [{
    kind: 'TrueTypeBrace', source: { ...source, ...overrides }, text: '{', nativeRange: [0, 1], logicalRange: [0, 1] }]);
  assert.equal(braceText(source), '{');
  assert.doesNotThrow(() => check());
  assert.throws(() => check({}, 'A'));
  for (const bad of [{ showIndex: 2 }, { declared: 'x' }, { verticalAdvance: 1800 }, { glyphId: 1200 },
    { sourceCode: '04D3' }, { shape: 'right-brace' }, { objectPath: [1] }]) assert.throws(() => check(bad));
});

test('a private-use symbol alternative must reference the same glyph, object and verified character', () => {
  const source = { pageId: '1 0 R', streamId: '4 0 R', invocation: 'page:1 0 R', offset: 41, operator: 'TJ',
    fontId: '2 0 R', objectPath: [4], stringIndex: 0, operandRange: [31,39], byteRange: [0,2],
    sourceCode: '0032', codeCount: 1, cmapId: '7 0 R' };
  const symbol = { baseFont: 'ABCDEF+Wingdings-Regular', glyphId: 50, fontProgramId: '8 0 R',
    embeddedFontSha256: 'b'.repeat(64), showIndex: 2, text: '\uf06c',
    source: { pageId: source.pageId, type: 'structure-tree', location: { structureId: '6 0 R' },
      objectPaths: [[4]], showRange: [2, 3] } };
  const check = (update, native = '⚫') => validatePdfDeclarations('⚫', native, [{
    kind: 'ToUnicode', source: { ...source, symbol: { ...symbol, ...update } }, text: '⚫', nativeRange: [0, 1], logicalRange: [0, 1] }]);
  assert.equal(equivalentSymbol(source, symbol), '⚫');
  assert.doesNotThrow(() => check({}));
  for (const overrides of [{ glyphId: 72 }, { baseFont: 'Arial' }, { text: '\uf021' }, { showIndex: 0 },
    { text: '◉' }, { source: { ...symbol.source, objectPaths: [[2]] } }]) assert.throws(() => check(overrides));
  assert.throws(() => check({}, '•'));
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
