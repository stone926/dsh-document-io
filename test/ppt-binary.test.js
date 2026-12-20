import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { DEFAULT_CONFIG } from '../dist/config.js';
import { framedOfficeArtWmf } from '../dist/office/office-metafile-blip.js';
import { validatePlaceableWmf, visitWmf } from '../dist/office/office-metafile.js';
import { blueEmf } from './office-image-fixtures.js';
import { wmfEquationReading, wmfMathType, wmfPictureFormula } from '../dist/office/office-wmf-reading.js';
import { parseBinaryPresentation } from '../dist/pptx/ppt-binary-parser.js';
import { originalPptOleMathText } from '../dist/pptx/pptx-ppt-source-ole.js';
import { pptNumbering } from '../dist/pptx/ppt-binary-numbering.js';
import { binaryParagraphs } from '../dist/pptx/ppt-binary-text.js';
import { readPptTextRuns } from '../dist/pptx/legacy-ppt-text-style.js';
import { orderSlideBlocks, positionMath } from '../dist/pptx/pptx-positioned-math.js';
import { binaryConnections, binaryTables } from '../dist/pptx/ppt-binary-shapes.js';

test('native PPT maps the selected slide and its own speaker notes', async t => {
  const out = await mkdtemp(join(tmpdir(), 'read-ppt-'));
  t.after(() => rm(out, { recursive: true, force: true }));
  const file = fileURLToPath(new URL('fixtures/office/basic_test_ppt_file.ppt', import.meta.url));
  const result = await parseBinaryPresentation(file, out, DEFAULT_CONFIG, 'v', { start: 1 });
  assert.equal(result.pageCount, 2);
  assert.equal(result.format, 'ppt');
  assert.equal(result.page, 1);
  assert.equal(result.coverage.notes, 'extracted');
  const text = await readFile(join(out, result.artifacts.view), 'utf8');
  assert.match(text, /# This is a test title/);
  assert.match(text, /\[notes\]/);
  assert.doesNotMatch(text, /\[Slide 2\]/);
});

test('PPT trims ordinary formula spacing while preserving a terminal control space', () => {
  const value = text => originalPptOleMathText({ status: 'decoded', text, evidence: {} }).text;
  assert.equal(value('\\bigcup_{x\\in A} '), '\\bigcup_{x\\in A}');
  assert.equal(value('\\text{由于}\\ '), '\\text{由于}\\ ');
});

function wmf(records) {
  const parts = [...records, [0]].map(([type, ...values]) => {
    const bytes = Buffer.alloc(6 + 2 * values.length);
    bytes.writeUInt32LE(bytes.length / 2);
    bytes.writeUInt16LE(type, 4);
    values.forEach((n, i) => bytes.writeUInt16LE(n & 65535, 6 + i * 2));
    return bytes;
  });
  const data = Buffer.concat([Buffer.from('010009000003000000000200000000000000', 'hex'), ...parts]);
  data.writeUInt32LE(data.length / 2, 6);
  data.writeUInt32LE(Math.max(...parts.map(p => p.length)) / 2, 12);
  return data;
}
const header = [[0x231, 0, 0], [0x20b, 0, 0], [0x20c, 100, 200],
  [0x626, 15, 8, 0x614d, 0x6874, 0x7954, 0x6570], [0x12e, 24]];
const font = size => [0x2fb, -size, 0, 0, 0, 400, 0, 0, 0, 0, 0x7241, 0x6169, 0x006c];

test('saved WMF math requires explicit text, baseline and glyph evidence', () => {
  const records = [...header, font(30), font(17), [0x12d, 1], [0xa32, 63, 50, 1, 0, 49],
    [0x12d, 0], [0xa32, 55, 25, 1, 0, 71]];
  assert.equal(wmfEquationReading(wmf(records)).text, 'G<sub>1</sub>');
  assert.equal(wmfEquationReading(wmf(header)).blank, true);
  for (const extra of [[0x213, 50, 50], [0xa32, 50, 20, 1, 16, 70],
    [0xa32, 50, 25, 1, 0, 72], [0xa32, 75, 75, 1, 0, 67]]) {
    assert.equal(wmfEquationReading(wmf([...records, extra])), undefined);
  }
  assert.equal(wmfEquationReading(wmf(records.filter(r => r[0] !== 0x626))), undefined);
  assert.equal(wmfEquationReading(wmf(records).subarray(0, -2)), undefined);
});

test('equation placement uses a one-to-one set of non-overlapping boxes and source gaps', () => {
  const setup = () => [
    { binaryBox: [0, 0, 100, 30], text: { text: 'Compare   and    .', content_layer: 'body', prov: [{}], sourceObject: 'label' } },
    { binaryBox: [66, 5, 86, 31], formula: { text: 'Y', content_layer: 'body', prov: [{}], sourceObject: 'second', previewText: true } },
    { binaryBox: [20, 5, 50, 30], formula: { text: 'X', content_layer: 'body', prov: [{}], sourceObject: 'first' } },
  ];
  const [block, more] = positionMath(setup());
  assert.equal(more, undefined);
  assert.equal(block.text.readingText, 'Compare X and Y.');
  assert.equal(block.text.previewText, true);
  assert.deepEqual(block.text.prov[0].readingPosition.formulas.map(x => x.sourceObject), ['first', 'second']);
  const hidden = setup();
  hidden[2].formula.content_layer = 'hidden';
  assert.equal(positionMath(hidden).length, 3);
  assert.equal(hidden[0].text.readingText, undefined);
  for (const left of [43, -10]) {
    const choices = setup();
    choices[1].binaryBox[0] = left;
    assert.equal(positionMath(choices).length, 3);
    assert.equal(choices[0].text.readingText, undefined);
  }
});

test('only tagged tiled groups become tables and unattached lines do not generate a graph', () => {
  const shape = (id, x, y) => ({ id, type: 1, parent: 1, box: [x, y, x + 100000, y + 100000], source: 's' + id, props: { values: new Map() } });
  const group = { ...shape(10, 0, 0), flags: 1, parent: undefined };
  const shapes = [group, shape(1, 0, 0), shape(2, 100000, 0), shape(3, 0, 100000), shape(4, 100000, 100000)];
  const labels = new Map([[1, 'x'], [2, '1'], [3, 'y'], [4, '4']]);
  assert.deepEqual(binaryTables(shapes, labels, 1), []);
  group.props.values.set(0x39f, 1);
  const [{ table }] = binaryTables(shapes, labels, 1);
  assert.deepEqual(table.data.table_cells.map(c => c.text), ['x', '1', 'y', '4']);
  const rule = Buffer.alloc(24, 0xff);
  rule.writeUInt32LE(4, 12);
  assert.equal(binaryConnections(shapes, [rule], labels), undefined);
  rule.writeUInt32LE(1, 4);
  rule.writeUInt32LE(2, 8);
  assert.equal(binaryConnections(shapes, [rule], labels).edges.length, 1);
});

function comment(payload) {
  const data = payload.length % 2 ? Buffer.concat([payload, Buffer.of(0)]) : payload;
  return [0x626, 15, payload.length, ...Array.from({ length: data.length / 2 }, (_, i) => data.readUInt16LE(i * 2))];
}
const invalid = message => { throw new Error(message); };

test('OfficeArt framing keeps source bytes isolated and validates every record before standalone playback', () => {
  const frame = { width: 2100, height: 1050, bounds: [0, 0, 200, 100] };
  const saved = wmf([[0x103, 8], [0x20b, 100, 0], [0x20c, -100, 200], [0x41b, 90, 190, 10, 10]]);
  const original = Buffer.concat([saved, Buffer.from('unrelated')]);
  original.writeUInt32LE(12, 12);
  const source = Buffer.from(original);
  const result = framedOfficeArtWmf(original, frame);
  assert.deepEqual(original, source);
  assert.equal(result.details.trailingBytes, 9);
  assert.equal(result.details.actualMaximumWords, 7);
  assert.equal(validatePlaceableWmf(result.data, invalid), saved.length + 22);
  assert.equal(result.data.includes(Buffer.from('unrelated')), false);
  assert.throws(() => visitWmf(source, 0, invalid));
  assert.equal(framedOfficeArtWmf(original, { ...frame, height: 2000 }), undefined);
  assert.equal(framedOfficeArtWmf(wmf([[0x626, 3, 0]]), frame), undefined);
  const invalidRecord = Buffer.from(saved);
  invalidRecord.writeUInt32LE(100, 18);
  assert.equal(framedOfficeArtWmf(invalidRecord, frame), undefined);
});

test('enhanced metafile comments require consecutive complete chunks, a checksum and an independently valid EMF', () => {
  const frame = { width: 1000, height: 600, bounds: [0, 0, 100, 60] };
  const wrap = (emf, corrupt = false) => {
    let xor = 0xffff;
    for (let i = 0; i < emf.length; i += 2) xor ^= emf.readUInt16LE(i);
    const chunks = [emf.subarray(0, 72), emf.subarray(72)];
    return chunks.map((data, i) => {
      const header = Buffer.alloc(34);
      header.write('WMFC');
      header.writeUInt32LE(1, 4);
      header.writeUInt32LE(0x10000, 8);
      header.writeUInt16LE(i ? 0 : xor ^ Number(corrupt), 12);
      header.writeUInt32LE(2, 18);
      header.writeUInt32LE(data.length, 22);
      header.writeUInt32LE(i ? 0 : chunks[1].length, 26);
      header.writeUInt32LE(emf.length, 30);
      return comment(Buffer.concat([header, data]));
    });
  };
  const data = blueEmf(), parts = wrap(data);
  const result = framedOfficeArtWmf(wmf(parts), frame);
  assert.deepEqual(result.data, data);
  assert.equal(result.details.integrity, 'emf-xor-complement');
  const balanced = wmf(parts);
  const offset = 18 + 22;
  balanced.writeUInt16LE(0, offset);
  let wordSum = 0;
  for (let at = 0; at < balanced.length; at += 2) wordSum += balanced.readUInt16LE(at);
  balanced.writeUInt16LE((-wordSum) & 0xffff, offset);
  const recovered = framedOfficeArtWmf(balanced, frame);
  assert.equal(recovered.details.integrity, 'wmf-word-sum-zero');
  assert.deepEqual(recovered.data, data);
  balanced[offset] ^= 1;
  assert.equal(framedOfficeArtWmf(balanced, frame), undefined);
  const bad = Buffer.from(data);
  bad.writeUInt32LE(105, 108);
  for (const broken of [parts.slice(1), [parts[0]], [parts[0], [0x102, 0], parts[1]], wrap(data, true), wrap(bad)]) {
    assert.equal(framedOfficeArtWmf(wmf(broken), frame), undefined);
  }
});

test('WMF equation comments bind one bounded MathType or Design Science payload and reject competing or opaque data', () => {
  const data = Buffer.from([5, 1, 0, 6, 0, 0x44, 0x53, 0x4d, 0x54, 0x36, 0, 0, 1, 0, 2, 0, 0x82, 0x78, 0, 0, 0]);
  const marker = comment(Buffer.from('MathType\0\0' + '0\0'));
  const mt = comment(Buffer.concat([Buffer.from('MathTypeUU'), Buffer.of(data.length, 0), data]));
  const prefix = Buffer.alloc(18);
  prefix.write('AppsMFCC');
  prefix.writeUInt16LE(1, 8);
  prefix.writeUInt32LE(data.length, 10);
  prefix.writeUInt32LE(data.length, 14);
  const other = comment(Buffer.concat([prefix, Buffer.from('Design Science, Inc.\0'), data]));
  for (const entry of [mt, other]) {
    const bytes = wmf([marker, entry]), value = wmfMathType(bytes);
    assert.equal(value.text, '\\mathrm{x}');
    assert.deepEqual(bytes.subarray(value.offset, value.offset + value.length), data);
  }
  for (const entries of [[mt], [marker, mt, other], [marker, mt.slice(0, -1)], [marker, comment(Buffer.from('MathTypeUU'))]]) {
    assert.equal(wmfMathType(wmf(entries)), undefined);
  }
});

test('native equation overlays resolve short slots and multiple paragraphs only with unambiguous row geometry', () => {
  const text = value => ({ text: value, content_layer: 'body', sourceObject: 'shape', prov: [{}] });
  const overlay = (x, y, value) => ({ binaryBox: [x, y, x + 20, y + 20], formula: text(value) });
  const compact = { binaryBox: [0, 0, 100, 30], text: text('参数  和  的取值') };
  assert.deepEqual(positionMath([compact, overlay(64, 4, 'b'), overlay(23, 5, 'a')]), [compact]);
  assert.equal(compact.text.readingText, '参数 a 和 b 的取值');
  const tall = { binaryBox: [0, 0, 100, 90], text: text('Definition:  a sequence') };
  assert.equal(positionMath([tall, overlay(30, 55, 'n')]).length, 2);
  assert.equal(tall.text.readingText, undefined);

  const create = () => ({ binaryBox: [0, 0, 100, 72],
    paragraphs: [text('title   subtitle'), text('x      y'), text('a       b       c')] });
  const target = create();
  const entries = [overlay(18, 55, 'M'), overlay(48, 15, 'R'), overlay(50, 56, 'N')];
  assert.deepEqual(positionMath([target, ...entries]), [target]);
  const [title, first, second] = target.paragraphs;
  assert.equal(title.readingText, undefined);
  assert.equal(first.readingText, 'x R y');
  assert.equal(second.readingText, 'a M b N c');
  assert.deepEqual(second.prov[0].readingPosition.formulas.map(x => [x.start, x.end]), [[1, 8], [9, 16]]);
  for (const conflict of [overlay(22, 55, 'N'), overlay(60, 12, 'N'), overlay(50, 68, 'N')]) {
    const fresh = create();
    assert.equal(positionMath([fresh, ...entries.slice(0, 2), conflict]).length, 4);
    assert.ok(fresh.paragraphs.every(p => !p.readingText));
  }
});

test('list rows keep their own markers when named fields and operators share a text frame', () => {
  const value = (text, sourceObject = 'body') => ({ text, label: 'list_item', content_layer: 'body', sourceObject, prov: [{}] });
  const target = () => ({ binaryBox: [0, 0, 490, 160], paragraphs: [
    value('Use K and VALUE'), value('K\t      A'), value('Result'), value('R(        , A)'),
  ] });
  const create = () => [target(),
    { binaryBox: [45, 47, 91, 71], formula: value('$\\overset{p}{\\rightarrow}$', 'arrow') },
    { binaryBox: [38, 125, 86, 154], identifier: value('VALUE', 'box') }];
  const [block, extra] = positionMath(create());
  assert.equal(extra, undefined);
  const rows = block.paragraphs;
  assert.equal(rows[1].readingText, 'K $\\overset{p}{\\rightarrow}$ A');
  assert.equal(rows[3].readingText, 'R(VALUE, A)');
  assert.equal(rows[3].text, 'R(        , A)');
  assert.equal(rows[3].prov[0].readingPosition.fields[0].sourceObject, 'box');
  for (const reject of [b => b[2].identifier.text = 'VALU', b => b[2].binaryBox[3] = 215,
    b => b[0].paragraphs[3].text = 'R        , A)', b => b[2].binaryBox = [12, 8, 65, 25],
    b => b[2].binaryBox = [443, 125, 487, 154], b => b.push({ ...b[2] }), b => b[2].identifier.content_layer = 'hidden']) {
    const source = create();
    reject(source);
    assert.equal(positionMath(source).length, source.length);
    assert.ok(source[0].paragraphs.every(p => !p.readingText));
  }
});

test('a unique arrow slot in a list differs from tabbed columns or an unrelated label', () => {
  const row = text => ({ text, sourceObject: 'host', content_layer: 'body', prov: [{}], label: 'list_item' });
  const join = (source, y = 54, expression = '$\\overset{u}{\\rightarrow}$') => {
    const group = { binaryBox: [0, 0, 200, 120], paragraphs: [row('Title'), row(source), row('Last')] };
    positionMath([group, { binaryBox: [42, y, 82, y + 17], formula: row(expression) }]);
    return group.paragraphs[1].readingText;
  };
  assert.equal(join('S       T'), 'S $\\overset{u}{\\rightarrow}$ T');
  assert.equal(join('S\t\t\t\t\tT'), undefined);
  assert.equal(join('S       T', 101), undefined);
  assert.equal(join('S       T', 52, '$x$'), undefined);
});

function scheme(code, start = 1) {
  const bytes = Buffer.alloc(18);
  bytes.writeUInt32LE(0x03000000);
  bytes.writeUInt16LE(1, 4);
  bytes.writeUInt16LE(code, 6);
  bytes.writeInt16LE(start, 8);
  return bytes;
}

test('PPT numbers use consecutive run groups, including empty groups and wrap around after 16', () => {
  const count = 17, data = Buffer.alloc(10 + count * 10);
  data.writeUInt32LE(count + 1);
  for (let i = 0; i < count; i++) {
    const pos = 10 + i * 10;
    data.writeUInt32LE(i === count - 1 ? 2 : 1, pos);
    data.writeUInt32LE(0x400, pos + 4);
    data.writeUInt16LE((i % 16) << 10, pos + 8);
  }
  const runs = readPptTextRuns(data, count, 0, () => true);
  const payload = Buffer.concat([Buffer.alloc(12), ...Array.from({ length: 15 }, () => scheme(5, 3)), scheme(8)]);
  const counter = pptNumbering(payload, 2000, runs);
  assert.equal(counter(runs[0], 0, true), undefined);
  assert.deepEqual(counter(runs[1], 0, true), { label: 'iii)', record: { code: 5, start: 3, offset: 2012, value: 3 } });
  assert.equal(counter(runs[2], 0, true).label, 'iv)');
  assert.equal(counter(runs[16], 1, true).label, '(a)');
  assert.equal(counter(runs[16], 1, true).label, '(b)');
  assert.equal(counter(runs[3], 0, true).label, 'v)');
  assert.equal(counter(runs[16], 1, true).label, '(a)');
  assert.equal(counter(runs[4], 0, false), undefined);
  assert.equal(counter(runs[5], 0, true).label, 'iii)');
  const malformed = [{ pp9rt: 0 }, { pp9rt: 2 }];
  assert.equal(pptNumbering(payload, 0, malformed)(malformed[1], 0, true), undefined);
  assert.equal(pptNumbering(payload.subarray(0, -1), 0, runs), undefined);
  for (let len = 0; len < 18; len++) assert.equal(pptNumbering(scheme(3).subarray(0, len), 0, runs), undefined);
});

test('PPT color indexes distinguish explicit sRGB runs from scheme references in a paragraph group', () => {
  const text = 'A\rB\rC\rD', data = Buffer.alloc(10 + 4 * 12);
  data.writeUInt32LE(text.length + 1);
  for (const [i, rgb] of [0x030000ff, 0xff0000ff, 0xfeff0000, 0xfe000000].entries()) {
    const pos = 10 + i * 12;
    data.writeUInt32LE(2, pos);
    data.writeUInt32LE(0x40000, pos + 4);
    data.writeUInt32LE(rgb, pos + 8);
  }
  const runs = readPptTextRuns(data, text.length, 100, () => true);
  assert.deepEqual(runs.map(t => t.rgb), [undefined, undefined, '#0000FF', '#000000']);
  const rows = binaryParagraphs({ record: { offset: 0 }, runs, textType: 1, text }, new Map());
  assert.deepEqual(rows.map(t => t.accentColors), [undefined, undefined, ['#0000FF'], undefined]);
  assert.equal(readPptTextRuns(data.subarray(0, -1), text.length, 100, () => true), undefined);
});

test('PPT bullet font and explicit numbering override generic list labels without interpreting ordinary letters', () => {
  const runs = [{ start: 0, end: 3, fonts: {} }];
  const body = { text: 'a\rb', storage: 'TextCharsAtom', record: { offset: 100 }, textType: 1, runs };
  const levels = new Map([[1, new Map([[0, { bullet: true, character: 118, bulletFont: 2 }]])]]);
  const fonts = new Map([[2, { name: 'Wingdings', charset: 2 }]]);
  assert.deepEqual(binaryParagraphs(body, fonts, levels).map(r => r.marker), ['❖', '❖']);
  const counter = pptNumbering(scheme(18), 10, runs);
  assert.deepEqual(binaryParagraphs(body, fonts, levels, counter).map(r => r.marker), ['①', '②']);
  assert.equal(binaryParagraphs(body, new Map(), levels)[0].marker, 'v');
  assert.equal(binaryParagraphs(body, fonts, levels, pptNumbering(scheme(1000), 10, runs))[1].marker, '❖');
});

test('anchored equation fragments stay on their line instead of splitting continuation text into another column', () => {
  const piece = (text, box, formula = false) => {
    const item = { label: 'paragraph', content_layer: 'body', text };
    return { box, binaryBox: box, items: [item], ...(formula && { formula: item }) };
  };
  const a = piece('let', [0, 12, 62, 70]), b = piece('x', [53, 2, 120, 80], true);
  const c = piece('be the', [115, 20, 215, 75]), d = piece('estimate.', [1, 68, 105, 128]);
  const right = piece('other column', [340, 12, 455, 70]);
  const ordered = orderSlideBlocks([d, b, right, c, a]);
  assert.deepEqual(ordered, [a, b, c, d, right]);
  assert.equal(ordered[1], b);
  assert.deepEqual(orderSlideBlocks([right, d, a]), [a, d, right]);
});

test('a MathType WMF rule needs a selected solid pen, two horizontal endpoints and a unique layout', () => {
  const pen = [0x2fa, 0, 1, 0, 0, 0], select = [0x12d, 0], move = [0x214, 40, 10], line = [0x213, 40, 40];
  const glyphs = [font(40), [0x12d, 1], [0xa32, 24, 15, 1, 0, 97], [0xa32, 80, 15, 1, 0, 98]];
  const frame = (...parts) => wmf([...header, ...parts, ...glyphs]);
  const valid = frame(pen, select, move, line);
  assert.equal(wmfEquationReading(valid), undefined);
  const read = wmfEquationReading(valid, true);
  assert.equal(read.text, '$\\frac{a}{b}$');
  assert.equal(read.rules[0].y, 40);
  assert.equal(read.layout, true);
  const marker = [0x626, 15, 12, 0x614d, 0x6874, 0x7954, 0x6570, 0, 0];
  const picture = wmf([...header.slice(0, 3), marker, ...header.slice(4), pen, select, move, line, ...glyphs]);
  assert.equal(wmfPictureFormula(picture, 'original').text, '\\frac{a}{b}');
  for (const operations of [
    [pen, move, line], [pen, select, move], [pen, select, move, [0x213, 39, 40]], [pen, select, move, line, move, line],
    [pen, select, move, line, [0x20b, 0, 0]], [[0x2fa, 1, 1, 0, 0, 0], select, move, line],
  ]) assert.equal(wmfEquationReading(frame(...operations), true), undefined);
});

test('MathType WMF follows selected pen widths for an inner fraction and one complete radical path', () => {
  const pen = width => [0x2fa, 0, width, 0, 0, 0];
  const select = id => [0x12d, id];
  const stroke = (a, b, c, d) => [[0x214, b, a], [0x213, d, c]];
  const char = (x, y, c) => [0xa32, y, x, 1, 0, c.charCodeAt(0)];
  const group = [
    pen(1), select(0), ...stroke(130, 90, 190, 90),
    pen(2), select(1), ...stroke(30, 278, 45, 270),
    pen(4), select(2), ...stroke(45, 271, 65, 304),
    select(1), ...stroke(66, 304, 90, 215), ...stroke(90, 215, 155, 215),
    ...stroke(0, 200, 200, 200),
  ];
  const preview = records => wmfEquationReading(wmf([...header, ...records, font(100), select(3),
    char(7, 115, 'd'), char(70, 115, '+'), char(144, 50, 'a'), char(144, 185, 'b'), char(98, 300, 'Z')]), true);
  const recovered = preview(group);
  assert.equal(recovered.text, '$\\frac{d+\\frac{a}{b}}{\\sqrt{Z}}$');
  assert.equal(recovered.rules.length, 6);
  assert.equal(recovered.rules[2].endY, 304);
  assert.equal(recovered.rules[2].width, 4);
  for (const invalid of [
    group.with(9, select(7)), group.with(9, select(0)), group.with(8, pen(3)),
    group.with(10, [0x214, 279, 45]), group.with(13, [0x214, 304, 57]),
    group.with(16, [0x213, 215, 96]), group.with(3, [0x213, 90, 220]),
    [...group, ...stroke(10, 79, 25, 74)], group.filter((_, i) => i < 6 || i > 7),
  ]) assert.equal(preview(invalid), undefined);
});
