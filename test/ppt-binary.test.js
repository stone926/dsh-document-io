import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { DEFAULT_CONFIG } from '../dist/config.js';
import { wmfEquationReading } from '../dist/office/office-wmf-reading.js';
import { parseBinaryPresentation } from '../dist/pptx/ppt-binary-parser.js';
import { positionMath } from '../dist/pptx/pptx-positioned-math.js';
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
    { binaryBox: [0, 0, 100, 30], text: { text: 'Compare   and    .', prov: [{}], sourceObject: 'label' } },
    { binaryBox: [66, 5, 86, 31], formula: { text: 'Y', prov: [{}], sourceObject: 'second', previewText: true } },
    { binaryBox: [20, 5, 50, 30], formula: { text: 'X', prov: [{}], sourceObject: 'first' } },
  ];
  const [block, more] = positionMath(setup());
  assert.equal(more, undefined);
  assert.equal(block.text.readingText, 'Compare X and Y .');
  assert.equal(block.text.previewText, true);
  assert.deepEqual(block.text.prov[0].readingPosition.formulas.map(x => x.sourceObject), ['first', 'second']);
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
