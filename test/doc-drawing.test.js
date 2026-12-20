import assert from 'node:assert/strict';
import test from 'node:test';
import { artBuffer, artRecord, binaryArtProperties } from '../dist/office/binary-art.js';
import { docDiagram } from '../dist/doc/doc-drawing-geometry.js';
import { drawingPath, pathText } from '../dist/doc/doc-drawing-path.js';
import { renderDocDiagram } from '../dist/doc/doc-drawing-render.js';
import { diagramCaption } from '../dist/word/word-projection-model.js';
import { isPngOf } from '../dist/office/office-static-png.js';
import { officeArtRecord } from './doc-fields-fixture.js';

function array(width, ...values) {
  const packed = width === 0xfff0 ? 4 : width;
  const unit = width === 8 ? 4 : 2;
  const count = values.length * unit / packed;
  const data = Buffer.alloc(6 + values.length * unit);
  data.writeUInt16LE(count);
  data.writeUInt16LE(count + 1, 2);
  data.writeUInt16LE(width, 4);
  values.forEach((v, i) => data.writeUIntLE(v, 6 + unit * i, unit));
  return data;
}

function properties(vertices, segments, size = vertices.length) {
  const header = Buffer.alloc(18);
  const name = Buffer.from('Axis\0', 'utf16le');
  for (const [i, [id, n]] of [[0x145, size], [0x146, segments.length], [0x380, name.length]].entries()) {
    header.writeUInt16LE(0x8000 | id, i * 6);
    header.writeUInt32LE(n, i * 6 + 2);
  }
  const stream = artBuffer(officeArtRecord(0xf00b, 3, 3, Buffer.concat([header, vertices, segments, name])));
  const props = binaryArtProperties(stream, [artRecord(stream, 0)], true);
  props.values.set(0x142, 200).set(0x143, 100);
  return props;
}

test('OfficeArt counts the actual packed point records and preserves following complex properties', () => {
  const path = array(2, 0x4000, 0xac00, 1, 0xac00, 1, 0x6001, 0x8000);
  for (const [width, difference] of [[0xfff0, 6], [0xfff0, 0], [8, 0]]) {
    const points = array(width, 0, 0, 50, 30, 200, 100);
    const props = properties(points, path, points.length - difference);
    assert.equal(props.strings.get(0x380), 'Axis');
    const commands = drawingPath(props, [80, 10, 40, 60]);
    assert.deepEqual(commands, [['M', 80, 10], ['L', 70, 25], ['L', 40, 60], ['Z']]);
    assert.equal(pathText(commands, 2), 'M80,10 L70,25 L40,60 Z');
  }
});

test('freeforms require an exact vertex partition and reject bad array headers, guides and unknown operations', () => {
  const points = array(8, 0, 0, 30, 40, 140, 20, 200, 80), target = [0, 0, 200, 100];
  const curve = array(2, 0x4000, 0xad00, 0x2001, 0xac00, 0x8000);
  const props = properties(points, curve);
  assert.equal(pathText(drawingPath(props, target), 3), 'M0,0 C30,40,140,20,200,80');
  for (const invalid of [
    [0x4000, 2, 0x8000], [0x4000, 4, 0x8000], [0x4000, 0x2001], [0x4000, 3, 0x8000, 0x8000],
    [0x4000, 0xac01, 3, 0x8000], [0x4000, 0xa100, 3, 0x8000], [0x4000, 0x6001, 3, 0x8000],
    [0x4000, 0x2002, 0x8000], [0x4001, 3, 0x8000], [3, 0x8000],
  ]) assert.equal(drawingPath(properties(points, array(2, ...invalid)), target), undefined);
  const unallocated = Buffer.from(points), wrongWidth = Buffer.from(points);
  unallocated.writeUInt16LE(1, 2);
  wrongWidth.writeUInt16LE(1, 4);
  for (const invalid of [points.subarray(0, -1), unallocated, wrongWidth]) {
    assert.equal(drawingPath(properties(invalid, curve), target), undefined);
  }
  const guide = Buffer.from(points);
  guide.writeUInt32LE(0x80000001, 6);
  assert.equal(drawingPath(properties(guide, curve), target), undefined);
  assert.equal(drawingPath(properties(points, curve, 0xffffffff), target), undefined);
  assert.equal(drawingPath({ ...props, values: new Map(), segments: undefined }, target).at(-1)[0], 'Z');
});

const shape = { flags: 0xa02, type: 20, props: { values: new Map() }, group: 10, bounds: [10, 0, 100, 20] };
const root = { ...shape, type: 0, flags: 0x201, id: 10, frame: [0, 0, 100, 100] };
const line = { ...shape, id: 11, flags: 0xa42 };
const box = { ...shape, id: 12, type: 202, textBox: 'textboxes/1', bounds: [20, 30, 80, 90] };

test('the schematic shares source ancestry and excludes hidden shapes without silently dropping visible members', () => {
  const build = extra => docDiagram([0, 0, 600, 500], [root, line, box, ...extra]);
  assert.deepEqual(build([{ ...box, id: 13, hidden: true }]).items.map(s => s.bounds), [[600, 0, 60, 100], [120, 150, 480, 450]]);
  assert.deepEqual(build([]).items[1].textInsets, [144, 72, 144, 72]);
  for (const bad of [box, { ...box, id: 13, group: 12 }, { ...box, id: 13, type: 75 },
    { ...shape, id: 13, type: 0 }, { ...shape, id: 13, type: 122 }, { ...shape, id: 13, flags: 0xa00 },
    { ...shape, id: 13, props: { ...shape.props, invalidGeometry: true } }]) assert.equal(build([bad]), undefined);
});

test('source captions keep chemical subscripts and literal comparison signs, with a bounded raster', async () => {
  const diagram = docDiagram([0, 0, 600, 500], [root, line, box]);
  const text = diagramCaption('##### Na<sub>2</sub>CO_{3}\na<b<c');
  assert.equal(text, 'Na_{2}CO_{3}\na<b<c');
  const data = { diagram, width: 300, height: 250, labels: new Map([[12, text]]), pictures: new Map() };
  assert.ok(isPngOf(await renderDocDiagram(data, 100000, 1000000), 300, 250));
  await assert.rejects(renderDocDiagram(data, 100, 10000), { code: 'DOCUMENT_TOO_LARGE' });
  await assert.rejects(renderDocDiagram(data, 100000, 10), { code: 'DOCUMENT_TOO_LARGE' });
  const invalid = new Map([[12, { image: Buffer.of(1), width: 1, height: 1 }]]);
  await assert.rejects(renderDocDiagram({ ...data, pictures: invalid }, 100000, 1000000),
    { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
});
