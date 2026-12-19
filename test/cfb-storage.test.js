import assert from 'node:assert/strict';
import test from 'node:test';
import { openCfb } from '../dist/cfb/cfb-file.js';
import { compoundFile, END, ROOT, STORAGE } from './cfb-fixture.js';
import { docBookmarkFixture } from './doc-bookmark-fixture.js';

test('packaging a native substorage preserves nested streams and class IDs without parent or sibling data', () => {
  const { bytes, extra, native } = docBookmarkFixture({ nestedEquation: true });
  Buffer.from('0709020000000000c000000000000046', 'hex').copy(bytes, 1024 + 5 * 128 + 80);
  const parent = openCfb(bytes);
  try {
    const path = 'ObjectPool/_700';
    assert.equal(parent.storageBytes('WordDocument', bytes.length), undefined);
    assert.throws(() => parent.storageBytes(path, 4096), { code: 'DOCUMENT_TOO_LARGE' });
    const packed = parent.storageBytes(path, bytes.length);
    assert.deepEqual(packed, parent.storageBytes(['ObjectPool', '_700'], packed.length));
    const child = openCfb(packed);
    try {
      assert.deepEqual(child.warnings, []);
      assert.equal(child.rootClsid, '00020907-0000-0000-C000-000000000046');
      assert.equal(child.entry('WordDocument'), undefined);
      assert.equal(child.entry('0Table'), undefined);
      assert.deepEqual(child.stream('Aux/Equation Native').read(0, extra.length), extra);
      assert.deepEqual(child.stream('Equation Native').read(0, native.length), native);
    } finally { child.close(); }
  } finally { parent.close(); }
});

test('a child mini-stream is rebuilt from the selected bytes only, including an empty entry', () => {
  const prefix = compoundFile([
    { name: 'Root Entry', type: ROOT, child: 1, start: 4, streamSize: 192 },
    { name: 'Storage', type: STORAGE, child: 2, right: 4 },
    { name: 'Data', start: 1, streamSize: 75, right: 3 },
    { name: 'Empty', start: END }, { name: 'Outside', start: 0, streamSize: 31 },
  ]);
  prefix.writeUInt32LE(3, 60);
  prefix.writeUInt32LE(1, 64);
  for (const id of [3, 4]) prefix.writeUInt32LE(END, 512 + id * 4);
  const miniFat = Buffer.alloc(512, 0xff), mini = Buffer.alloc(512, 0xaa);
  miniFat.writeUInt32LE(END);
  miniFat.writeUInt32LE(2, 4);
  miniFat.writeUInt32LE(END, 8);
  mini.fill(0x21, 64, 64 + 75);
  const parent = openCfb(Buffer.concat([prefix, miniFat, mini]));
  try {
    const packed = parent.storageBytes('Storage', 8192);
    assert.equal(packed.includes(Buffer.alloc(8, 0xaa)), false);
    const child = openCfb(packed);
    try {
      assert.deepEqual(child.warnings, []);
      assert.equal(child.entry('Outside'), undefined);
      assert.equal(child.stream('Empty').size, 0);
      assert.deepEqual(child.stream('Data').read(0, 75), Buffer.alloc(75, 0x21));
    } finally { child.close(); }
  } finally { parent.close(); }
});

test('a large substorage keeps all sectors beyond the header DIFAT capacity', () => {
  const size = 8 * 1024 * 1024 + 7;
  const { bytes, nativeStream, fatWrite, offset } = docBookmarkFixture({ sectors: 17000 });
  const { start } = nativeStream, count = Math.ceil(size / 512);
  bytes.writeUInt32LE(size, 1024 + 6 * 128 + 120);
  for (let i = 0; i < count; i++) fatWrite(start + i, i + 1 < count ? start + i + 1 : END);
  bytes.write('EndHere', offset(start) + size - 7);
  const parent = openCfb(bytes);
  try {
    const packed = parent.storageBytes('ObjectPool/_700', bytes.length);
    assert.equal(packed.readUInt32LE(72), 1);
    const child = openCfb(packed);
    try {
      assert.deepEqual(child.warnings, []);
      const stream = child.stream('Equation Native');
      assert.equal(stream.size, size);
      assert.equal(stream.read(size - 7, 7).toString(), 'EndHere');
    } finally { child.close(); }
  } finally { parent.close(); }
});
