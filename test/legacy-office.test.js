import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { openCfb } from '../dist/cfb-file.js';
import { legacyOfficeOperation } from '../dist/legacy-office.js';
import { compoundFile, END, ROOT, rootWith } from './cfb-fixture.js';

const config = { maxInputBytes: 100 * 1024 ** 2, maxWorkbookSheets: 256, maxDocumentPages: 200 };
const hash = data => createHash('sha256').update(data).digest('hex');

const words = (...values) => {
  const data = Buffer.alloc(values.length * 2);
  values.forEach((value, index) => data.writeUInt16LE(value, index * 2));
  return data;
};
const ints = (...values) => {
  const data = Buffer.alloc(values.length * 4);
  values.forEach((value, index) => data.writeUInt32LE(value, index * 4));
  return data;
};
const biff = (kind, payload = Buffer.alloc(0)) => Buffer.concat([words(kind, payload.length), payload]);
const ppt = (kind, body = Buffer.alloc(0), flags = 0) => Buffer.concat([words(flags, kind), ints(body.length), body]);

function miniContainer(streams) {
  const miniFat = Buffer.alloc(512, 0xff);
  const data = [];
  let next = 0;
  const entries = rootWith(...streams.map(([name, bytes]) => {
    const size = Math.ceil(bytes.length / 64);
    const start = size ? next : END;
    for (let index = 0; index < size; index++) {
      miniFat.writeUInt32LE(index + 1 < size ? next + 1 : END, next * 4);
      ++next;
    }
    const buffer = Buffer.alloc(size * 64);
    bytes.copy(buffer);
    data.push(buffer);
    return { name, start, streamSize: bytes.length };
  }));
  const root = Buffer.concat(data);
  return compoundFile(entries.map(entry => entry.type === ROOT ? {
    ...entry, start: 3, streamSize: root.length,
  } : entry), { change: (file, { table }) => {
    file.writeUInt32LE(2, 60);
    file.writeUInt32LE(1, 64);
    file.writeUInt32LE(END, table + 2 * 4);
    const sectors = Math.ceil(root.length / 512);
    for (let index = 0; index < sectors; index++) {
      file.writeUInt32LE(index + 1 < sectors ? 4 + index : END, table + (3 + index) * 4);
    }
    const rootStorage = Buffer.alloc(sectors * 512);
    root.copy(rootStorage);
    return Buffer.concat([file, miniFat, rootStorage]);
  } });
}

function regularContainer() {
  const payload = Buffer.alloc(9 * 512);
  for (let index = 0; index < 9; index++) payload.fill(index, index * 512, (index + 1) * 512);
  const ids = [3, 2, 4, 5, 6, 7, 8, 9, 10];
  const data = Buffer.alloc(payload.length);
  return compoundFile(rootWith({ name: 'Contents', start: 3, streamSize: 4097 }).map(entry => entry.type === ROOT ? {
    ...entry, start: END,
  } : entry), { change: (file, { table }) => {
    ids.forEach((id, index) => {
      file.writeUInt32LE(ids[index + 1] ?? END, table + 4 * id);
      payload.copy(data, (id - 2) * 512, index * 512, (index + 1) * 512);
    });
    return Buffer.concat([file, data]);
  } });
}

async function temp(t, bytes, name) {
  const root = await mkdtemp(join(tmpdir(), 'docio-legacy-office-'));
  t.after(() => rm(root, { recursive: true, force: true }));
  const source = join(root, name);
  await writeFile(source, bytes);
  return { root, source };
}

test('legacy metadata inspects the three pinned binary formats and keeps original stream bytes', async () => {
  for (const [name, format] of [['simple.doc', 'doc'], ['SimpleWithFormula.xls', 'xls'], ['basic_test_ppt_file.ppt', 'ppt']]) {
    const file = fileURLToPath(new URL(`./fixtures/office/${name}`, import.meta.url));
    const before = await readFile(file);
    const result = await legacyOfficeOperation('inspect', file, format, undefined, config, true);
    assert.equal(result.format, format);
    assert.equal(result.locationKind, 'normalized-structural');
    if (format === 'ppt') {
      assert.equal(result.slideCount, 2);
      assert.equal(result.pageMapping, 'source-order-verified');
      assert.deepEqual(result.hiddenSlides, []);
      const preparation = await legacyOfficeOperation('prepare_slide_pdf', file, format, undefined, config, false);
      assert.equal(preparation.sourceSha256, hash(before));
      assert.equal(preparation.artifacts, undefined);
    }
    assert.deepEqual(await readFile(file), before);
  }
});

test('CFB random stream access follows fragmented regular chains and mini streams', async t => {
  const regular = regularContainer();
  const { source } = await temp(t, regular, 'ole.cfb');
  const file = openCfb(source, { writable: true });
  try {
    const entry = file.entry('contents');
    const stream = file.stream(entry);
    assert.equal(stream.size, 4097);
    assert.deepEqual(stream.read(510, 8), Buffer.from([0, 0, 1, 1, 1, 1, 1, 1]));
    stream.write(510, Buffer.from([8, 7, 6, 5]));
    assert.deepEqual(stream.read(510, 8), Buffer.from([8, 7, 6, 5, 1, 1, 1, 1]));
    assert.throws(() => stream.read(4096, 2), RangeError);
  } finally {
    file.close();
  }
  const saved = await readFile(source);
  assert.deepEqual(saved.subarray(4 * 512 + 510, 5 * 512), Buffer.from([8, 7]));
  assert.deepEqual(saved.subarray(3 * 512, 3 * 512 + 2), Buffer.from([6, 5]));
  const mini = openCfb(miniContainer([['\u0001Ole', Buffer.alloc(129, 0x79)], ['Empty', Buffer.alloc(0)]]));
  try {
    assert.equal(mini.entry(['\u0001ole']).name, '\u0001Ole');
    assert.deepEqual(mini.stream('\u0001Ole').read(63, 66), Buffer.alloc(66, 0x79));
    assert.deepEqual(mini.stream('empty').read(0, 0), Buffer.alloc(0));
  } finally {
    mini.close();
  }
});

test('legacy padding copies only provably unused bytes and hashes exact source and output bytes', async t => {
  const raw = miniContainer([['Workbook', Buffer.concat([biff(0x0809, words(0x600, 5)), biff(0x000a)])]]);
  const bytes = raw.subarray(0, raw.length - 1);
  const { source, root } = await temp(t, bytes, 'source.xls');
  const output = join(root, 'output');
  await assert.rejects(legacyOfficeOperation('inspect', source, 'xls', undefined, config, true),
    { reason: 'legacy-container-alignment-invalid' });
  const proof = await legacyOfficeOperation('prepare_legacy', source, 'xls', output, config, true);
  assert.deepEqual(proof, { format: 'xls', modified: true, paddingBytes: 1, sourceSha256: hash(bytes),
    preparedSha256: hash(raw), artifacts: { source: 'prepared.xls' } });
  const prepared = join(output, proof.artifacts.source);
  assert.deepEqual(await readFile(prepared), raw);
  const again = await legacyOfficeOperation('prepare_legacy', prepared, 'xls', undefined, config, true);
  assert.equal(again.modified, false);
  assert.equal(again.preparedSha256, proof.preparedSha256);
  assert.equal((await legacyOfficeOperation('inspect', prepared, 'xls', undefined, config, false)).format, 'xls');
  assert.deepEqual(await readFile(source), bytes);
  await assert.rejects(legacyOfficeOperation('prepare_legacy', source, 'xls', join(root, 'budget'),
    { ...config, maxInputBytes: bytes.length }, true), { code: 'DOCUMENT_TOO_LARGE' });
});

test('legacy padding rejects aliased allocations, cycles and partial live data', () => {
  const full = miniContainer([['Workbook', Buffer.alloc(64)], ['Other', Buffer.alloc(64)]]);
  const partial = full.subarray(0, full.length - 1);
  const rejects = bytes => assert.throws(() => openCfb(bytes, { mode: 'padding' }),
    { code: 'DOCUMENT_CORRUPT', reason: 'legacy-container-padding-unproven' });
  for (const [offset, value] of [[1536, 0], [1024 + 2 * 128 + 116, 0], [512 + 12, 3], [512 + 16, END], [48, 3]]) {
    const changed = Buffer.from(partial);
    changed.writeUInt32LE(value, offset);
    rejects(changed);
  }
  rejects(partial.subarray(0, 2048 + 127));
  const regular = regularContainer();
  const clean = openCfb(regular.subarray(0, 1024 + 512 + 8 * 512 + 1), { mode: 'padding' });
  assert.equal(clean.tailPaddingBytes, 511);
  clean.close();
});

function workbook(version, nameBytes, { codepage, state = 2, wide = false, kind = 0 } = {}) {
  const bof = biff(0x0809, words(version, 5));
  const encoding = codepage ? biff(0x0042, words(codepage)) : Buffer.alloc(0);
  const sheet = Buffer.concat([ints(0), Buffer.from([state, kind, nameBytes.length / (wide ? 2 : 1)]),
    version === 0x0600 ? Buffer.from([Number(wide)]) : Buffer.alloc(0), nameBytes]);
  const end = biff(0x000a);
  sheet.writeUInt32LE(bof.length + encoding.length + 4 + sheet.length + end.length, 0);
  return Buffer.concat([bof, encoding, biff(0x0085, sheet), end, biff(0x0809, words(version, kind ? 0x0020 : 0x0010)), end]);
}

test('BIFF sheet evidence preserves legacy codepages, Unicode names, chart type, and visibility', async t => {
  const checks = [
    [0x0500, 'Тест', Buffer.from('d2e5f1f2', 'hex'), { codepage: 1251 }, 'veryHidden', 'worksheet'],
    [0x0500, '工作表', Buffer.from('b9a4d7f7b1ed', 'hex'), { codepage: 936, state: 1 }, 'hidden', 'worksheet'],
    [0x0600, '财务', Buffer.from('财务', 'utf16le'), { wide: true, state: 0 }, 'visible', 'worksheet'],
    [0x0600, 'é', Buffer.from('e9', 'hex'), { kind: 2 }, 'veryHidden', 'other'],
  ];
  for (const [index, [version, name, bytes, opts, state, type]] of checks.entries()) {
    const { source } = await temp(t, miniContainer([['Workbook', workbook(version, bytes, opts)]]), `sheet-${index}.xls`);
    const out = await legacyOfficeOperation('inspect', source, 'xls', undefined, config, true, { sheet: name });
    assert.deepEqual(out.worksheet, { name, order: 1, state, type });
    const missing = await legacyOfficeOperation('inspect', source, 'xls', undefined, config, true, { sheet: 'missing' });
    assert.equal(missing.worksheet, null);
  }
});

function hiddenPresentation() {
  const slide = hidden => ppt(0x03ee, ppt(0x03f9, Buffer.concat([Buffer.alloc(10), words(Number(hidden) * 4), Buffer.alloc(4)])), 0xf);
  const doc = entries => ppt(0x03e8, ppt(0x0ff0, Buffer.concat(entries.map(([id, slide]) =>
    ppt(0x03f3, ints(id, 0, 0, slide, 0)))), 0xf), 0xf);
  const persist = entries => ppt(0x1772, Buffer.concat(entries.map(([id, offset]) => ints(0x100000 + id, offset))));
  const edit = (previous, directory) => ppt(0x0ff5, ints(0, 0, previous, directory, 1, 0, 0));
  const records = [];
  let cursor = 0;
  const add = value => { records.push(value); cursor += value.length; return cursor - value.length; };
  const firstSlide = add(slide(true));
  const secondSlide = add(slide(false));
  const initial = add(doc([[2, 101], [3, 102]]));
  const initialDirectory = add(persist([[1, initial], [2, firstSlide], [3, secondSlide]]));
  const initialEdit = add(edit(0, initialDirectory));
  const liveSecond = add(slide(true));
  const liveDoc = add(doc([[3, 102]]));
  const liveDirectory = add(persist([[1, liveDoc], [3, liveSecond]]));
  const liveEdit = add(edit(initialEdit, liveDirectory));
  return miniContainer([['PowerPoint Document', Buffer.concat(records)], ['Current User', ppt(0x0ff6, ints(20, 0xe391c05f, liveEdit, 0, 0))]]);
}

test('PPT render prep changes only the latest live hidden-slide flag and keeps source page IDs', async t => {
  const bytes = hiddenPresentation();
  const { source, root } = await temp(t, bytes, 'hidden.ppt');
  const before = await legacyOfficeOperation('inspect', source, 'ppt', undefined, config, true);
  assert.deepEqual(before.sourceSlideOrder, [{ order: 1, slideId: 102, persistId: 3, hidden: true }]);
  assert.deepEqual(before.hiddenSlides, [1]);
  const output = join(root, 'output');
  const proof = await legacyOfficeOperation('prepare_slide_pdf', source, 'ppt', output, config, false);
  const preparedPath = join(output, proof.artifacts.source);
  const prepared = await readFile(preparedPath);
  assert.equal(proof.sourceSha256, hash(bytes));
  assert.equal(proof.preparedSha256, hash(prepared));
  const differences = prepared.reduce((offsets, byte, index) => byte !== bytes[index] ? [...offsets, index] : offsets, []);
  assert.equal(differences.length, 1);
  assert.equal(prepared[differences[0]], bytes[differences[0]] & ~4);
  assert.deepEqual(await readFile(source), bytes);
  const after = await legacyOfficeOperation('inspect', preparedPath, 'ppt', undefined, config, true);
  assert.deepEqual(after.sourceSlideOrder, [{ order: 1, slideId: 102, persistId: 3, hidden: false }]);
});
