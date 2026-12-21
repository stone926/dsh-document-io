import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { deflateSync } from 'node:zlib';
import { unzipSync, zipSync } from 'fflate';
import { openCfb } from '../dist/cfb/cfb-file.js';
import { DEFAULTS } from '../dist/document-service.js';
import { legacyOfficeOperation, readOriginalPptTextEvidence } from '../dist/office/legacy-office.js';
import { drawingTextReading } from '../dist/pptx/pptx-text.js';
import { projectSymbols } from '../dist/pptx/pptx-compat-symbols.js';
import { pptxFailures } from '../dist/pptx/pptx-package.js';
import { matchOriginalPptText } from '../dist/pptx/pptx-ppt-source-text.js';
import { parseBinaryPresentation } from '../dist/pptx/ppt-binary-parser.js';
import { parsePresentation } from '../dist/pptx/pptx-parser.js';
import { A, A14, M, P, R } from '../dist/pptx/pptx-xml.js';
import { readXmlTree, XmlBudget } from '../dist/word/word-xml.js';
import { compoundFile, END, ROOT, rootWith } from './cfb-fixture.js';
import { hostHarness } from './host-document-fixture.js';
import { namedOlePackage } from './pptx-ole-fixture.js';
import { docx, relationships, zip } from './word-docx-fixture.js';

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
    assert.equal(result.locationKind, 'binary-structural');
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
    const inventory = await legacyOfficeOperation('inspect', source, 'xls', undefined, config, true);
    assert.deepEqual(inventory.sourceChartSheets, opts.kind === 2 ? [{ name, order: 1 }] : undefined);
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

const sourceSymbolText = 'x 😀\uf0ce\ue0ce1 y';

function pptTextEvidenceFixture({ brokenRuns = false, media = Buffer.alloc(0), objects = [] } = {}) {
  const container = (type, ...atoms) => ppt(type, Buffer.concat(atoms), 0xf);
  const fontTable = name => {
    const bytes = Buffer.alloc(68);
    Buffer.from(name, 'utf16le').copy(bytes);
    bytes[64] = 2;
    return container(0x03f2, container(0x07d5, ppt(0x0fb7, bytes)));
  };
  const shape = (id, ref) => container(0xf004,
    ppt(0xf00a, ints(id, 0x200), 2),
    ppt(0xf010, words(100, 200, 600, 700)),
    ref ? container(0xf00d, ppt(0x0f9e, ints(0))) :
      container(0xf00d, ppt(0x0f9f, ints(4)), ppt(0x0fa8, Buffer.from([0x41, 0x8e, 0xff]))));
  const slide = id => container(0x03ee, container(0x040c, container(0xf002, container(0xf003,
    shape(id, true), shape(id + 1, false), ...objects))));
  const paragraph = Buffer.concat([ints(sourceSymbolText.length + 1), words(0), ints(0x4aa1),
    words(1, 0x2022), ints(0), words(0, 0)]);
  const characters = Buffer.concat([ints(4, 0), ints(3, 0x00800000), words(0),
    ints(sourceSymbolText.length - 6 + Number(brokenRuns), 0)]);
  const document = (font, text, id) => container(0x03e8, fontTable(font), media,
    container(0x0ff0, ppt(0x03f3, ints(2, 0, 1, id, 0)), ppt(0x0f9f, ints(1)),
      ppt(0x0fa0, Buffer.from(text, 'utf16le')), ppt(0x0fa1, Buffer.concat([paragraph, characters]))),
    ppt(0x0ff0, ppt(0x0fa0, Buffer.from('\uf056', 'utf16le')), 0x2f));
  const records = [];
  let cursor = 0;
  const add = atom => { const offset = cursor; records.push(atom); cursor += atom.length; return offset; };
  const save = (previous, font, text, id) => {
    const slideOffset = add(slide(1026));
    const docOffset = add(document(font, text, id));
    const directory = add(ppt(0x1772, ints(0x200001, docOffset, slideOffset)));
    return add(ppt(0x0ff5, ints(0, 0, previous, directory, 1, 0, 0)));
  };
  const first = save(0, 'Wingdings', sourceSymbolText.replace('\uf0ce', '\uf0ab'), 301);
  const latest = save(first, 'Symbol', sourceSymbolText, 302);
  return miniContainer([['PowerPoint Document', Buffer.concat(records)],
    ['Current User', ppt(0x0ff6, ints(20, 0xe391c05f, latest, 0, 0))]]);
}

test('binary PPT proves character-run fonts in the current edit and retains unsupported original codes', async t => {
  const { source } = await temp(t, pptTextEvidenceFixture(), 'symbol.ppt');
  const evidence = readOriginalPptTextEvidence(source, config, [1]);
  assert.equal(evidence.status, 'complete');
  assert.equal(evidence.liveSlideCount, 1);
  assert.deepEqual(evidence.fonts.map(({ index, name, charset }) => [index, name, charset]), [[0, 'Symbol', 2]]);
  const [slide] = evidence.slides;
  assert.equal(slide.slideId, 302);
  assert.equal(slide.persistId, 2);
  const [outline, direct] = slide.bodies;
  assert.equal(outline.text, sourceSymbolText);
  assert.equal(outline.shape.id, 1026);
  assert.deepEqual(outline.shape.anchor.bounds, [200, 100, 600, 700]);
  assert.deepEqual(outline.runs.map(({ start, end, fonts }) => [start, end, fonts]), [
    [0, 4, {}], [4, 7, { symbolFontRef: 0 }], [7, sourceSymbolText.length, {}],
  ]);
  assert.equal(direct.storage, 'TextBytesAtom');
  assert.equal(direct.text, 'A\u008eÿ');
  const inspected = await legacyOfficeOperation('inspect', source, 'ppt', undefined, config, true, undefined, 1);
  assert.deepEqual(inspected.pptTextEvidence.findings.map(({ codePoint, fontIndex, decoded }) => [codePoint, fontIndex, decoded]),
    [['U+F0CE', 0, '∈'], ['U+E0CE', 0, undefined]]);
});

test('binary PPT font restoration requires a unique positioned normalized shape and the same character', async t => {
  const { source } = await temp(t, pptTextEvidenceFixture(), 'positioned.ppt');
  const { fonts, slides: [slide] } = readOriginalPptTextEvidence(source, config, [1]);
  const shape = (id, text, x = 317520, properties = '') => `<p:sp><p:nvSpPr><p:cNvPr id="${id}"/></p:nvSpPr>
    <p:spPr><a:xfrm><a:off x="${x}" y="158760"/><a:ext cx="635040" cy="952560"/></a:xfrm></p:spPr>
    <p:txBody><a:p><a:r><a:t>x 😀</a:t></a:r><a:r>${properties}<a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`;
  const xml = async shapes => {
    const text = `<p:sld xmlns:p="${P}" xmlns:a="${A}"><p:cSld><p:spTree>${shapes}</p:spTree></p:cSld></p:sld>`;
    return readXmlTree((async function* () { yield Buffer.from(text); })(), new XmlBudget(pptxFailures, 500, 64, 500));
  };
  const suffix = sourceSymbolText.slice(4);
  const root = await xml(shape(37, suffix));
  const matches = matchOriginalPptText(root, slide, fonts);
  assert.equal(matches.size, 1);
  const [[text, symbols]] = [...matches];
  assert.equal(text.text, suffix);
  assert.deepEqual([...symbols.keys()], [0, 1]);
  assert.equal(symbols.get(0).font.name, 'Symbol');
  assert.equal(symbols.get(0).evidence.correspondence, 'client-anchor');
  const sourceAudit = {};
  projectSymbols(root, 'slides/slide1.xml', sourceAudit, 1, undefined, matches);
  assert.equal(text.text, suffix);
  assert.equal(drawingTextReading(text), '∈[unknown symbol]1 y');
  assert.equal(sourceAudit.mappings[0].originalPptText.shape.id, 1026);
  assert.equal(sourceAudit.unmapped[0].sourceCodepoint, 'U+E0CE');
  const conflicting = await xml(shape(37, suffix, 317520, '<a:rPr><a:sym typeface="Wingdings"/></a:rPr>'));
  const conflictingAudit = {};
  projectSymbols(conflicting, 'slides/slide1.xml', conflictingAudit, 1, undefined, matchOriginalPptText(conflicting, slide, fonts));
  const conflict = conflictingAudit.unmapped.find(item => item.sourceCodepoint === 'U+F0CE');
  assert.equal(conflict.font, 'Wingdings');
  assert.equal(conflict.originalPptText.shape.id, 1026);
  assert.equal(conflict.originalPptConflict.original, '∈');
  assert.ok(conflictingAudit.alerts.some(alert => alert.code === 'PPT_SOURCE_SYMBOL_CONFLICT'));
  assert.equal(matchOriginalPptText(await xml(shape(37, suffix) + shape(38, suffix)), slide, fonts).size, 0);
  assert.equal(matchOriginalPptText(await xml(shape(37, suffix, 1000)), slide, fonts).size, 0);
  assert.equal(matchOriginalPptText(await xml(shape(37, suffix.replace('\uf0ce', '\uf06d'))), slide, fonts).size, 0);
  const malformed = await temp(t, pptTextEvidenceFixture({ brokenRuns: true }), 'invalid-style.ppt');
  const invalid = readOriginalPptTextEvidence(malformed.source, config, [1]);
  assert.equal(invalid.status, 'partial');
  assert.deepEqual(invalid.issues, ['unverified-style-runs']);
  assert.equal(matchOriginalPptText(await xml(shape(37, suffix)), invalid.slides[0], invalid.fonts).size, 0);
});

const originalEquationAnchor = 'Independent source heading';

function pptOriginalOle(cfb, program, pageCount, subtype, { heading = originalEquationAnchor, secondEquation = false } = {}) {
  const container = (type, ...atoms) => ppt(type, Buffer.concat(atoms), 0xf);
  const box = (id, flags, anchor, kind, body) => container(0xf004, ppt(0xf00a, ints(id, flags), 2),
    ppt(0xf010, words(...anchor)), container(kind, ...body));
  const slides = [], offsets = [], refs = [], objects = [];
  const storageId = pageCount + 2;
  let cursor = 0;
  for (let page = 0; page < pageCount; page++) {
    const text = box(1026 + 1024 * page, 512, [100, 200, 600, 700], 0xf00d,
      [ppt(0x0f9f, ints(4)), ppt(0x0fa8, Buffer.from(heading))]);
    const embedded = box(1027 + 1024 * page, 528, [400, 700, 1100, 750], 0xf011, [ppt(0x0bc1, ints(page + 1))]);
    const second = secondEquation ? [box(1028 + 1024 * page, 528, [400, 800, 1200, 750], 0xf011, [ppt(0x0bc1, ints(pageCount + page + 1))])] : [];
    const slide = container(0x03ee, container(0x040c, container(0xf002, container(0xf003, text, embedded, ...second))));
    slides.push(slide);
    offsets.push(cursor);
    cursor += slide.length;
    refs.push(ppt(0x03f3, ints(page + 2, 0, 0, 300 + page, 0)));
    for (const id of [page + 1, ...(secondEquation ? [pageCount + page + 1] : [])]) {
      objects.push(container(0x0fcc, ppt(0x0fcd, Buffer.alloc(8)),
        ppt(0x0fc3, ints(1, 0, id, subtype, storageId, 0), 1), ppt(0x0fba, Buffer.from(program, 'utf16le'), 0x20)));
    }
  }
  const doc = container(0x03e8, container(0x0ff0, ...refs), container(0x0409, ...objects));
  const storage = ppt(0x1011, Buffer.concat([ints(cfb.length), deflateSync(cfb)]), 0x10);
  const persistOffset = cursor + doc.length + storage.length;
  const persist = ppt(0x1772, ints((storageId << 20) + 1, cursor, ...offsets, cursor + doc.length));
  const edit = ppt(0x0ff5, ints(0, 0, 0, persistOffset, 1, 0, 0));
  return miniContainer([['PowerPoint Document', Buffer.concat([...slides, doc, storage, persist, edit])],
    ['Current User', ppt(0x0ff6, ints(20, 0xe391c05f, persistOffset + persist.length, 0, 0))]]);
}

function pptOriginalEquation(mtefTail, options) {
  const mtef = Buffer.from(`03010103010a0122827c00060a00000000${mtefTail}`, 'hex');
  const stream = Buffer.alloc(28 + mtef.length);
  stream.writeUInt16LE(28); stream.writeUInt32LE(0x20000, 2); stream.writeUInt32LE(mtef.length, 8);
  mtef.copy(stream, 28);
  return pptOriginalOle(miniContainer([['Equation Native', stream]]), 'Equation.3', 1, 6, options);
}

function pptNormalizedEquation(text, equation = '<m:r><m:t>|</m:t></m:r>', { secondEquation = false, secondOffset = 0 } = {}) {
  const ns = `xmlns:p="${P}" xmlns:r="${R}" xmlns:a="${A}" xmlns:a14="${A14}" xmlns:m="${M}"`;
  const shape = (id, x, y, w, h, content) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}"/></p:nvSpPr>
    <p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm></p:spPr>
    <p:txBody><a:p>${content}</a:p></p:txBody></p:sp>`;
  const body = shape(10, 317500, 158750, 635000, 952500, `<a:r><a:t>${text}</a:t></a:r>`)
    + shape(11, 1111250, 635000, 635000, 555625, `<a14:m><m:oMath>${equation}</m:oMath></a14:m>`)
    + (secondEquation ? shape(12, 1270000 + secondOffset, 635000, 635000, 555625, `<a14:m><m:oMath>${equation}</m:oMath></a14:m>`) : '');
  return zip({
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/deck.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/></Types>',
    '_rels/.rels': relationships([['deck', R + '/officeDocument', 'deck.xml']]),
    'deck.xml': `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="slide"/></p:sldIdLst></p:presentation>`,
    '_rels/deck.xml.rels': relationships([['slide', R + '/slide', 'slide.xml']]),
    'slide.xml': `<p:sld ${ns}><p:cSld><p:spTree>${body}</p:spTree></p:cSld></p:sld>`,
  });
}

test('binary PPT recovers a source-proven negated bar once and records normalized comparison and its empty tail', async t => {
  const { root, source } = await temp(t, pptOriginalEquation('00010000'), 'equation.ppt');
  const original = { file: source, sha256: hash(await readFile(source)) };
  const normalized = join(root, 'normalized.pptx');
  await writeFile(normalized, pptNormalizedEquation(originalEquationAnchor));
  const output = join(root, 'decoded');
  const result = await parsePresentation(normalized, output, DEFAULTS, 'native-PPT-OLE-regression', { start: 1 }, undefined, original);
  const view = await readFile(join(output, 'view.txt'), 'utf8');
  assert.equal(view.split('$\\not{|}$').length - 1, 1);
  assert.doesNotMatch(view, /\$\|\$/u);
  const audit = JSON.parse(await readFile(join(output, result.artifacts.compatibilityAudit), 'utf8'));
  const [entry] = audit.originalPptOle.placements;
  assert.equal(entry.source.shapeId, 1027);
  assert.equal(entry.source.persistId, 3);
  assert.equal(entry.normalizedShape, 'slide.xml#shape-11');
  assert.equal(entry.normalizedText, '|');
  assert.equal(entry.resolution, 'recovered-at-normalized-shape');
  assert.equal(entry.math.decoder.provenance.equationContentAccounted, true);
  assert.equal(entry.math.decoder.provenance.sourceFullyParsed, false);
  assert.equal(entry.math.decoder.diagnostics[0].previewHex, '00010000');
  assert.ok(result.warnings.every(message => !message.startsWith('MATH_OBJECT_PARTIAL:')));

  const unpaired = join(root, 'unpaired.pptx');
  await writeFile(unpaired, pptNormalizedEquation('Different normalized slide'));
  const unpairedOutput = join(root, 'unpaired');
  await parsePresentation(unpaired, unpairedOutput, DEFAULTS, 'native-PPT-OLE-regression', { start: 1 }, undefined, original);
  assert.match(await readFile(join(unpairedOutput, 'view.txt'), 'utf8'), /\$\|\$/u);

  const empty = join(root, 'empty.pptx');
  await writeFile(empty, pptNormalizedEquation(originalEquationAnchor, '<m:r><m:t/></m:r>'));
  const emptyOutput = join(root, 'empty');
  const recovered = await parsePresentation(empty, emptyOutput, DEFAULTS, 'native-PPT-OLE-regression', { start: 1 }, undefined, original);
  assert.match(await readFile(join(emptyOutput, 'view.txt'), 'utf8'), /\$\\not\{\|\}\$/u);
  assert.ok(recovered.warnings.every(message => !message.startsWith('MATH_SOURCE_EMPTY:')));
  const emptyAudit = JSON.parse(await readFile(join(emptyOutput, recovered.artifacts.compatibilityAudit), 'utf8'));
  assert.ok(emptyAudit.alerts.some(alert => alert.code === 'MATH_SOURCE_EMPTY'));
});

test('binary PPT verifies a short text match against distinct equation anchors before using original math', async t => {
  const { root, source } = await temp(t, pptOriginalEquation('00010000', { heading: 'Q', secondEquation: true }), 'short.ppt');
  const original = { file: source, sha256: hash(await readFile(source)) };
  for (const [index, text, offset] of [[0, 'Q', 0], [1, 'R', 0], [2, 'Q', 1000]]) {
    const normalized = join(root, `normalized-${index}.pptx`), output = join(root, `output-${index}`);
    await writeFile(normalized, pptNormalizedEquation(text, undefined, { secondEquation: true, secondOffset: offset }));
    const result = await parsePresentation(normalized, output, DEFAULTS, 'native-PPT-OLE-short', { start: 1 }, undefined, original);
    const view = await readFile(join(output, 'view.txt'), 'utf8');
    if (index === 0) {
      const audit = JSON.parse(await readFile(join(output, result.artifacts.compatibilityAudit), 'utf8'));
      assert.ok(audit.originalPptOle.placements.every(({ pairing }) =>
        pairing?.basis === 'ole-geometry-correspondence' && pairing?.matchedOleCount === 2), JSON.stringify(audit.originalPptOle.placements));
      assert.equal(view.split('$\\not{|}$').length - 1, 2, view);
    } else {
      assert.equal(view.split('$|$').length - 1, 2);
      assert.ok(result.warnings.some(message => message.startsWith('PPTX_OLE_SLIDE_UNVERIFIED:')));
    }
  }
});

function pptNormalizedNamedOffice(payload, pageCount) {
  const ns = `xmlns:p="${P}" xmlns:r="${R}" xmlns:a="${A}"`;
  const heading = `<p:sp><p:nvSpPr><p:cNvPr id="10"/></p:nvSpPr>
    <p:spPr><a:xfrm><a:off x="317500" y="158750"/><a:ext cx="635000" cy="952500"/></a:xfrm></p:spPr>
    <p:txBody><a:p><a:r><a:t>${originalEquationAnchor}</a:t></a:r></a:p></p:txBody></p:sp>`;
  const object = '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="11"/></p:nvGraphicFramePr>'
    + '<p:xfrm><a:off x="1111250" y="635000"/><a:ext cx="635000" cy="555625"/></p:xfrm>'
    + '<a:graphic><a:graphicData><p:oleObj r:id="embed" progId="Word.Document.8"><p:embed/></p:oleObj></a:graphicData></a:graphic></p:graphicFrame>';
  const parts = {}, ids = [], rels = [];
  for (let i = 1; i <= pageCount; i++) {
    parts[`slide${i}.xml`] = `<p:sld ${ns}><p:cSld><p:spTree>${heading}${i === 1 ? object : ''}</p:spTree></p:cSld></p:sld>`;
    rels.push([`slide${i}`, R + '/slide', `slide${i}.xml`]);
    ids.push(`<p:sldId id="${255 + i}" r:id="slide${i}"/>`);
  }
  return zip({
    ...parts,
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/deck.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/></Types>',
    '_rels/.rels': relationships([['deck', R + '/officeDocument', 'deck.xml']]),
    'deck.xml': `<p:presentation ${ns}><p:sldIdLst>${ids.join('')}</p:sldIdLst></p:presentation>`,
    '_rels/deck.xml.rels': relationships(rels),
    '_rels/slide1.xml.rels': relationships([['embed', R + '/oleObject', 'content.bin']]),
    'content.bin': payload,
  });
}

test('normalized embedded OOXML hashes verified members separately from their ZIP wrapper bytes', async t => {
  const { root, source } = await temp(t, pptOriginalEquation('00010000'), 'normalized-content.ppt');
  const original = { file: source, sha256: hash(await readFile(source)) };
  const paragraph = text => docx(`<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`);
  const packs = [
    zipSync(unzipSync(paragraph('Same content')), { mtime: new Date('2020-01-01') }),
    zipSync(unzipSync(paragraph('Same content')), { mtime: new Date('2021-01-01') }),
    zipSync(unzipSync(paragraph('Other content')), { mtime: new Date('2020-01-01') }),
  ].map(pack => Buffer.from(pack));
  const placements = [];
  for (const [index, pack] of packs.entries()) {
    const normalized = join(root, `normalized-${index}.pptx`), output = join(root, `output-${index}`);
    await writeFile(normalized, pptNormalizedNamedOffice(pack, 1));
    const result = await parsePresentation(normalized, output, DEFAULTS, 'native-PPT-package-address', { start: 1 }, undefined, original);
    const manifest = JSON.parse(await readFile(join(output, result.artifacts.embeddedDocuments), 'utf8'));
    const [placement] = manifest.documents;
    assert.equal(placement.sha256, hash(pack));
    assert.match(placement.addressSha256, /^[a-f0-9]{64}$/u);
    placements.push(placement);
  }
  assert.notEqual(placements[0].sha256, placements[1].sha256);
  assert.equal(placements[0].addressSha256, placements[1].addressSha256);
  assert.notEqual(placements[0].addressSha256, placements[2].addressSha256);
});

test('binary PPT OLE filename follows the matched payload and counts a copy on an unselected original slide', async t => {
  const content = await readFile(new URL('./fixtures/office/simple.doc', import.meta.url));
  const originalName = '原始资料.doc';
  const pack = namedOlePackage(content, originalName);
  for (const count of [1, 2]) {
    const { root, source } = await temp(t, pptOriginalOle(pack, 'Package', count, 0), `named-${count}.ppt`);
    const evidence = readOriginalPptTextEvidence(source, DEFAULTS, [1], true, true);
    assert.equal(evidence.ole.names.complete, true);
    assert.equal(evidence.ole.names.placements.size, count);
    const [named] = evidence.ole.names.placements.values();
    assert.equal(named.originalFilename, originalName);
    assert.equal(named.sha256, hash(content));
    const normalized = join(root, 'normalized.pptx');
    await writeFile(normalized, pptNormalizedNamedOffice(content, count));
    const output = join(root, 'decoded');
    const result = await parsePresentation(normalized, output, DEFAULTS, 'native-PPT-filename-regression', { start: 1 },
      undefined, { file: source, sha256: hash(await readFile(source)) });
    const manifest = JSON.parse(await readFile(join(output, result.artifacts.embeddedDocuments), 'utf8'));
    assert.equal(manifest.documents.length, 1);
    const [item] = manifest.documents;
    assert.equal(item.originalFilename, originalName);
    assert.equal(item.uniqueOriginalFilename, count === 1 ? true : undefined);
    if (count === 1) {
      const changedOffice = join(root, 'changed.doc');
      await writeFile(changedOffice, content);
      const file = openCfb(changedOffice, { writable: true });
      try {
        const stream = file.stream('\x05SummaryInformation');
        const offset = stream.size - 1;
        const value = stream.read(offset, 1);
        value[0] ^= 1;
        stream.write(offset, value);
      } finally { file.close(); }
      const changed = join(root, 'changed.pptx');
      await writeFile(changed, pptNormalizedNamedOffice(await readFile(changedOffice), 1));
      const changedOutput = join(root, 'changed');
      const changedResult = await parsePresentation(changed, changedOutput, DEFAULTS, 'native-PPT-filename-regression', { start: 1 },
        undefined, { file: source, sha256: hash(await readFile(source)) });
      const changedManifest = JSON.parse(await readFile(join(changedOutput, changedResult.artifacts.embeddedDocuments), 'utf8'));
      const [changedItem] = changedManifest.documents;
      assert.notEqual(changedItem.sha256, item.sha256);
      assert.equal(changedItem.originalFilename, undefined);
      assert.equal(changedItem.uniqueOriginalFilename, undefined);
    }
  }
});
test('native PPT reads only the latest persist tree and maps symbols directly at their source offsets', async t => {
  const { root, source } = await temp(t, pptTextEvidenceFixture(), 'symbol.ppt');
  const dir = join(root, 'read');
  const result = await parseBinaryPresentation(source, dir, DEFAULTS, 'binary', { pages: [1] });
  assert.equal(result.format, 'ppt');
  assert.equal(result.pageCount, 1);
  assert.deepEqual(result.selectedSlides, [1]);
  const view = await readFile(join(dir, result.artifacts.view), 'utf8');
  assert.match(view, /x 😀∈\[unknown symbol\]1 y/u);
  assert.doesNotMatch(view, /[★\uf0ab\uf056]/u);
  const raw = JSON.parse(await readFile(join(dir, result.artifacts.document), 'utf8'));
  assert.equal(raw.pages[1].sourcePart, 'PowerPoint Document#slide-302');
  assert.equal(raw.texts[0].prov[0].raw, sourceSymbolText);
  assert.equal(raw.texts[1].text, 'A\u008eÿ');
  await assert.rejects(parseBinaryPresentation(source, dir, DEFAULTS, 'binary', { pages: [2] }), { code: 'DOCUMENT_PAGE_OUT_OF_RANGE' });
});

test('native PPT decodes compressed source equations without a normalized counterpart', async t => {
  const { root, source } = await temp(t, pptOriginalEquation('00010000'), 'equation.ppt');
  const dir = join(root, 'read');
  const result = await parseBinaryPresentation(source, dir, DEFAULTS, 'binary');
  const view = await readFile(join(dir, result.artifacts.view), 'utf8');
  assert.ok(view.includes(originalEquationAnchor));
  assert.equal(view.split('$\\not{|}$').length - 1, 1);
  const audit = JSON.parse(await readFile(join(dir, result.artifacts.compatibilityAudit), 'utf8'));
  const [entry] = audit.binary.objects;
  assert.equal(entry.shapeId, 1027);
  assert.equal(entry.persistId, 3);
  assert.equal(entry.evidence.decoder.provenance.equationContentAccounted, true);
  assert.deepEqual(result.warnings, []);
});

test('binary slide media follows live sound IDs, excludes poster substitutions and exports exact audio bytes', async t => {
  const h = await hostHarness(t);
  const container = (type, ...atoms) => ppt(type, Buffer.concat(atoms), 15);
  const wave = Buffer.from('524946462800000057415645666d74201000000001000100401f0000401f000001000800646174610400000081828384', 'hex');
  const sound = id => container(0x7e6, ppt(0xfba, Buffer.from('tone.wav', 'utf16le')),
    ppt(0xfba, Buffer.from('.WAV', 'utf16le'), 16), ppt(0xfba, Buffer.from(String(id), 'utf16le'), 32), ppt(0x7e7, wave));
  const collection = ids => ppt(0x7e4, Buffer.concat([ppt(0x7e5, ints(8)), ...ids.map(sound)]), 0x5f);
  const links = container(0x409, ppt(0x40a, ints(9)),
    container(0x100f, ppt(0x1004, ints(7, 0)), ppt(0x1013, ints(3, 900), 0x11)),
    container(0x1006, container(0x1005, ppt(0x1004, ints(5, 0)))));
  const shape = (id, extra) => container(0xf004, ppt(0xf00a, ints(1030 + id, 0xa00), 0x4b2),
    ppt(0xf010, words(100, 200, 600, 700)), container(0xf011, ppt(0xbc1, ints(id)), extra));
  const animation = container(0x1014, ppt(0xff1, ints(0, 16, 3, 0, 0, 0, 0), 1));
  const input = ids => pptTextEvidenceFixture({ media: Buffer.concat([collection(ids), links]),
    objects: [shape(7, animation), shape(5, Buffer.alloc(0))] });
  const file_path = 'sound.ppt';
  await writeFile(join(h.directory, file_path), input([2, 3]));
  const first = await h.call('read', { query: file_path + ' | pages 1' });
  assert.equal(first.isError, false, JSON.stringify(first.error));
  const text = first.content[0].text;
  assert.match(text, /\[audio slides\/1\/media\/1\.wav · export only\]/u);
  assert.match(text, /\[video · external\]/u);
  assert.equal(text.match(/\[audio /gu).length, 1);
  assert.doesNotMatch(text, /\[figure |media\/2/);
  const root = 'docio://' + first.value.source.mount + '/versions/' + first.value.source.version;
  const uri = root + '/slides/1/media/1.wav';
  const original = await h.call('export', { query: uri, format: 'original', output: 'tone.wav' });
  assert.equal(original.isError, false, JSON.stringify(original.error));
  assert.deepEqual(await readFile(original.value.file.path), wave);
  await writeFile(join(h.directory, 'duplicate.ppt'), input([3, 3]));
  const duplicate = await h.call('read', { query: 'duplicate.ppt | pages 1' });
  assert.match(duplicate.content[0].text, /\[audio · original unavailable\]/);
  assert.doesNotMatch(duplicate.content[0].text, /media\/1\.wav/);
});
