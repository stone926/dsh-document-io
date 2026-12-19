import assert from 'node:assert/strict';
import { readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import test from 'node:test';
import { hostHarness } from './host-document-fixture.js';
import { docPicfPngFixture, docSprm, fieldFixture } from './doc-fields-fixture.js';
import { scanBinaryDoc } from '../dist/doc/doc-binary-graph.js';
import { readDocPieces } from '../dist/doc/doc-binary-pieces.js';
import { inventoryOriginalDoc } from '../dist/doc/doc-binary-inventory.js';
import { openOriginalDoc } from '../dist/doc/doc-binary-source.js';
import { projectWordReading, projectWordResource } from '../dist/word/word-projector.js';
import { wordEvidencePath } from '../dist/word/word-routes.js';
import { resourceUri } from '../dist/resource-uri.js';
import { workspaceTemporary, removeTemporaryWorkspace } from './workspace-temporary.js';

const u32 = (...values) => {
  const bytes = Buffer.alloc(4 * values.length);
  values.forEach((v, i) => bytes.writeUInt32LE(v, 4 * i));
  return bytes;
};
const flag = (op, value = 1) => docSprm(op, Buffer.of(value));
const options = { uri: path => resourceUri('native.doc', path, 1) };

// Emit a small real PAPX FKP. The row and cell markers intentionally share
// the same character. Table semantics come from their property records.
function fixture(segments, extra = {}) {
  const file = fieldFixture(segments.map(([text]) => text).join(''), extra);
  const page = file.word.subarray(3072, 3584);
  page.fill(0);
  let fc = 2048, pointer = (4 * (segments.length + 1) + 13 * segments.length + 1) & ~1;
  page.writeUInt32LE(fc);
  for (const [i, [text, ...properties]] of segments.entries()) {
    fc += text.length * 2;
    page.writeUInt32LE(fc, 4 + i * 4);
    const payload = Buffer.concat([Buffer.alloc(2), ...properties]);
    page[4 * (segments.length + 1) + 13 * i] = pointer / 2;
    const size = (payload.length + 2) & ~1;
    if (payload.length & 1) page[pointer] = size / 2;
    else page[pointer + 1] = payload.length / 2;
    payload.copy(page, pointer + size - payload.length);
    pointer += size;
  }
  assert.ok(pointer < 511);
  page[511] = segments.length;
  return file;
}
function pair(file, index, pos, bytes, headerSize = bytes.length) {
  file.word.writeUInt32LE(pos, 154 + 8 * index);
  file.word.writeUInt32LE(headerSize, 158 + 8 * index);
  bytes.copy(file.table, pos);
}
function store(file) {
  file.word.copy(file.bytes, file.offset(file.wordStream.start));
  file.table.copy(file.bytes, file.offset(file.tableStream.start));
  return file.bytes;
}

async function read(t, file) {
  const directory = await workspaceTemporary('native-doc-');
  t.after(() => removeTemporaryWorkspace(directory));
  await writeFile(join(directory, 'native.doc'), store(file));
  const source = openOriginalDoc(join(directory, 'native.doc'), {});
  try {
    const parsed = readDocPieces(source.document, source.table);
    const graph = await scanBinaryDoc(source, parsed, inventoryOriginalDoc(source, parsed, {}), {});
    const { lines } = projectWordReading(graph, options);
    for (const item of graph.objects) options.uri(wordEvidencePath(item.route));
    return { graph, text: lines.join('\n') };
  } finally { source.file.close(); }
}

test('binary Word table markers reconstruct rows, vertical merges and multiple paragraphs per cell', async t => {
  const inside = flag(0x2416);
  const row = merge => ['\x07', inside, flag(0x2417), docSprm(0xd62b, Buffer.of(2, 0, merge))];
  const { graph, text } = await read(t, fixture([
    ['A\x07', inside], ['B\r', inside], ['C\x07', inside], row(3),
    ['\x07', inside], ['D\x07', inside], row(1), ['After\r'],
  ]));
  assert.match(text, /table 2x2/);
  assert.match(text, /B.*C/);
  assert.doesNotMatch(text, /DOC table boundary|unresolved/);
  const cells = graph.objects.filter(o => o.kind === 'cell');
  assert.equal(cells[0].attributes.rowSpan, 2);
  assert.equal(cells[2].attributes.mergeOriginId, cells[0].sourceId);
  const table = projectWordResource(graph, 'tables/1/reading.txt', options);
  assert.ok(table.lines.join('\n').includes('D'));
  assert.ok(text.endsWith('After'));
});

test('native DOC keeps character styles, controls and hidden revisions separate from body text', async t => {
  const direct = new Map([[1, flag(0x2a48, 2)], [3, flag(0x2a3e)], [4, flag(0x83c)], [5, flag(0x800)]]);
  const { graph, text } = await read(t, fixture([['x2= AtZ\r']], { direct }));
  assert.equal(text, 'x_{2}=<u> </u>Z');
  const hidden = projectWordResource(graph, 'hidden/reading.txt', options).lines.join('\n');
  assert.match(hidden, /A/);
  assert.match(hidden, /t/);
});

test('native DOC uses list definitions, source counters and the actual footer CP range', async t => {
  const list = docSprm(0x460b, Buffer.of(1, 0));
  const f = fixture([['A\r', list], ['B\r', list], ['XYZ\r'], ['\r'], ['\r'], ['\r']]);
  const lst = Buffer.alloc(30);
  lst.writeUInt16LE(1);
  lst.writeUInt32LE(77, 2);
  lst[28] = 1;
  const lvl = Buffer.alloc(28);
  lvl.writeInt32LE(3);
  lvl[6] = 1;
  pair(f, 73, 1024, Buffer.concat([lst, lvl, Buffer.of(2, 0, 0, 0, 46, 0)]), lst.length);
  pair(f, 74, 1200, u32(1, 77, 0, 0, 0, 0xffffffff));
  f.word.writeUInt32LE(4, 76);
  f.word.writeUInt32LE(6, 84);
  pair(f, 11, 1280, u32(0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 5, 5, 5, 99));
  const { graph, text } = await read(t, f);
  assert.equal(text, '3. A\n4. B');
  assert.deepEqual(projectWordResource(graph, 'stories/footers/1/reading.txt', options).lines, ['XYZ']);
});

test('host publishes an inline DOC picture once and reads its validated original bytes without a provider', async t => {
  const { data } = docPicfPngFixture();
  const direct = new Map([[0, Buffer.concat([flag(0x855), docSprm(0x6a03, u32(0))])]]);
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'native.doc'), fieldFixture('\x01\r', { picture: data, direct }).bytes);
  const reply = await h.call('read', { file_path: 'native.doc' });
  assert.equal(reply.isError, false, JSON.stringify(reply.error));
  assert.match(reply.content[0].text, /\[image figures\/1\]/);
  const image = await h.call('read_image', { file_path: reply.value.root + '/figures/1' });
  assert.equal(image.isError, false, JSON.stringify(image.error));
  assert.match(image.content[0].text, /2x3 px/);
});

test('ordinary reads of every legacy format avoid converter discovery, even with a failing Office provider', async t => {
  const calls = [];
  const provider = { convertTo() { calls.push('convertTo'); }, convert() { calls.push('convert'); },
    getGeneration() { calls.push('generation'); throw new Error('Unavailable'); } };
  const h = await hostHarness(t, { provider });
  for (const [file, marker, args] of [
    ['simple.doc', 'Word 97-SR2', {}], ['basic_test_ppt_file.ppt', 'This is a test title', { pages: '1' }],
    ['SimpleWithFormula.xls', 'CONCATENATE', { range: 'Sheet1!A1:A3' }],
  ]) {
    await writeFile(join(h.directory, file), await readFile(new URL('fixtures/office/' + file, import.meta.url)));
    const result = await h.call('read', { file_path: file, ...args });
    assert.equal(result.isError, false, JSON.stringify(result.error));
    assert.ok(result.content[0].text.includes(marker));
    assert.doesNotMatch(result.content[0].text, /binary\/reading|via (?:DOCX|XLSX|PPTX)/u);
  }
  assert.deepEqual(calls, []);
});
