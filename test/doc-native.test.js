import assert from 'node:assert/strict';
import { readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import test from 'node:test';
import { hostHarness } from './host-document-fixture.js';
import { docBookmarkFixture } from './doc-bookmark-fixture.js';
import { binaryPicture } from '../dist/office/binary-art.js';
import { docPicfPngFixture, docSprm, fieldFixture, officeArtRecord as art } from './doc-fields-fixture.js';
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
    const payload = Buffer.concat([Buffer.of(extra.paragraphStyle ?? 0, 0), ...properties]);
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

test('an incomplete outer row leaves nested source paragraphs in order without phantom table owners', async t => {
  const inside = flag(0x2416), inner = docSprm(0x6649, u32(2));
  const child = [['Nested\r', inner, flag(0x244b)], ['\r', inner, flag(0x244c)]];
  const { graph, text } = await read(t, fixture([['Before\r', inside], ...child, ['After\r']]));
  assert.equal(text, 'Before\nNested\nAfter');
  assert.deepEqual(graph.objects.filter(o => o.kind === 'table' || o.kind === 'cell'), []);
  assert.ok(graph.issues.some(issue => issue.code === 'TABLE_STRUCTURE_UNSUPPORTED'));
  assert.ok(graph.objects.filter(o => o.kind === 'paragraph').every(o => !o.parentId));
  const good = await read(t, fixture([['Before\r', inside], ...child, ['\x07', inside], ['\x07', inside, flag(0x2417)], ['After\r']]));
  const tables = good.graph.objects.filter(o => o.kind === 'table');
  assert.equal(tables.length, 2);
  assert.equal(tables[1].parentId, tables[0].childIds[0]);
  assert.match(good.text, /Nested/);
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

test('a live ObjectPool child has its own native route and verified graph even without preview pixels', async t => {
  const h = await hostHarness(t);
  const { bytes, nativeStream, offset } = docBookmarkFixture({ equationName: 'WordDocument' });
  const child = fixture([['Child only\r']]);
  const entry = n => bytes.subarray(1024 + n * 128, 1024 + (n + 1) * 128);
  const extra = entry(4);
  extra.fill(0, 0, 64);
  extra.write('0Table', 'utf16le');
  extra.writeUInt16LE(14, 64);
  entry(2).writeUInt32LE(0xffffffff, 68);
  entry(6).writeUInt32LE(4, 68);
  child.word.copy(bytes, offset(nativeStream.start));
  child.table.copy(bytes, offset(extra.readUInt32LE(116)));
  await writeFile(join(h.directory, 'outer.doc'), bytes);
  const root = await h.call('read', { file_path: 'outer.doc' });
  assert.equal(root.isError, false, JSON.stringify(root.error));
  const uri = root.content[0].text.match(/\[embedded DOC (docio:\/\/[^;\]]+)\]/u)?.[1];
  assert.match(uri ?? '', /\/embedded\/[^/]+\.doc\/versions\/1$/, root.content[0].text);
  assert.doesNotMatch(root.content[0].text, /Child only|image unavailable/);
  const nested = await h.call('read', { file_path: uri });
  assert.equal(nested.isError, false, JSON.stringify(nested.error));
  assert.match(nested.content[0].text, /1: Child only/);
});

test('no image is invented for an external INCLUDEPICTURE with an empty saved frame', async t => {
  const { data } = docPicfPngFixture({ blipProperties: [] });
  const picture = data.subarray(0, 76 + data.readUInt32LE(72));
  picture.writeUInt32LE(picture.length);
  const instruction = '\x13 INCLUDEPICTURE "private" \x14';
  const direct = new Map([[instruction.length, Buffer.concat([flag(0x855), docSprm(0x6a03, u32(0))])]]);
  const { graph, text } = await read(t, fixture([[instruction + '\x01\x15After\r']], { picture, direct, types: [67], flags: [0xac] }));
  assert.equal(text, '[linked image unavailable]After');
  assert.ok(graph.issues.some(i => i.details?.reason === 'linked-picture-no-cache'));
});

test('OfficeArt picture fills are independent of texture and pattern brushes', () => {
  const get = (type, direct) => binaryPicture({ values: new Map([[0x104, direct], [0x180, type], [0x186, 4]]) });
  for (const fill of [0, 1, 2, 4, 9]) assert.equal(get(fill), undefined);
  assert.equal(get(3), 4);
  assert.equal(get(1, 2), 2);
});

test('text box formula PLCs are local to their story and still use the verified source field identity', async t => {
  const sample = (offset = 0) => {
    const main = 'Body\r', box = '\x13 EMBED Equation.3 \x14\x01\x15\r\r';
    const sep = box.indexOf('\x14');
    const direct = new Map([[main.length + sep, Buffer.concat([flag(0x80a), flag(0x856), docSprm(0x6a03, u32(700))])]]);
    const f = fixture([[main], [box.slice(0, -1)], ['\r']], { paragraphStyle: 2, types: [58], flags: [128], direct });
    f.word.writeUInt32LE(main.length, 76);
    f.word.writeUInt32LE(box.length, 100);
    const boxes = Buffer.alloc(44);
    boxes.writeUInt32LE(2048, 14);
    pair(f, 16, 0, Buffer.alloc(0));
    pair(f, 56, 1400, Buffer.concat([u32(0, box.length - 1, box.length + 1), boxes]));
    pair(f, 57, 1500, Buffer.concat([u32(offset, sep, sep + 2, box.length + 1), Buffer.of(19, 58, 20, 0, 21, 128)]));
    return f;
  };
  const { graph, text } = await read(t, sample());
  assert.equal(text, '## Body\n## $\\mathrm{x}$');
  const result = projectWordResource(graph, 'stories/textboxes/1/reading.txt', options);
  assert.deepEqual(result.lines, ['## $\\mathrm{x}$']);
  const link = graph.objects.find(o => o.kind === 'equation').attributes.originalField;
  assert.equal(link.storagePath, 'ObjectPool/_700');
  assert.equal(link.equation, undefined);
  const proof = graph.legacy.fieldEvidence.entries.find(entry => entry.route === link.route);
  assert.equal(proof.sourceId, link.sourceId);
  assert.equal(proof.story, 'textboxes');
  assert.equal(proof.locator.story, 'textboxes');
  assert.equal(proof.storagePath, link.storagePath);
  assert.equal(proof.equation.text, '\\mathrm{x}');
  assert.equal(graph.legacy.fieldEvidence.stories.at(-1).fieldTable.pairIndex, 57);
  const wrong = await read(t, sample(1));
  assert.equal(wrong.graph.objects.some(o => o.kind === 'equation'), false);
});

test('a cached field image in a text box resolves the same evidence after native graph publication', async t => {
  const main = 'Body\r', box = '\x13 QUOTE \x01 \x14\x01\x15\r\r', sep = box.indexOf('\x14');
  const pic = docPicfPngFixture();
  const direct = new Map([[main.length + sep + 1, Buffer.concat([flag(0x855), docSprm(0x6a03, u32(64))])]]);
  const f = fixture([[main], [box.slice(0, -1)], ['\r']], { paragraphStyle: 2, types: [35], flags: [0x80],
    direct, picture: Buffer.concat([Buffer.alloc(64), pic.data]) });
  f.word.writeUInt32LE(main.length, 76);
  f.word.writeUInt32LE(box.length, 100);
  const boxes = Buffer.alloc(44);
  boxes.writeUInt32LE(2048, 14);
  pair(f, 16, 0, Buffer.alloc(0));
  pair(f, 56, 1400, Buffer.concat([u32(0, box.length - 1, box.length + 1), boxes]));
  pair(f, 57, 1500, Buffer.concat([u32(0, sep, sep + 2, box.length + 1), Buffer.of(19, 35, 20, 0, 21, 128)]));
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'box.doc'), store(f));
  const result = await h.call('read', { file_path: 'box.doc' });
  assert.equal(result.isError, false, JSON.stringify(result.error));
  const root = result.value.root;
  const story = await h.call('read', { file_path: root + '/stories/textboxes/1' });
  assert.match(story.content[0].text, /stories\/textboxes\/1\/figures\/1/);
  const picture = await h.call('read_image', { file_path: root + '/stories/textboxes/1/figures/1' });
  assert.equal(picture.isError, false, JSON.stringify(picture.error));
  assert.match(picture.content[0].text, /2x3 px/);
  const proof = await h.call('read', { file_path: root + '/binary/fields/1' });
  assert.match(proof.content[0].text, /textboxes\/1 CP 5/);
});

test('binary hyperlinks publish literal targets only for visible results, including saved TOC entries', async t => {
  const make = (instruction, extra = {}) => fixture([['\x13 ' + instruction + ' \x14Visible\x15\r']], {
    types: [88], flags: [128], paragraphStyle: 2, ...extra,
  });
  const instruction = 'HYPERLINK "https://example.org/a"';
  const page = await read(t, make(instruction));
  assert.equal(page.text, '## Visible');
  const links = graph => projectWordResource(graph, 'links.txt', options);
  assert.deepEqual(links(page.graph).lines, ['[binary/fields/1] https://example.org/a']);
  const hidden = await read(t, make(instruction, {
    direct: new Map(Array.from({ length: 7 }, (_, i) => [instruction.length + 4 + i, flag(0x083c)])),
  }));
  assert.doesNotMatch(links(hidden.graph).lines.join(' '), /example\.org/);
  const opaque = await read(t, make(instruction + ' \x01'));
  assert.doesNotMatch(links(opaque.graph).lines.join(' '), /example\.org/);
  assert.ok(links(opaque.graph).alerts.some(alert => alert.code === 'WORD_LINK_TARGET_UNRESOLVED'));
  const nested = '\x13 TOC \x14\x13 HYPERLINK \\l X \x14Title\t\x13 PAGEREF X \x143\x15\x15\x15\r';
  const toc = await read(t, fixture([[nested]], { types: [13, 88, 37], flags: [192, 192, 128], paragraphStyle: 2 }));
  assert.deepEqual(links(toc.graph).lines, ['[binary/fields/2] #X']);
  const outer = '\x13 TOC \x13 HYPERLINK \\l X \x14Title\x15\x14Saved\x15\r';
  const nestedInstruction = await read(t, fixture([[outer]], { types: [13, 88], flags: [192, 128], paragraphStyle: 2 }));
  assert.doesNotMatch(links(nestedInstruction.graph).lines.join(' '), /#X/);
});

test('only a single, completely bound EMBED in a hyperlink result supplies an equation', async t => {
  const sample = (suffix, size = 10) => {
    const text = '\x13 HYPERLINK \\l X \x14\x13 EMBED Equation.3 \x14\x01\x15' + suffix + '\x15\r';
    const direct = new Map([[text.lastIndexOf('\x14'), Buffer.concat([flag(0x80a), flag(0x856), docSprm(0x6a03, u32(700)),
      docSprm(0xca71, Buffer.concat([Buffer.of(size), Buffer.alloc(10)]))])]]);
    return fixture([[text]], { types: [88, 58], flags: [192, 128], paragraphStyle: 2, direct });
  };
  const valid = await read(t, sample(''));
  assert.equal(valid.text, '## $\\mathrm{x}$');
  const links = projectWordResource(valid.graph, 'links.txt', options);
  assert.deepEqual(links.lines, ['[binary/fields/1] #X']);
  for (const unsupported of [sample(' extra'), sample('', 9)]) {
    const other = await read(t, unsupported);
    assert.equal(other.graph.objects.some(object => object.kind === 'equation'), false);
  }
});

test('a legacy DOC character run with sprmCIstd pointing to a paragraph style does not fail formatting', async t => {
  const direct = new Map([[0, docSprm(0x4a30, Buffer.from([2, 0]))]]);
  const { graph, text } = await read(t, fixture([['Body\r']], { paragraphStyle: 2, direct }));
  assert.equal(text, '## Body');
  assert.equal(graph.issues.some(issue => issue.code === 'DOC_FORMATTING_PARTIAL'), false);
});

test('HFD hyperlink records must agree with the instruction, including the optional URLMoniker suffix', async t => {
  const address = 'https://example.org';
  const field = '\x13 HYPERLINK "' + address + '" \x01\x14caption\x15';
  const raw = field + ' ' + field + '\r';
  const spec = Buffer.concat([flag(0x855), flag(0x806), docSprm(0x6a03, u32(0))]);
  const direct = new Map([[raw.indexOf('\x01'), spec], [raw.lastIndexOf('\x01'), spec]]);
  const sample = (target, invalid = false) => {
    const payload = Buffer.concat([Buffer.from(target + '\0', 'utf16le'),
      Buffer.from('795881f43b1d7f48af2c825dc4852763', 'hex'), u32(Number(invalid), 0)]);
    const picture = Buffer.concat([Buffer.alloc(69), Buffer.from('d0c9ea79f9bace118c8200aa004ba90b', 'hex'),
      u32(2, 3), Buffer.from('e0c9ea79f9bace118c8200aa004ba90b', 'hex'), u32(payload.length), payload]);
    picture.writeUInt32LE(picture.length);
    picture.writeUInt16LE(68, 4);
    return fixture([[raw]], { direct, picture, types: [88, 88], flags: [128, 128], paragraphStyle: 2 });
  };
  const { graph, text } = await read(t, sample(address));
  assert.equal(text, '## caption caption');
  const valid = projectWordResource(graph, 'links.txt', options);
  assert.deepEqual(valid.lines, ['[binary/fields/1 · also fields 2] ' + address]);
  assert.equal(valid.itemCount, 2);
  assert.equal(graph.legacy.fieldEvidence.entries[0].provenance.hyperlink.matched, true);
  const rootPath = await read(t, sample(address + '/'));
  assert.equal(rootPath.graph.legacy.fieldEvidence.entries[0].provenance.hyperlink.match, 'http-root');
  assert.deepEqual(projectWordResource(rootPath.graph, 'links.txt', options).lines, valid.lines);
  for (const file of [sample(address + 'x'), sample(address + '/elsewhere'), sample(address, true)]) {
    const other = await read(t, file);
    assert.equal(other.text, text);
    const unresolved = projectWordResource(other.graph, 'links.txt', options);
    assert.equal(unresolved.itemCount, 0);
    assert.ok(unresolved.alerts.some(alert => alert.code === 'WORD_LINK_TARGET_UNRESOLVED'));
  }
});

test('header slots keep absent page results distinct from instruction-only text box equations', async t => {
  const main = 'Body\r', header = '\x13 PAGE \x15\r\r', box = '\x13 eq \\o\\ac(○,1)\x15\r\r';
  const f = fixture([[main], [header.slice(0, -1)], ['\r'], [box.slice(0, -1)], ['\r']], { paragraphStyle: 2, types: [33, 49], flags: [0, 0] });
  f.word.writeUInt32LE(main.length, 76);
  f.word.writeUInt32LE(header.length, 84);
  f.word.writeUInt32LE(box.length, 100);
  const boxes = Buffer.alloc(44);
  boxes.writeUInt32LE(2024, 14);
  pair(f, 11, 1200, u32(0, 0, 0, 0, 0, 0, 0, 0, 0, 0, header.length - 1, header.length - 1, header.length - 1, header.length + 2));
  pair(f, 16, 0, Buffer.alloc(0));
  pair(f, 17, 1300, Buffer.concat([u32(0, header.indexOf('\x15'), header.length + 1), Buffer.of(19, 33, 21, 0)]));
  pair(f, 56, 1400, Buffer.concat([u32(0, box.length - 1, box.length + 1), boxes]));
  pair(f, 57, 1500, Buffer.concat([u32(0, box.indexOf('\x15'), box.length + 1), Buffer.of(19, 49, 21, 0)]));
  const { graph } = await read(t, f);
  const { entries, issues } = graph.legacy.fieldEvidence;
  assert.deepEqual(entries.map(e => e.fieldType), [33, 49]);
  assert.equal(entries[0].resultStatus, 'missing');
  assert.equal(entries[0].storyRoute, undefined);
  assert.ok(!issues.some(e => e.code === 'DOC_FIELD_STORY_BOUNDARY'));
  assert.equal(entries[1].storyRoute, 'textboxes/1');
  assert.equal(entries[1].equation?.text, '①', JSON.stringify(entries[1].diagnostics));
  assert.match(projectWordResource(graph, 'stories/textboxes/1/reading.txt', options).lines.join(' '), /①/);
});

test('a visible PAGE result is labelled only in the footer that owns its exact saved character range', async t => {
  const main = 'Body\r', footer = '\x13 PAGE \x14iv\x15\r\r';
  const f = fixture([[main], [footer.slice(0, -1)], ['\r']], { paragraphStyle: 2, types: [33], flags: [128] });
  f.word.writeUInt32LE(main.length, 76);
  f.word.writeUInt32LE(footer.length, 84);
  pair(f, 11, 1200, u32(0, 0, 0, 0, 0, 0, 0, 0, 0, 0, footer.length - 1, footer.length - 1, footer.length - 1, footer.length + 2));
  pair(f, 16, 0, Buffer.alloc(0));
  pair(f, 17, 1300, Buffer.concat([u32(0, footer.indexOf('\x14'), footer.indexOf('\x15'), footer.length + 1), Buffer.of(19, 33, 20, 255, 21, 128)]));
  const { graph, text } = await read(t, f);
  assert.equal(text, '## Body');
  assert.equal(graph.legacy.fieldEvidence.entries[0].currentViewAdmission, 'accepted');
  assert.match(projectWordResource(graph, 'stories/footers/1/reading.txt', options).lines[0], /\[saved page number\] iv$/u);
  assert.equal(graph.legacy.fieldEvidence.entries[0].savedText, 'iv');
});

test('a Word picture storage joins independent shape anchors in one frame, ordinary DOC keeps their scopes', async t => {
  function file({ picture = true, mixed = false } = {}) {
    const ids = [1025, 1026, 1027, 1028];
    const doc = fieldFixture('\x08\x08\x08\x08\r', { direct: new Map(ids.map((_, i) => [i, flag(0x855)])) });
    if (picture) {
      const offset = doc.bytes.indexOf(Buffer.from('Root Entry', 'utf16le'));
      assert.ok(offset >= 512);
      Buffer.from('0709020000000000c000000000000046', 'hex').copy(doc.bytes, offset + 80);
    }
    const rects = [[100, 100, 820, 100], [100, 270, 820, 270], [700, 20, 820, 100], [100, 270, 220, 350]];
    const anchors = rects.map((r, i) => Buffer.concat([u32(ids[i], ...r), Buffer.of(mixed && i === 2 ? 0x72 : 0x74, 0), u32(0)]));
    const shape = (id, type, flags) => art(0xf004, 15, 0, art(0xf00a, 2, type, u32(id, flags)));
    const drawing = art(0xf003, 15, 0, Buffer.concat([shape(1024, 0, 5), ...ids.map(id => shape(id, 20, 0xa00))]));
    pair(doc, 40, 1100, Buffer.concat([u32(0, 1, 2, 3, 5), ...anchors]));
    pair(doc, 50, 1350, Buffer.concat([art(0xf000, 15, 0, Buffer.alloc(0)), Buffer.of(0), art(0xf002, 15, 0, drawing)]));
    return doc;
  }
  const { graph, text } = await read(t, file());
  assert.match(text, /⇌/u);
  const drawing = graph.objects.find(o => o.kind === 'drawing');
  assert.equal(drawing.locator.anchors.length, 4);
  assert.equal(drawing.attributes.binaryDiagram.items.length, 4);
  assert.ok(!graph.issues.some(i => i.code === 'DRAWING_CONTENT_UNSUPPORTED'));
  assert.deepEqual(projectWordResource(graph, 'drawings/1/reading.txt', options).lines, ['Geometry · ⇌']);
  for (const kind of [{ picture: false }, { mixed: true }]) assert.doesNotMatch((await read(t, file(kind))).text, /⇌/u);
});

function drawingFixture({ rotation = false, outside = false, incomplete = false } = {}) {
  const { data } = docPicfPngFixture();
  const direct = new Map([[0, flag(0x855)], [1, Buffer.concat([flag(0x855), docSprm(0x6a03, u32(0))])]]);
  const file = fieldFixture('\x08\x01\r', { picture: data, direct });
  const shape = (id, type, flags, ...extra) => art(0xf004, 15, 0, Buffer.concat([
    art(0xf00a, 2, type, u32(id, flags)), ...extra,
  ]));
  const group = (...shapes) => art(0xf003, 15, 0, Buffer.concat(shapes));
  const frame = (...bounds) => art(0xf009, 1, 0, u32(...bounds));
  const child = (...bounds) => art(0xf00f, 0, 0, u32(...bounds));
  const drawing = group(shape(1024, 0, 5, frame(0, 0, 200, 200)),
    group(shape(1025, 0, 0x201, frame(5, 10, 105, 110)),
      shape(1026, 20, 0xa02, child(5, 60, outside ? 150 : 105, 60),
        art(0xf00b, 3, 1, docSprm(rotation ? 4 : 0x1d1, u32(rotation ? 65536 : 1)))),
      ...(incomplete ? [art(0xf004, 15, 0, Buffer.alloc(0))] : []),
      group(shape(1027, 0, 0x243, frame(0, 0, 100, 100), child(10, 15, 50, 55)),
        shape(1028, 3, 0xa02, child(0, 0, 50, 50)))));
  pair(file, 40, 1100, Buffer.concat([u32(0, 3, 1025, 20, 100, 1460, 820), Buffer.alloc(6)]));
  pair(file, 50, 1200, Buffer.concat([art(0xf000, 15, 0, Buffer.alloc(0)), Buffer.of(0), art(0xf002, 15, 0, drawing)]));
  return file;
}

test('a single OfficeArt arrow uses direction and a unique paragraph-relative blank', async t => {
  function arrowFixture(text, flags = 0xa00, positioning = 0x74, dashed = false) {
    const body = '\x08' + text + '\r';
    const file = fieldFixture(body, { direct: new Map([[0, flag(0x855)]]) });
    const shape = (id, type, bits, ...extra) => art(0xf004, 15, 0, Buffer.concat([
      art(0xf00a, 2, type, u32(id, bits)), ...extra,
    ]));
    const props = Buffer.concat([docSprm(0x1d1, u32(1)), ...(dashed ? [docSprm(0x1ce, u32(1))] : [])]);
    const drawing = art(0xf003, 15, 0, Buffer.concat([shape(1024, 0, 5), shape(1025, 20, flags,
      art(0xf00b, 3, props.length / 6, props))]));
    pair(file, 40, 1100, Buffer.concat([u32(0, body.length, 1025, 480, 260, 980, 260), Buffer.of(positioning, 0), u32(0)]));
    pair(file, 50, 1200, Buffer.concat([art(0xf000, 15, 0, Buffer.alloc(0)), Buffer.of(0), art(0xf002, 15, 0, drawing)]));
    return read(t, file);
  }
  const value = 'X(a)      Y(b)';
  assert.equal((await arrowFixture(value)).text, '## X(a) → Y(b)');
  assert.equal((await arrowFixture(value, 0xa40)).text, '## X(a) ← Y(b)');
  assert.match((await arrowFixture(value, 0xa00, 0x74, true)).text, /floating dashed arrow →/u);
  for (const probe of [await arrowFixture(value, 0xa00, 0x70), await arrowFixture(value + '      Z(c)'),
    await arrowFixture('Some      unrelated headings')]) {
    assert.match(probe.text, / {6}.*\n\[floating arrow →\]/u);
  }
});

test('a binary drawing shares its text and image address, retaining the independent picture with the same ordinal', async t => {
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'geometry.doc'), store(drawingFixture()));
  const result = await h.call('read', { file_path: 'geometry.doc' });
  assert.equal(result.isError, false, JSON.stringify(result.error));
  assert.match(result.content[0].text, /schematic.*drawings\/1/);
  assert.match(result.content[0].text, /image figures\/1/);
  const file_path = result.value.root + '/drawings/1';
  const source = await h.call('read', { file_path });
  assert.equal(source.isError, false, JSON.stringify(source.error));
  assert.match(source.content[0].text, /arrow → \(center\) · top ellipse/);
  assert.doesNotMatch(source.content[0].text, /twips|#102[68]|1440/);
  const image = await h.call('read_image', { file_path, dpi: 144 });
  assert.equal(image.isError, false, JSON.stringify(image.error));
  assert.match(image.content[0].text, /source schematic.*152x80 px/);
  const repeated = await h.call('read_image', { file_path, dpi: 144 });
  assert.equal(repeated.isError, false, JSON.stringify(repeated.error));
  assert.equal(repeated.content[0].text, image.content[0].text);
  const original = await h.call('read_image', { file_path: result.value.root + '/figures/1' });
  assert.match(original.content[0].text, /saved preview, 2x3 px/);
  const again = await h.call('read', { file_path });
  assert.doesNotMatch(again.content[0].text, /read_image drawings\/1/);
});

test('invalid or rotated group geometry retains source anchors without offering an incomplete rendering', async t => {
  for (const file of [drawingFixture({ outside: true }), drawingFixture({ rotation: true }), drawingFixture({ incomplete: true })]) {
    const { graph, text } = await read(t, file);
    assert.doesNotMatch(text, /schematic/);
    const drawing = graph.objects.find(o => o.kind === 'drawing');
    assert.deepEqual(drawing.attributes.sourceShapes[0].frame, [5, 10, 105, 110]);
    assert.equal(drawing.attributes.binaryDiagram, undefined);
  }
});
