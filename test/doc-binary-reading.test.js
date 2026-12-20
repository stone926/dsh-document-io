import { decodeWordGraphStore } from '../dist/word/word-graph-store.js';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { docBinaryOperation } from '../dist/doc/doc-binary-operations.js';
import { openOriginalDoc } from '../dist/doc/doc-binary-source.js';
import { publishDocFieldPicture } from '../dist/doc/doc-field-picture.js';
import { minimalBinaryDoc as doctorBinaryDocument } from './binary-doc-fixture.js';
import { DEFAULTS } from '../dist/document-service.js';
import { OfficeWorker } from '../dist/office/office-worker-client.js';
import { projectWordReading } from '../dist/word/word-projector.js';
import sharp from 'sharp';
import { docBookmarkFixture } from './doc-bookmark-fixture.js';
import { docSprm, fieldFixture } from './doc-fields-fixture.js';
import { build } from './word-docx-fixture.js';

const hash = buffer => createHash('sha256').update(buffer).digest('hex');
const readJson = async file => JSON.parse(await readFile(file, 'utf8'));

async function workspace(t) {
  const directory = await mkdtemp(join(tmpdir(), 'doc-binary-reading-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  return { directory, source: join(directory, 'source.doc'), output: join(directory, 'output') };
}

function docWithPieces(pieces) {
  const bytes = doctorBinaryDocument(), document = bytes.subarray(1536, 5632), table = bytes.subarray(5632);
  document.fill(0, 2048);
  table.fill(0);
  const descriptors = 5 + (pieces.length + 1) * 4;
  const length = 4 + 12 * pieces.length;
  table[0] = 2;
  table.writeUInt32LE(length, 1);
  document.writeUInt32LE(length + 5, 154 + 33 * 8 + 4);
  let offset = 2048, cp = 0;
  for (const [index, { data, compressed }] of pieces.entries()) {
    const width = compressed ? 1 : 2;
    table.writeUInt32LE(cp, 5 + index * 4);
    table.writeUInt32LE(compressed ? 0x40000000 + offset * 2 : offset, descriptors + index * 8 + 2);
    data.copy(document, offset);
    offset += data.length;
    cp += data.length / width;
  }
  table.writeUInt32LE(cp, 5 + pieces.length * 4);
  document.writeUInt32LE(cp, 76);
  return bytes;
}

test('binary DOC resolves the selected PUA slot and keeps a full unrelated code and literal marker', async t => {
  const { source, output } = await workspace(t);
  const original = '\uf06c\uf06c\uf779 [U+F779]4\r';
  const bytes = fieldFixture(original, { direct: new Map([
    [0, docSprm(0x4a51, Buffer.of(1, 0))],
    [1, docSprm(0x4a5e, Buffer.of(1, 0))],
    [2, docSprm(0x4a51, Buffer.of(1, 0))],
    [original.length - 2, docSprm(0x4a4f, Buffer.of(1, 0))],
  ]) }).bytes;
  await writeFile(source, bytes);
  await docBinaryOperation('word_binary', source, output, {});
  const graph = decodeWordGraphStore(await readFile(join(output, 'word-graph.jsonl')));
  const reading = projectWordReading(graph, { uri: route => 'docio://test/' + route });
  assert.match(reading.lines.join('\n'), /λ\[unknown symbol\]\[unknown symbol\] \[U\+F779\]4/);
  const symbols = graph.representations.find(rep => rep.provenance.symbols).provenance.symbols;
  assert.deepEqual(symbols.map(({ cp, sourceCode, kind }) => [cp, sourceCode, kind]),
    [[0, 0xf06c, 'decoded'], [1, 0xf06c, 'unmapped'], [2, 0xf779, 'unmapped']]);
  assert.deepEqual(await readFile(source), bytes);
});

test('a unique, unchanged conversion paragraph retains the original DOC font bound to its PUA position', async t => {
  const { source, output } = await workspace(t);
  const prefix = 'The measured wavelength is ', marker = '\uf06c', suffix = ' for this instrument.';
  const raw = prefix + marker + suffix;
  const bytes = fieldFixture(raw + '\r', { direct: new Map([[prefix.length, docSprm(0x4a51, Buffer.of(1, 0))]]) }).bytes;
  await writeFile(source, bytes);
  const { artifacts } = await docBinaryOperation('word_legacy', source, output, {});
  const legacy = await readJson(join(output, artifacts.inventory));
  const candidates = legacy.symbolParagraphs[0].symbols;
  assert.deepEqual(candidates.map(({ code, cp, text }) => [code, cp, text]), [[0xf06c, prefix.length, 'λ']]);
  const part = (end = suffix) => `<x:p><x:r><x:t xml:space="preserve">${prefix}</x:t></x:r>
    <x:r><x:rPr><x:rFonts x:hAnsi="Times New Roman" x:cs="Symbol"/></x:rPr><x:t>${marker}</x:t></x:r>
    <x:r><x:t xml:space="preserve">${end}</x:t></x:r></x:p>`;
  const options = { origin: 'normalized', original: { legacy } };
  const graph = await build(part(), options);
  const proof = graph.representations.find(rep => rep.text === 'λ').provenance.mappings[0];
  assert.equal(proof.recovery.sourceLayer, 'original');
  assert.equal(proof.fontResolution.name, 'Symbol');
  assert.equal(proof.convertedFontResolution.name, 'Times New Roman');
  for (const body of [part(' for this other instrument.'), part() + part()]) {
    const unmatched = await build(body, options);
    const rep = unmatched.representations.find(item => item.text === '[unknown symbol]');
    assert.equal(rep.provenance.unresolvedCharacters[0].recovery.sourceLayer, 'normalized');
  }
  const duplicate = fieldFixture(raw + '\r' + raw + '\r', { direct: new Map([
    [prefix.length, docSprm(0x4a51, Buffer.of(1, 0))],
    [raw.length + 1 + prefix.length, docSprm(0x4a51, Buffer.of(1, 0))],
  ]) }).bytes;
  await writeFile(source, duplicate);
  const repeated = await docBinaryOperation('word_legacy', source, output, {});
  const original = await readJson(join(output, repeated.artifacts.inventory));
  assert.equal(original.symbolParagraphs, undefined);
  assert.ok((await build(part(), { origin: 'normalized', original: { legacy: original } }))
    .representations.some(rep => rep.text === '[unknown symbol]'));
});

test('DOC fallback retains field controls and byte ranges while reading saved results', async t => {
  const { source, output } = await workspace(t);
  const input = docWithPieces([
    { data: Buffer.from([0x3d, 0xd8]) },
    { data: Buffer.concat([Buffer.from([0x00, 0xde]), Buffer.from(' before \x13 IF \x13 DDEAUTO source\x14nested\x15 \x14visible\x15 ', 'utf16le')]) },
    { data: Buffer.concat([Buffer.from('café', 'latin1'), Buffer.from([0x97, 0xd7, 0x81, 0x0d])]), compressed: true },
  ]);
  await writeFile(source, input);
  const result = await docBinaryOperation('word_binary', source, output, {});
  const manifest = await readJson(join(output, result.artifacts.manifest));
  for (const item of manifest.files) {
    const data = await readFile(join(output, item.path));
    assert.equal(item.bytes, data.length);
    assert.equal(item.sha256, hash(data));
  }
  const graph = decodeWordGraphStore(await readFile(join(output, 'word-graph.jsonl')));
  const projected = projectWordReading(graph, { uri: route => 'docio://test/' + route });
  assert.match(projected.lines.join('\n'), /😀 before.*visible.*café—×\[unknown symbol\]/s);
  assert.doesNotMatch(projected.lines.join('\n'), /DDEAUTO|nested/);
  assert.doesNotMatch(projected.lines.join('\n'), /normalization|fallback/i);
  const firstRun = graph.objects.find(object => object.attributes.text?.startsWith('😀 before'));
  assert.deepEqual(firstRun.locator.ranges, [
    { pieceIndex: 0, offset: 2048, byteLength: 2 },
    { pieceIndex: 1, offset: 2050, byteLength: 18 },
  ]);
  assert.equal(firstRun.locator.cpEnd, 10);
  assert.ok(graph.issues.some(issue => issue.code === 'DOC_COMPRESSED_ENCODING_UNVERIFIED'));
  assert.equal(graph.source.sha256, hash(input));
  assert.deepEqual(await readFile(source), input);
});

test('native reading publishes a source-bound inventory for a Word 97 document', async t => {
  const { directory, source, output } = await workspace(t);
  const input = await readFile(new URL('./fixtures/office/simple.doc', import.meta.url));
  await writeFile(source, input);
  const result = await docBinaryOperation('word_legacy', source, output, {});
  const inventory = await readJson(join(output, result.artifacts.inventory));
  assert.equal(result.sourceSha256, hash(input));
  assert.deepEqual(inventory.streams.map(stream => stream.path), ['\x01CompObj', '\x05DocumentSummaryInformation', '\x05SummaryInformation', '1Table', 'WordDocument']);
  assert.equal(inventory.originalSha256, result.sourceSha256);
  await docBinaryOperation('word_binary', source, output, {});
  const graph = decodeWordGraphStore(await readFile(join(output, 'word-graph.jsonl')));
  assert.deepEqual(graph.legacy, inventory);
  assert.ok(graph.representations.some(rep => rep.text === 'This is a simple file created with Word 97-SR2.'));
  const undersized = join(directory, 'undersized');
  await assert.rejects(docBinaryOperation('word_binary', source, undersized, { maxArtifactBytes: 512 }), { code: 'DOCUMENT_TOO_LARGE' });
  assert.deepEqual(await readdir(undersized), []);
});

test('original DOC reading distinguishes omitted tail padding from missing live CFB bytes', async t => {
  const { directory, source, output } = await workspace(t);
  const input = Buffer.concat([doctorBinaryDocument(), Buffer.alloc(4)]);
  input.writeUInt32LE(18, 512 + 17 * 4);
  input.writeUInt32LE(0xfffffffe, 512 + 18 * 4);
  input.writeUInt32LE(4100, 1024 + 2 * 128 + 120);
  await writeFile(source, input);
  const original = await docBinaryOperation('word_legacy', source, output, {});
  const legacy = await readJson(join(output, original.artifacts.inventory));
  assert.equal(legacy.originalSha256, hash(input));
  assert.equal(legacy.streams.find(stream => stream.path === '0Table').bytes, 4100);
  const preparationDir = join(directory, 'preparation');
  const prepared = await docBinaryOperation('word_prepare_doc', source, preparationDir, {});
  assert.equal(prepared.modified, false);
  assert.equal(prepared.sourceSha256, hash(input));
  const preparation = await readJson(join(preparationDir, prepared.artifacts.preparation));
  assert.equal(preparation.diagnostics[0].code, 'DOC_BOOKMARK_CFB_UNSUPPORTED');
  await writeFile(source, input.subarray(0, -1));
  await assert.rejects(docBinaryOperation('word_legacy', source, output, {}), { code: 'DOCUMENT_CORRUPT' });
});

test('original DOC inventory keeps distinct CFB siblings with supplementary uppercase and lowercase scalars', async t => {
  const { source, output } = await workspace(t);
  const free = 0xffffffff, end = 0xfffffffe;
  const input = Buffer.concat([doctorBinaryDocument(), Buffer.alloc(512)]);
  const upper = String.fromCodePoint(0x10400), lower = String.fromCodePoint(0x10428);
  input.writeUInt32LE(18, 512 + 4);
  input.writeUInt32LE(end, 512 + 18 * 4);
  input.writeUInt32LE(3, 1024 + 2 * 128 + 68);
  function stream(offset, name, right) {
    input.writeUInt16LE(input.write(name + '\0', offset, 'utf16le'), offset + 64);
    input[offset + 66] = 2;
    input[offset + 67] = 1;
    input.writeUInt32LE(free, offset + 68);
    input.writeUInt32LE(right, offset + 72);
    input.writeUInt32LE(free, offset + 76);
    input.writeUInt32LE(end, offset + 116);
  }
  stream(1024 + 3 * 128, upper, 4);
  stream(input.length - 512, lower, free);
  await writeFile(source, input);
  const { artifacts } = await docBinaryOperation('word_legacy', source, output, {});
  const legacy = await readJson(join(output, artifacts.inventory));
  assert.deepEqual(legacy.streams.map(item => item.path), ['0Table', 'WordDocument', upper, lower]);
  const original = openOriginalDoc(source, {});
  try {
    assert.equal(original.file.entry(upper).name, upper);
    assert.equal(original.file.entry(lower).name, lower);
    assert.equal(original.file.entry('worddocument').name, 'WordDocument');
  } finally {
    original.file.close();
  }
});

test('Office worker inventories and bookmarks an equation under its CFB directory identity', async t => {
  const { directory, source, output } = await workspace(t);
  const worker = new OfficeWorker(DEFAULTS, directory);
  t.after(() => worker.dispose());
  const poolName = 'objeCTPOOL', equationName = 'Equat\u0131on Native';
  const { bytes, native } = docBookmarkFixture({ poolName, equationName, nestedEquation: true });
  const storage = poolName + '/_700', streamPath = storage + '/' + equationName;
  await writeFile(source, bytes);
  const result = await worker.request('word_legacy', { source, outputDir: output, format: 'doc' });
  const legacy = await readJson(join(output, result.artifacts.inventory));
  const [object] = legacy.objects, [field] = legacy.fieldEvidence.entries;
  assert.equal(object.locator.storage, storage);
  const nestedPath = storage + '/Aux/Equation Native';
  assert.deepEqual(object.embeddedSources.map(item => item.path), [nestedPath, streamPath]);
  assert.equal(object.embeddedSources[1].sha256, hash(native));
  assert.equal(object.embeddedMath[0].status, 'unavailable');
  assert.equal(object.embeddedMath[1].provenance.stream, equationName);
  assert.equal(field.storagePath, storage);
  assert.equal(field.storageRoute, object.route);
  assert.equal(field.equation.path, streamPath);
  assert.equal(field.equation.text, '\\mathrm{x}');
  const outputDir = join(directory, 'preparation');
  const prepared = await worker.request('word_prepare_doc', { source, outputDir, format: 'doc', originalDocSha256: result.sourceSha256 });
  const metadata = await readJson(join(outputDir, prepared.artifacts.preparation));
  assert.equal(metadata.status, 'prepared', JSON.stringify(metadata.diagnostics));
  assert.equal(metadata.mapping[0].storagePath, storage);
  assert.equal(metadata.mapping[0].streamSha256, hash(native));
  const copy = openOriginalDoc(join(outputDir, prepared.artifacts.source), {});
  try {
    const stream = copy.file.stream(streamPath);
    assert.deepEqual(stream.read(0, stream.size), native);
  } finally {
    copy.file.close();
  }
  const standalone = join(directory, 'standalone');
  const rebuilt = await worker.request('word_prepare_doc', { source, outputDir: standalone, format: 'doc' });
  assert.equal(rebuilt.preparedSha256, prepared.preparedSha256);
  const standaloneMetadata = await readJson(join(standalone, rebuilt.artifacts.preparation));
  assert.deepEqual({ ...standaloneMetadata, preparedPath: metadata.preparedPath, normalizationPath: metadata.normalizationPath }, metadata);
  assert.deepEqual(await readFile(source), bytes);
});

test('original cached picture publication checks identity and records its original field source', async () => {
  const pixels = Buffer.from([255, 0, 0, 255, 0, 255, 0, 127]);
  const png = await sharp(pixels, { raw: { width: 2, height: 1, channels: 4 } }).png().toBuffer();
  const field = {
    sourceId: 'field-1', sourceKind: 'cached-picture', mappingStatus: 'mapped', currentViewAdmission: 'accepted', diagnostics: [],
    originalSha256: '1'.repeat(64), locator: { stream: 'WordDocument', cpStart: 4, cpEnd: 10 },
    picture: { status: 'ready', mediaType: 'image/png', width: 2, height: 1, byteLength: png.length, sha256: hash(png),
      payloadBase64: png.toString('base64'), provenance: { stream: 'Data', displayRole: { status: 'verified', role: 'primary-display-pib' } } },
  };
  const graph = { schemaVersion: 'word-graph', representations: [], objects: [], stories: [], issues: [] };
  const object = { sourceId: 'picture', representationIds: [], attributes: {}, locator: {} };
  await assert.rejects(publishDocFieldPicture(graph, object, { ...field, currentViewAdmission: 'excluded' }, {}));
  await assert.rejects(publishDocFieldPicture(graph, object, { ...field, picture: { ...field.picture, sha256: '0'.repeat(64) } }, {}));
  assert.deepEqual(graph.representations, []);
  await publishDocFieldPicture(graph, object, field, {});
  const [representation] = graph.representations;
  assert.equal(representation.provenance.originalSha256, field.originalSha256);
  assert.deepEqual(representation.provenance.sourceField, field.locator);
  assert.equal(representation.provenance.pictureSha256, hash(png));
  assert.deepEqual(representation.artifact.source, { field: field.sourceId, backend: 'sharp' });
  assert.equal(representation.artifact.originalMediaType, 'image/png');
  assert.equal(representation.artifact.sourceSha256, hash(png));
});
