import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, readdir, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DigestFile } from '../dist/digest-file.js';
import { hash } from '../dist/resource-registry.js';
import { wordReadingOptions, writeWordBuild } from '../dist/word/word-build-output.js';
import { decodeWordGraphStore } from '../dist/word/word-graph-store.js';
import { projectWordReading } from '../dist/word/word-projector.js';
import { addWordSourceAlerts, hasOriginalFieldEquations, isBodyReading, isStoredWordLeaf, storedViewBytes, storedWordView, writeStoredView } from '../dist/word/word-reading-view.js';


const MAX = 16 * 1024 * 1024;
const limits = { lineWidth: 2000, maxOutputBytes: 1024 * 1024, maxTableRowBytes: 64 * 1024, grid: {} };
const uri = route => `docio://fixture.docx/${route}`;

function graph(lines = ['first', 'second'], source = { format: 'docx', origin: 'original', sha256: 'a'.repeat(64) }) {
  const value = { schemaVersion: 'word-graph-v1', source, stories: [{ id: 'body', route: 'body', kind: 'body', rootIds: [] }], objects: [], representations: [], issues: [], inventory: {}, coverage: {} };
  for (const [index, text] of lines.entries()) {
    const paragraph = `p${index}`, run = `t${index}`;
    value.stories[0].rootIds.push(paragraph);
    value.objects.push({ sourceId: paragraph, kind: 'paragraph', storyId: 'body', parentId: null, route: `body/paragraphs/${index + 1}`,
      locator: { kind: 'ooxml', origin: 'original', part: 'word/document.xml', nodePath: [0, index] }, childIds: [run], attributes: {}, representationIds: [], issueIds: [] },
    { sourceId: run, kind: 'text', storyId: 'body', parentId: paragraph, route: `body/texts/${index + 1}`,
      locator: { kind: 'ooxml', origin: 'original', part: 'word/document.xml', nodePath: [0, index, 0] }, childIds: [], attributes: { text, disposition: 'represented' },
      representationIds: [`r${index}`], issueIds: [] });
    value.representations.push({ id: `r${index}`, sourceId: run, kind: 'text', text, status: 'ready', admission: 'accepted' });
  }
  return value;
}
const picture = (value, count = 1) => {
  for (let index = 1; index <= count; index++) {
    const paragraph = `picture-paragraph-${index}`, id = `picture-${index}`;
    value.stories[0].rootIds.push(paragraph);
    value.objects.push({ sourceId: paragraph, kind: 'paragraph', storyId: 'body', parentId: null, route: `body/paragraphs/${1000 + index}`,
      locator: { kind: 'ooxml', origin: 'original', part: 'word/document.xml', nodePath: [0, 1000 + index] }, childIds: [id], attributes: {}, representationIds: [], issueIds: [] },
    { sourceId: id, kind: 'picture', storyId: 'body', parentId: paragraph, route: `body/figures/${index}`,
      locator: { kind: 'ooxml', origin: 'original', part: 'word/document.xml', nodePath: [0, 1000 + index, 0] }, childIds: [], attributes: { disposition: 'unresolved' },
      representationIds: [], issueIds: [] });
  }
  return value;
};
const resource = () => ({ type: 'text', lines: ['line'], references: [], alerts: [{ code: 'EXISTING', severity: 'info', message: 'kept' }] });

async function directory(t) {
  const path = await mkdtemp(join(tmpdir(), 'word-build-output-'));
  t.after(() => rm(path, { recursive: true, force: true }));
  return path;
}

test('the body reading has two routes and the leaves whose projection is stored are text leaves of objects', () => {
  for (const route of ['reading.txt', 'body/reading.txt']) assert.equal(isBodyReading(route), true, route);
  for (const route of ['binary/body/reading.txt', 'headers/1/reading.txt', 'review/reading.txt', 'reading.txt/x', 'index.txt']) assert.equal(isBodyReading(route), false, route);
  for (const route of ['reading.txt', 'body/paragraphs/1/reading.txt', 'body/equations/2/latex.txt', 'body/equations/2/candidate.txt', 'body/tables/1/grid.txt', 'review/reading.txt']) {
    assert.equal(isStoredWordLeaf(route), true, route);
  }
  for (const route of ['index.txt', 'issues.txt', 'data.json', 'body/paragraphs/1/data.json', 'body/paragraphs/1/recovery.txt', 'body/paragraphs/1/source.xml', 'diagnostics.json']) {
    assert.equal(isStoredWordLeaf(route), false, route);
  }
});

test('a stored view is the JSON of its fields, written a slice of a long list at a time', async t => {
  const lines = Array.from({ length: 20_000 }, (_, index) => `line ${index} 正文 "quoted" \\ ${'x'.repeat(index % 7)}`);
  const view = { type: 'text', lines, references: [{ uri: uri('index.txt'), label: 'Index' }], alerts: [], sealed: true, skipped: undefined,
    spans: Array.from({ length: 8193 }, (_, index) => [index, null, { nested: [index] }]), wordReadSummary: { graphArtifact: 'g.jsonl' } };
  const bytes = storedViewBytes(view, MAX);
  assert.equal(bytes.toString(), JSON.stringify(view));
  assert.deepEqual(JSON.parse(bytes.toString()).lines, lines);
  for (const value of [{}, { lines: [] }, { lines: Array(8192).fill('a') }, { lines: Array(8193).fill('a') }, { lines: Array(16384).fill('a') }, { only: undefined }]) {
    assert.equal(storedViewBytes(value, MAX).toString(), JSON.stringify(value));
  }
  assert.throws(() => storedViewBytes(view, bytes.length - 1), { code: 'DOCUMENT_TOO_LARGE' });
  assert.equal(storedViewBytes(view, bytes.length).length, bytes.length);
  const file = join(await directory(t), 'reading.json');
  assert.deepEqual(writeStoredView(view, file, MAX), { bytes: bytes.length, sha256: hash(bytes) });
  assert.deepEqual(await readFile(file), bytes);
  assert.throws(() => writeStoredView(view, file, MAX), { code: 'EEXIST' });
  assert.throws(() => writeStoredView(view, join(file, '..', 'small.json'), 100), { code: 'DOCUMENT_TOO_LARGE' });
});

test('a digest file keeps the size and digest of what was written and refuses text past its limit', async t => {
  const path = await directory(t), tooLarge = () => { throw Object.assign(new Error('limit'), { code: 'LIMIT' }); };
  const pieces = ['head ', '正文 '.repeat(100_000), 'tail', ''], expected = Buffer.from(pieces.join(''));
  const output = new DigestFile(join(path, 'whole.txt'), expected.length, tooLarge);
  for (const piece of pieces) output.write(piece);
  assert.deepEqual(output.finish(), { bytes: expected.length, sha256: hash(expected) });
  output.close();
  assert.deepEqual(await readFile(join(path, 'whole.txt')), expected);
  const limited = new DigestFile(join(path, 'limited.txt'), 4, tooLarge);
  limited.write('four');
  assert.throws(() => limited.write('!'), { code: 'LIMIT' });
  limited.close();
  assert.throws(() => new DigestFile(join(path, 'whole.txt'), 10, tooLarge), { code: 'EEXIST' });
});

test('the stored view of a leaf leaves the graph out and summarizes the graph artifact it belongs to', () => {
  const value = graph(), projected = projectWordReading(value, { ...limits, uri });
  const view = storedWordView(projected, value, 'docx', 'f'.repeat(64) + '.jsonl', projected.coverage);
  assert.equal(view.raw, undefined);
  assert.ok(projected.raw, 'the projected leaf keeps its graph');
  assert.deepEqual(view.lines, ['first', 'second']);
  assert.deepEqual(Object.keys(view.wordReadSummary), ['graphArtifact', 'sourceHash', 'accounting', 'hasOriginalFields']);
  assert.equal(view.wordReadSummary.graphArtifact, 'f'.repeat(64) + '.jsonl');
  assert.equal(view.wordReadSummary.sourceHash, 'a'.repeat(64));
  assert.equal(view.wordReadSummary.hasOriginalFields, false);
  assert.equal(view.wordReadSummary.accounting.scope, 'document source');
  assert.equal(view.wordReadSummary.accounting.issueCount, 0);
  assert.deepEqual(storedWordView(projected, value, 'docx', 'g.jsonl').wordReadSummary.accounting, view.wordReadSummary.accounting, 'the coverage of the graph is computed when the caller has none');
  assert.equal(storedWordView(projected, value, 'docx', undefined).wordReadSummary, undefined);
  const normalized = graph(['x'], { format: 'docx', origin: 'normalized', sha256: 'b'.repeat(64), originalSha256: 'c'.repeat(64) });
  const summary = storedWordView(projectWordReading(normalized, { ...limits, uri }), normalized, 'doc', 'g.jsonl').wordReadSummary;
  assert.equal(summary.sourceHash, 'c'.repeat(64));
  assert.equal(summary.accounting.scope, 'normalized DOCX source');
});

test('the inventory of the binary document says whether a field equation was read', () => {
  const value = graph();
  assert.equal(hasOriginalFieldEquations(value), false);
  value.legacy = { fieldEvidence: { entries: [{ sourceId: 'legacy-field-1' }, { sourceId: 'legacy-field-2', equation: { text: '' } }] } };
  assert.equal(hasOriginalFieldEquations(value), false);
  value.legacy.fieldEvidence.entries.push({ sourceId: 'legacy-field-3', equation: { text: 'x^2' } });
  assert.equal(hasOriginalFieldEquations(value), true);
});

test('a leaf states where its source came from: image-only text, a converted binary document, a recovered container', () => {
  const codes = (value, format, route = 'reading.txt') => { const leaf = resource(); addWordSourceAlerts(leaf, value, format, route, uri); return leaf.alerts; };
  assert.deepEqual(codes(graph(), 'docx').map(alert => alert.code), ['EXISTING']);
  assert.deepEqual(codes(picture(graph()), 'docx').map(alert => alert.code), ['EXISTING'], 'a picture beside text leaves the reading usable');
  const imageOnly = picture(graph(['   ']));
  const [blocking, existing] = codes(imageOnly, 'docx');
  assert.deepEqual([blocking.code, blocking.impact, existing.code], ['WORD_IMAGE_ONLY_TEXT', 'blocking', 'EXISTING']);
  assert.ok(blocking.message.includes(uri('layout/index.txt')));
  assert.deepEqual(codes(imageOnly, 'docx', 'body/reading.txt')[0].code, 'WORD_IMAGE_ONLY_TEXT');
  assert.deepEqual(codes(imageOnly, 'docx', 'index.txt').map(alert => alert.code), ['EXISTING']);
  const candidate = picture(graph([]));
  candidate.representations.push({ id: 'c', sourceId: 'picture-1', role: 'candidate', admission: 'accepted', text: 'candidate text' }, { id: 'r', sourceId: 'picture-1', admission: 'rejected', text: 'rejected text' });
  assert.equal(codes(candidate, 'docx')[0].code, 'WORD_IMAGE_ONLY_TEXT', 'candidate and rejected text is no reading text');

  const normalized = graph();
  let [first] = codes(normalized, 'doc', 'index.txt');
  assert.deepEqual([first.code, first.impact, first.params], ['WORD_NORMALIZED_SOURCE', 'none', undefined]);
  normalized.originalFieldBindings = { bindings: [{}, {}, {}] };
  [first] = codes(normalized, 'doc');
  assert.deepEqual(first.params, { boundFields: 3 });
  assert.match(first.message, /with 3 original field equations bound/);
  normalized.normalization = { fallback: 'original-binary-static' };
  [first] = codes(normalized, 'doc');
  assert.deepEqual([first.code, first.impact], ['WORD_BINARY_FALLBACK', 'degraded']);
  normalized.legacy = { warnings: ['Sector chain was repaired.', 'Directory entry was skipped.'] };
  assert.deepEqual(codes(normalized, 'doc').map(alert => [alert.code, alert.message]), [['WORD_BINARY_FALLBACK', first.message], ['EXISTING', 'kept'],
    ['WORD_CONTAINER_RECOVERED', 'Sector chain was repaired.'], ['WORD_CONTAINER_RECOVERED', 'Directory entry was skipped.']]);
  const both = codes(imageOnly, 'doc').map(alert => alert.code);
  assert.deepEqual(both, ['WORD_NORMALIZED_SOURCE', 'WORD_IMAGE_ONLY_TEXT', 'EXISTING']);
});

test('a build stores the graph and the view of the body reading that addresses the alias of its request', async t => {
  const outputDir = await directory(t), value = graph(['first', 'second']);
  value.issues.push({ id: 'i', sourceId: 't0', code: 'SYMBOL_PUA_UNMAPPED', message: 'unmapped', knownLoss: true });
  const request = { source: join(outputDir, 'source.docx'), outputDir, origin: 'original', reading: { alias: 'a #%.docx', format: 'docx', limits } };
  const built = writeWordBuild(value, request, MAX);
  assert.deepEqual(Object.keys(built), ['sourceSha256', 'graph', 'metadataKnownLoss', 'reading']);
  assert.equal(built.metadataKnownLoss, true);
  assert.equal(built.sourceSha256, 'a'.repeat(64));
  assert.deepEqual((await readdir(outputDir)).sort(), ['reading.json', 'word-graph.jsonl']);
  const stored = await readFile(join(outputDir, built.graph.file)), view = await readFile(join(outputDir, built.reading.file));
  assert.deepEqual(built.graph, { file: 'word-graph.jsonl', bytes: stored.length, sha256: hash(stored) });
  assert.deepEqual(built.reading, { file: 'reading.json', bytes: view.length, sha256: hash(view) });
  assert.deepEqual(decodeWordGraphStore(stored), JSON.parse(JSON.stringify(value)));
  const reading = JSON.parse(view);
  assert.deepEqual(reading.lines, ['first', 'second']);
  assert.equal(reading.raw, undefined);
  assert.equal(reading.wordReadSummary.graphArtifact, `${built.graph.sha256}.jsonl`);
  assert.equal(reading.wordReadSummary.accounting.issueCount, 1);
  assert.equal(reading.wordReadSummary.accounting.knownLossCount, 1);
  assert.ok(reading.references.length > 0);
  assert.ok(reading.references.every(reference => reference.uri.startsWith('docio://a%20%23%25.docx/')));
  assert.equal(wordReadingOptions(request.reading).uri('index.txt'), 'docio://a%20%23%25.docx/index.txt');
  assert.throws(() => wordReadingOptions(request.reading).uri('not/a/route'), { code: 'DOCUMENT_INVALID_URI' });
  assert.throws(() => writeWordBuild(value, request, MAX), { code: 'EEXIST' }, 'a build writes into an output directory of its own');
});

test('源图的投影协议错误不会被当成阅读超预算', async t => {
  const outputDir = await directory(t), value = graph();
  value.stories[0].rootIds.push('unknown');
  assert.throws(() => writeWordBuild(value, { source: 's', outputDir, origin: 'original', reading: { alias: 'bad.docx', format: 'docx', limits } }, MAX),
    { code: 'DOCUMENT_WORKER_PROTOCOL' });
});

test('a build of a normalized package carries what the host recorded and states both digests', async t => {
  const outputDir = await directory(t);
  const value = graph(['converted'], { format: 'docx', origin: 'normalized', sha256: 'b'.repeat(64), originalSha256: 'c'.repeat(64) });
  const normalization = { execution: 'ready', sourceSha256: 'c'.repeat(64), sourceArtifact: 'b'.repeat(64) + '.docx' };
  const built = writeWordBuild(value, { source: 's', outputDir, origin: 'normalized', normalization, reading: { alias: 'old.doc', format: 'doc', limits } }, MAX);
  assert.deepEqual([built.sourceSha256, built.originalSha256], ['b'.repeat(64), 'c'.repeat(64)]);
  const stored = decodeWordGraphStore(await readFile(join(outputDir, 'word-graph.jsonl')));
  assert.deepEqual(stored.normalization, normalization);
  assert.equal(Object.keys(stored).at(-1), 'normalization');
  const reading = JSON.parse(await readFile(join(outputDir, 'reading.json')));
  assert.equal(reading.alerts[0].code, 'WORD_NORMALIZED_SOURCE');
  assert.equal(reading.wordReadSummary.sourceHash, 'c'.repeat(64));
});

test('a body reading that does not fit its limits leaves the graph stored alone; a graph beyond its budget is refused', async t => {
  const outputDir = await directory(t), value = graph(Array.from({ length: 50 }, (_, index) => `line ${index}`));
  const request = { source: 's', outputDir, origin: 'original', reading: { alias: 'big.docx', format: 'docx', limits: { ...limits, maxOutputBytes: 32 } } };
  const built = writeWordBuild(value, request, MAX);
  assert.deepEqual(Object.keys(built), ['sourceSha256', 'graph']);
  assert.deepEqual(await readdir(outputDir), ['word-graph.jsonl']);
  const other = await directory(t);
  assert.throws(() => writeWordBuild(value, { ...request, outputDir: other }, 256), { code: 'DOCUMENT_TOO_LARGE' });
  const third = await directory(t), marked = picture(graph(['text']), 200), wide = { alias: `${'长'.repeat(120)}.docx`, format: 'docx', limits };
  const whole = writeWordBuild(marked, { ...request, outputDir: await directory(t), reading: wide }, MAX);
  assert.ok(whole.reading.bytes > whole.graph.bytes, 'the view of this graph is larger than its store');
  const tight = writeWordBuild(marked, { ...request, outputDir: third, reading: wide }, whole.graph.bytes);
  assert.equal(tight.reading, undefined);
  assert.deepEqual(await readdir(third), ['word-graph.jsonl'], 'a view that could not be completed leaves no file');
});
