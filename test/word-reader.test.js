import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, mkdir, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { gzipSync } from 'node:zlib';
import { zipSync, strToU8 } from 'fflate';
import sharp from 'sharp';
import { DEFAULTS, DocumentService } from '../dist/document-service.js';
import { DocumentError } from '../dist/errors.js';
import { hash } from '../dist/resource-registry.js';
import { decodeWordGraphStore } from '../dist/word/word-graph-store.js';
import { WordReader } from '../dist/word/word-reader.js';
import { R, docx, packageParts, zip } from './word-docx-fixture.js';


const limits = { lineWidth: 2000, maxOutputBytes: 1024 * 1024, maxTableRowBytes: 64 * 1024, grid: {} };
const reading = { alias: 'reader fixture.docx', format: 'docx', limits };

async function setup(t, { config = {} } = {}) {
  const directory = await mkdtemp(join(tmpdir(), 'word-reader-test-'));
  const reader = new WordReader({ ...DEFAULTS, ...config });
  t.after(async () => { await reader.dispose(); await rm(directory, { recursive: true, force: true }); });
  let jobs = 0;
  return {
    reader, directory,
    async stored(name, bytes) {
      const file = join(directory, name);
      await writeFile(file, bytes);
      return { file, sha256: hash(bytes) };
    },
    async request(bytes, extra = {}) {
      const outputDir = join(directory, `job-${++jobs}`), source = join(outputDir, 'source.docx');
      await mkdir(outputDir);
      await writeFile(source, bytes);
      return { source, outputDir, origin: 'original', reading, ...extra };
    },
  };
}

const inlineMath = '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>';
const embeddedObject = '<x:r><x:object><o:OLEObject ProgID="Equation.3" Type="Embed"/></x:object></x:r>';
const oleDocument = () => docx('<x:p>' + embeddedObject + '</x:p>');

async function threadStarted(reader) {
  while (!reader.thread.live) await new Promise(resolve => setImmediate(resolve));
}

const png = (width, height) => sharp({ create: { width, height, channels: 3, background: { r: 200, g: 20, b: 20 } } }).png().toBuffer();
const pictureBody = '<x:p><x:r><x:t>before</x:t><x:drawing><a:graphic><a:graphicData><a:blip r:embed="rId5"/></a:graphicData></a:graphic></x:drawing></x:r></x:p>';
const picturePackage = image => zip(packageParts(pictureBody, { extra: { 'word/media/image1.png': image }, rels: [['rId5', `${R}image`, 'media/image1.png', false]] }));

test('a build stores the graph and the body reading of a package in its output directory', async t => {
  const { reader, request } = await setup(t), bytes = docx('<x:p><x:r><x:t>first line</x:t></x:r></x:p><x:p><x:r><x:t>second line</x:t></x:r></x:p>');
  const job = await request(bytes), built = await reader.build(job);
  assert.equal(built.sourceSha256, hash(bytes));
  assert.equal(built.originalSha256, undefined);
  assert.deepEqual(Object.keys(built), ['sourceSha256', 'graph', 'metadataKnownLoss', 'reading']);
  assert.equal(built.metadataKnownLoss, false);
  const stored = await readFile(join(job.outputDir, built.graph.file)), view = await readFile(join(job.outputDir, built.reading.file));
  assert.deepEqual([built.graph.bytes, built.graph.sha256], [stored.length, hash(stored)]);
  assert.deepEqual([built.reading.bytes, built.reading.sha256], [view.length, hash(view)]);
  const graph = decodeWordGraphStore(stored), projected = JSON.parse(view);
  assert.equal(graph.source.sha256, hash(bytes));
  assert.deepEqual(graph.objects.filter(object => object.kind === 'text').map(object => object.attributes.text), ['first line', 'second line']);
  assert.deepEqual(projected.lines, ['first line', 'second line']);
  assert.equal(projected.raw, undefined);
  assert.deepEqual(projected.wordReadSummary.graphArtifact, `${built.graph.sha256}.jsonl`);
  assert.equal(projected.wordReadSummary.sourceHash, hash(bytes));
  assert.ok(projected.references.every(reference => reference.uri.startsWith('docio://reader%20fixture.docx/')));
});

test('a normalized Word build verifies the decoded original inventory bytes', async t => {
  const { reader, stored, request } = await setup(t);
  const originalSha256 = 'a'.repeat(64);
  const legacy = Buffer.from(JSON.stringify({ originalSha256, objects: [], sourceDescription: 'doc'.repeat(2048) }));
  const compressed = await stored('original-inventory.json', gzipSync(legacy));
  const bytes = docx('<x:p/>');
  const job = await request(bytes, { origin: 'normalized', original: { legacy: { ...compressed, sha256: hash(legacy) } } });
  assert.equal((await reader.build(job)).originalSha256, originalSha256);
  const bad = await request(bytes, { origin: 'normalized', original: { legacy: compressed } });
  await assert.rejects(reader.build(bad), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
});

test('the Word reader releases an idle PDF process before starting work', async t => {
  const { directory, request } = await setup(t);
  const service = new DocumentService({}, { workspace: directory });
  try {
    await service.ready;
    const job = await request(docx('<x:p/>'));
    await service.pdfTextWorker.request('health', { backend: 'pdf-text' }, { timeoutMs: 20000 });
    const generation = service.pdfTextWorker.generation;
    assert.equal((await service.wordReader.build(job)).sourceSha256, hash(await readFile(job.source)));
    assert.ok(service.pdfTextWorker.generation > generation);
  } finally { await service.close(); }
});

test('an evidence deadline retains a completed build result, but cancellation and early deadlines propagate', async t => {
  const { reader, request } = await setup(t);
  const bytes = docx('<x:p><x:r><x:t>evidence build</x:t></x:r></x:p>');
  const job = await request(bytes, { evidence: 'meta/ir.json', skipReading: true });
  const completed = await reader.build({ ...job, evidence: undefined });
  const deadline = new DocumentError('DOCUMENT_TIMEOUT', 'test timeout', { stage: 'build', retryable: true });
  reader.run = async (_task, _signal, _transfer, graphReady) => { graphReady(completed); throw deadline; };
  const result = await reader.build(job);
  assert.deepEqual(result.graph, completed.graph);
  assert.equal(result.sourceSha256, completed.sourceSha256);
  assert.equal(result.evidence, undefined);
  assert.equal(result.evidenceError.code, 'DOCUMENT_TIMEOUT');
  assert.equal(result.evidenceError.stage, 'evidence');
  assert.equal(result.evidenceError.retryable, true);
  const cancel = new AbortController();
  reader.run = async (_task, _signal, _transfer, graphReady) => { graphReady(completed); cancel.abort(); throw deadline; };
  await assert.rejects(reader.build(job, cancel.signal), { code: 'FS_ABORTED' });
  reader.run = async () => { throw deadline; };
  await assert.rejects(reader.build(job), { code: 'DOCUMENT_TIMEOUT', stage: 'build' });
  const stopped = new AbortController();
  const cleanupFailure = new DocumentError('DOCUMENT_PROCESS_CLEANUP_FAILED', 'Worker still owns the source.');
  reader.run = async (_task, _signal, _transfer, graphReady) => { graphReady(completed); stopped.abort(); throw cleanupFailure; };
  await assert.rejects(reader.build(job, stopped.signal), error => error === cleanupFailure);
});

test('the Word worker reads OMML and EQ fields together', async t => {
  const { reader, request } = await setup(t);
  const job = await request(docx('<x:p><x:r><x:t>area </x:t></x:r>' + inlineMath
    + '<x:fldSimple x:instr=" EQ \\f(1,2) "/></x:p>'));
  const built = await reader.build(job);
  const graph = decodeWordGraphStore(await readFile(join(job.outputDir, built.graph.file)));
  const equation = graph.objects.find(object => object.kind === 'equation');
  for (const role of ['source-text', 'reading']) {
    assert.ok(equation.representationIds.includes(equation.sourceId + ':representation:' + role));
  }
  const reading = JSON.parse(await readFile(join(job.outputDir, built.reading.file)));
  assert.match(reading.lines.join('\n'), /area \$x\$/);
  assert.match(reading.lines.join('\n'), /\\frac\{1\}\{2\}/);
});

test('native OMML and an unavailable embedded equation keep separate source evidence', async t => {
  const { reader, request } = await setup(t);
  const job = await request(docx('<x:p>' + inlineMath + embeddedObject + '</x:p>'));
  const built = await reader.build(job);
  const graph = decodeWordGraphStore(await readFile(join(job.outputDir, built.graph.file)));
  assert.ok(graph.representations.some(rep => rep.kind === 'latex' && rep.role === 'reading' && rep.text === 'x'));
  assert.ok(graph.issues.some(issue => issue.code === 'EMBEDDED_MATH_DECODE_FAILED' && issue.details.code === 'MTEF_SOURCE_UNAVAILABLE'));
});

test('a package that is not a Word document fails with the code of its defect', async t => {
  const { reader, request } = await setup(t);
  await assert.rejects(reader.build(await request(Buffer.from('not a package'))), error => {
    assert.match(error.code, /^DOCUMENT_/);
    assert.ok(error instanceof DocumentError);
    return true;
  });
  await assert.rejects(reader.build(await request(docx('<x:p/>'), { source: join(tmpdir(), 'word-reader-missing-source.docx') })),
    { code: 'DOCUMENT_OPERATION_FAILED', message: 'Word document processing failed.' });
});

test('a graph beyond the nesting depth limit is refused and a body reading beyond its limits leaves the graph', async t => {
  const body = Array.from({ length: 40 }, (_, index) => `<x:p><x:r><x:t>line ${index}</x:t></x:r></x:p>`).join('');
  const small = await setup(t, { config: { maxNestingDepth: 2 } });
  await assert.rejects(small.reader.build(await small.request(docx(body))), { code: 'DOCUMENT_TOO_LARGE' });
  const { reader, request } = await setup(t);
  const built = await reader.build(await request(docx(body), { reading: { ...reading, limits: { ...limits, maxOutputBytes: 16 } } }));
  assert.ok(built.graph.bytes > 0);
  assert.equal(built.reading, undefined);
});

test('parts and XML evidence are read from a stored package whose digest is verified', async t => {
  const { reader, stored } = await setup(t), image = await png(3, 2);
  const bytes = picturePackage(image), source = await stored('package.docx', bytes);
  assert.deepEqual(await reader.parts(source, ['word/media/image1.png', 'word/missing.bin', 'word/document.xml']),
    [image, undefined, Buffer.from(packageParts(pictureBody)['word/document.xml'])]);
  const paragraph = { locator: { kind: 'ooxml', part: 'word/document.xml', nodePath: [0, 0] }, attributes: { sourceXmlKind: 'reserialized-fragment', other: 'not sent' } };
  const absent = { locator: { kind: 'ooxml', part: 'word/document.xml', nodePath: [0, 7] }, attributes: { sourceXmlKind: 'reserialized-fragment' } };
  const unevidenced = { locator: paragraph.locator, attributes: {} };
  const [xml, ...others] = await reader.sourceXml(source, [paragraph, absent, unevidenced]);
  assert.match(xml, /^<x:p xmlns:x="[^"]+"/);
  assert.match(xml, /<x:t>before<\/x:t>/);
  assert.deepEqual(others, [undefined, undefined]);
  const other = await stored('other.docx', docx('<x:p><x:r><x:t>other package</x:t></x:r></x:p>'));
  assert.match((await reader.sourceXml(other, [paragraph]))[0], /other package/);
  assert.match((await reader.sourceXml(source, [paragraph]))[0], /before/);
  await assert.rejects(reader.parts({ file: other.file, sha256: source.sha256 }, ['word/document.xml']), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  await writeFile(source.file, Buffer.concat([bytes, Buffer.from('appended')]));
  await assert.rejects(reader.sourceXml(source, [paragraph]), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
});

test('a raster preview is the saved image as PNG pixels of the stated dimensions', async t => {
  const { reader, stored } = await setup(t), image = await png(3, 2), jpeg = await sharp(image).jpeg().toBuffer();
  const source = await stored('package.docx', picturePackage(image));
  const request = { image: { package: source, part: 'word/media/image1.png' }, bytes: image.length, sha256: hash(image), width: 3, height: 2 };
  const preview = await reader.preview(request);
  assert.deepEqual(await sharp(preview).metadata().then(({ format, width, height }) => [format, width, height]), ['png', 3, 2]);
  assert.deepEqual((await sharp(preview).raw().toBuffer()).subarray(0, 3), Buffer.from([200, 20, 20]));
  const fromBytes = await reader.preview({ image: { bytes: jpeg }, bytes: jpeg.length, sha256: hash(jpeg), width: 3, height: 2 });
  assert.deepEqual(await sharp(fromBytes).metadata().then(({ format, width, height }) => [format, width, height]), ['png', 3, 2]);
  assert.equal(jpeg.length > 0, true, 'the caller keeps the bytes it sent');
  await assert.rejects(reader.preview({ ...request, width: 4 }), { code: 'DOCUMENT_RENDER_FAILED' });
  await assert.rejects(reader.preview({ ...request, sha256: 'f'.repeat(64) }), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  await assert.rejects(reader.preview({ ...request, image: { package: source, part: 'word/media/missing.png' } }), error => error instanceof DocumentError);
  const damaged = Buffer.concat([image.subarray(0, 40), Buffer.alloc(12)]);
  await assert.rejects(reader.preview({ image: { bytes: damaged }, bytes: damaged.length, sha256: hash(damaged), width: 3, height: 2 }), { code: 'DOCUMENT_RENDER_FAILED' });
  const large = await setup(t, { config: { maxImagePixels: 4 } });
  await assert.rejects(large.reader.preview({ image: { bytes: image }, bytes: image.length, sha256: hash(image), width: 3, height: 2 }), error => error instanceof DocumentError);
});

test('a cancelled request stops its thread and the next request is answered', async t => {
  const { reader, request, stored } = await setup(t), bytes = docx('<x:p><x:r><x:t>kept</x:t></x:r></x:p>');
  const before = new AbortController();
  before.abort();
  await assert.rejects(reader.build(await request(bytes), before.signal), { code: 'FS_ABORTED' });
  const during = new AbortController();
  const pending = assert.rejects(reader.build(await request(oleDocument()), during.signal), { code: 'FS_ABORTED' });
  await threadStarted(reader);
  during.abort();
  await pending;
  assert.equal(reader.thread.live, undefined);
  assert.ok((await reader.build(await request(bytes))).reading);
  const source = await stored('package.docx', bytes);
  assert.equal((await reader.parts(source, ['word/document.xml']))[0].length > 0, true);
});

test('a request that exceeds its deadline fails as retryable and does not block the next one', async t => {
  const { reader, request } = await setup(t, { config: { totalTimeoutMs: 30000 } });
  t.mock.timers.enable({ apis: ['setTimeout'] });
  const timeout = assert.rejects(reader.build(await request(oleDocument())),
    { code: 'DOCUMENT_TIMEOUT', retryable: true });
  await threadStarted(reader);
  t.mock.timers.tick(30000);
  await timeout;
  t.mock.timers.reset();
  assert.ok((await reader.build(await request(docx('<x:p><x:r><x:t>after the deadline</x:t></x:r></x:p>')))).reading);
});

test('disposing a reader rejects its running and later requests', async t => {
  const { reader, request } = await setup(t);
  const rejection = assert.rejects(reader.build(await request(oleDocument())), { code: 'FS_ABORTED' });
  await threadStarted(reader);
  await reader.dispose();
  await rejection;
  await assert.rejects(reader.build(await request(docx('<x:p/>'))), { code: 'FS_ABORTED' });
  await reader.dispose();
});

test('a document that exhausts the heap of its thread is refused as too large without harming the host', async t => {
  const { reader, request } = await setup(t, { config: { workerMemoryLimitMb: 64 } });
  const elements = Array.from({ length: 3_000_000 }, (_, index) => `<x:proofErr x:type="s${index}"/>`).join('');
  const parts = packageParts(`<x:p>${elements}</x:p>`);
  const bytes = Buffer.from(zipSync(Object.fromEntries(Object.entries(parts).map(([name, value]) => [name, strToU8(value)])), { level: 1 }));
  await assert.rejects(reader.build(await request(bytes)), { code: 'DOCUMENT_TOO_LARGE', message: 'Word document exceeds the reader memory limit.' });
  assert.ok((await reader.build(await request(docx('<x:p><x:r><x:t>after exhaustion</x:t></x:r></x:p>')))).reading);
});

test('the reader fingerprints the code and settings it uses', async t => {
  const fingerprint = async config => (await setup(t, { config })).reader.fingerprint();
  const base = await fingerprint({});
  assert.match(base, /^[0-9a-f]{64}$/);
  assert.equal(await fingerprint({}), base);
  assert.equal(await fingerprint({ totalTimeoutMs: 1234 }), base, 'a setting the reader does not use leaves its identity');
  assert.notEqual(await fingerprint({ maxNestingDepth: 128 }), base);
  const aborted = new AbortController();
  aborted.abort();
  await assert.rejects((await setup(t)).reader.fingerprint(aborted.signal), { code: 'FS_ABORTED' });
});
