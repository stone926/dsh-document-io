import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtemp, rm, readdir, readFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DocumentService, DEFAULTS } from '../dist/document-service.js';
import { validateResult } from '../dist/validate-result.js';
import { pdfPuaPolicy } from '../dist/pdf-native-pua.js';
import { pdfPuaConflictAlert } from '../dist/pdf-native-diagnostics.js';
import { symbolFontTable } from '../dist/symbol-maps.js';
import { pdfPageAlerts } from '../dist/pdf-resources.js';
import { projectPdfLineText } from '../dist/pdf-native-line-text.js';
import { PDF_VECTOR_NOTE_REASON, pdfVectorDiagramAlert, pdfVectorDiagramNote } from '../dist/pdf-native-visual-coverage.js';
import { WorkspaceServices } from '../dist/workspace-services.js';
import { nativePdfHealth, pdfNativeFixture, writePdfNativeFixture } from './pdf-native-worker-fixture.js';

const pause = ms => new Promise(resolve => setTimeout(resolve, ms));
function source(extra = {}) {
  const bytes = Buffer.from('%PDF-fixture');
  return { identity: 'pdf:one', path: 'fixture.pdf', version: 'v1', scope: 'a', world: 'a',
    stat: async () => ({ kind: 'file', version: 'v1', size: bytes.length }), open: async function* () { yield bytes; }, ...extra };
}
function backend(texts = ['one\n', '\n', 'three\n']) {
  return { generation: 1, calls: [], disposed: 0,
    async request(op, data, options) {
      this.calls.push({ op, data, options });
      if (op === 'health') { assert.equal(data.backend, 'pdf-text'); return nativePdfHealth(data.config); }
      assert.ok(['pdf_text_document', 'pdf_text_page'].includes(op));
      return writePdfNativeFixture(data, { texts });
    }, async dispose() { this.disposed++; }, cleanupFailure: null };
}
async function setup(t, config = {}, native = backend(), extra = {}) {
  const workspace = await mkdtemp(join(tmpdir(), 'pdf-native-service-'));
  const structural = { calls: [], async request(op) { this.calls.push(op); throw new Error('Unexpected structural worker request'); }, async dispose() {}, cleanupFailure: null };
  const service = new DocumentService(config, { workspace, officeWorker: structural, pdfTextWorker: native, ...extra });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  return { service, native, structural };
}

test('worker page alerts keep their character counts and state their reading impact', () => {
  const alerts = pdfPageAlerts([
    { page: 6, code: 'PDF_CONTROL_CHARACTERS', message: 'codes', count: 4 },
    { page: 6, code: 'PDF_DIRECTION_CONTROLS', message: 'direction', severity: 'info', count: 2 },
    { page: 7, code: 'PDF_NO_NATIVE_TEXT', message: 'none' },
    { code: 'PDF_REPLACEMENT_CHARACTERS', message: 'replaced', count: 0 },
  ], 9);
  assert.deepEqual(alerts.map(({ code, severity, unit, count, impact }) => [code, severity, unit.index, count, impact]), [
    ['PDF_CONTROL_CHARACTERS', 'warning', 6, 4, 'degraded'],
    ['PDF_DIRECTION_CONTROLS', 'info', 6, 2, undefined],
    ['PDF_NO_NATIVE_TEXT', 'warning', 7, undefined, 'deferred-visual'],
    ['PDF_REPLACEMENT_CHARACTERS', 'warning', 9, undefined, 'degraded'],
  ]);
  assert.equal(alerts[0].message, 'Physical page 6: codes');
});

test('direct PDF read completes every page before returning a first-line window; later offsets are fixed', async t => {
  const { service, native, structural } = await setup(t);
  const first = await service.readResource({ source: source(), format: 'pdf', limit: 1 });
  assert.deepEqual(first.lines, [{ number: 1, text: '[page 1]' }]);
  assert.equal(first.totalLines, 7);
  assert.equal(first.facts.unitTotal, 3);
  assert.equal(first.facts.pagesWithoutText, 1);
  assert.equal(first.facts.quality, 'known-loss');
  const middle = await service.readResource({ source: source(), format: 'pdf', offset: 7, limit: 1 });
  assert.deepEqual(middle.lines, [{ number: 7, text: 'three' }]);
  assert.equal(middle.source.version, first.source.version);
  assert.equal(native.calls.filter(call => call.op === 'pdf_text_document').length, 1);
  assert.equal(native.calls.find(call => call.op === 'pdf_text_document').options.timeoutMs, 120000);
  assert.deepEqual(structural.calls, []);
  assert.deepEqual((await service.readResource({ source: source(), format: 'pdf', offset: 8 })).lines, []);
  await assert.rejects(service.readResource({ source: source(), format: 'pdf', offset: 9 }), { code: 'DOCUMENT_OFFSET_OUT_OF_RANGE' });
});

test('a cached native result still observes current admission budgets and fixed backend identity', async t => {
  const { service, native } = await setup(t);
  await service.derivePdfDocumentText({ source: source(), format: 'pdf' });
  service.config.maxDocumentPages = 2;
  await assert.rejects(service.derivePdfDocumentText({ source: source(), format: 'pdf' }), { code: 'DOCUMENT_TOO_LARGE' });
  service.config.maxDocumentPages = 2000;
  await assert.rejects(service.derivePdfDocumentText({ source: source(), format: 'pdf', parserFingerprint: 'old-backend' }), { code: 'DOCUMENT_BACKEND_CHANGED' });
  assert.equal(native.calls.filter(call => call.op === 'pdf_text_document').length, 1);
});

test('a cached native result over the current byte budgets is refused before its artifacts are read', async t => {
  const { service, native } = await setup(t);
  const first = await service.derivePdfDocumentText({ source: source(), format: 'pdf' });
  const [key] = [...service.cache.entries.keys()], sizes = service.cache.entries.get(key).sizes;
  const total = Object.values(sizes).reduce((sum, size) => sum + size, 0);
  assert.equal(total, Object.values(first.artifacts).reduce((sum, bytes) => sum + bytes.length, 0));
  for (const name of Object.keys(sizes)) await rm(join(service.cache.root, key, name));
  service.config.maxArtifactBytes = total - 1;
  await assert.rejects(service.derivePdfDocumentText({ source: source(), format: 'pdf' }), { code: 'DOCUMENT_TOO_LARGE' });
  service.config.maxArtifactBytes = total;
  service.config.maxViewBytes = sizes['reading.txt'] - 1;
  await assert.rejects(service.derivePdfDocumentText({ source: source(), format: 'pdf' }), { code: 'DOCUMENT_TOO_LARGE' });
  service.config.maxViewBytes = sizes['reading.txt'];
  await assert.rejects(service.derivePdfDocumentText({ source: source(), format: 'pdf' }), { code: 'ENOENT' });
  assert.equal(native.calls.filter(call => call.op === 'pdf_text_document').length, 1);
});

test('native text artifacts are read within what the earlier artifacts left of the byte budget', async t => {
  const { service } = await setup(t);
  const complete = await service.derivePdfDocumentText({ source: source(), format: 'pdf' });
  const sizes = Object.fromEntries(Object.entries(complete.artifacts).map(([name, bytes]) => [name, bytes.length]));
  const total = Object.values(sizes).reduce((sum, size) => sum + size, 0);
  const derive = async (budget, extra = {}) => {
    const fresh = await setup(t, { maxArtifactBytes: budget, ...extra });
    return fresh.service.derivePdfDocumentText({ source: source(), format: 'pdf' });
  };
  const refused = (actual, limit, message) => error => error.code === 'DOCUMENT_TOO_LARGE'
    && error.details.actual === actual && error.details.limit === limit && message.test(error.message);
  assert.deepEqual(Object.keys((await derive(total)).artifacts), Object.keys(complete.artifacts));
  await assert.rejects(derive(total - 1), refused(total, total - 1, /PDF text artifacts exceed their total byte budget/));
  const [view, raw] = Object.keys(sizes);
  assert.ok(Math.max(sizes[view], sizes[raw]) < sizes[view] + sizes[raw] - 1);
  await assert.rejects(derive(sizes[view] + sizes[raw] - 1),
    refused(sizes[view] + sizes[raw], sizes[view] + sizes[raw] - 1, /total byte budget/));
  await assert.rejects(derive(total, { maxViewBytes: sizes[view] - 1 }),
    refused(sizes[view], sizes[view] - 1, /Worker artifact exceeds its size budget/));
});

test('native page selection is independent from whole-document cache and source authorization', async t => {
  const { service, native } = await setup(t);
  const page = await service.derivePdfDocumentText({ source: source(), format: 'pdf', page: 3 });
  assert.equal(page.metadata.totalLines, 2);
  assert.deepEqual(page.metadata.coverage, { processedUnits: 1, totalUnits: 1, processing: 'complete', semanticQuality: 'not-verified' });
  const all = await service.derivePdfDocumentText({ source: source(), format: 'pdf' });
  assert.notEqual(page.metadata.derivedId, all.metadata.derivedId);
  const firstPage = await service.derivePdfDocumentText({ source: source(), format: 'pdf', page: 1 });
  assert.equal(firstPage.artifacts['reading.txt'].toString(), '[page 1]\none\n');
  assert.equal(firstPage.metadata.pageCount, 3);
  const other = await service.derivePdfDocumentText({ source: source({ scope: 'b' }), format: 'pdf' });
  assert.notEqual(other.metadata.derivedId, all.metadata.derivedId);
  assert.deepEqual(native.calls.filter(call => call.op !== 'health').map(call => call.op), ['pdf_text_page', 'pdf_text_document', 'pdf_text_document']);
});

test('after one page was read, the leaves named under the resource root are extracted when first read', async t => {
  const { service, native } = await setup(t);
  const input = { source: source(), format: 'pdf' };
  const page = await service.readResource({ ...input, page: 3 });
  const operations = () => native.calls.filter(call => call.op !== 'health').map(call => call.op);
  assert.deepEqual(operations(), ['pdf_text_page']);
  const leaf = route => service.readResource({ ...input, resourceUri: `${page.root}/${route}` });

  const other = await leaf('pages/1/diagnostics.json');
  assert.equal(JSON.parse(other.lines.map(line => line.text).join('\n')).page, 1);
  assert.deepEqual((await leaf('pages/1/reading.txt')).lines.map(line => line.text), ['[page 1]', 'one']);
  assert.deepEqual(operations(), ['pdf_text_page', 'pdf_text_page']);

  const index = await leaf('index.txt');
  assert.ok(index.lines.some(line => line.text.includes('pages/1/reading.txt')));
  assert.ok(index.lines.some(line => line.text.includes('pages/3/reading.txt')));
  for (const route of ['data.json', 'source-map.json', 'diagnostics.json', 'issues.txt']) {
    assert.ok((await leaf(route)).lines.length > 0, route);
  }
  assert.deepEqual(operations(), ['pdf_text_page', 'pdf_text_page', 'pdf_text_document']);
  const exported = await service.exportResource({ ...input, resourceUri: page.root + '/pages/2/diagnostics.json', exportFormat: 'json' });
  assert.equal(JSON.parse(exported.mainFiles[0].data.toString()).page, 2);

  for (const route of ['pages/1/native.txt', 'pages/1/manifest.json', 'pages/2/page-index.json']) {
    await assert.rejects(leaf(route), { code: 'DOCUMENT_INVALID_URI' }, route);
  }
  await assert.rejects(leaf('slides/1/reading.txt'), { code: 'DOCUMENT_RESOURCE_NOT_FOUND' });
  assert.deepEqual(operations(), ['pdf_text_page', 'pdf_text_page', 'pdf_text_document']);
});

test('concurrent page and whole-document PDF reads retain the same workspace service', async t => {
  const workspace = await mkdtemp(join(tmpdir(), 'pdf-native-generations-'));
  const native = backend();
  let release, held = false;
  const gate = new Promise(resolve => { release = resolve; });
  const request = native.request.bind(native);
  native.request = async (op, data, options) => {
    if (op === 'pdf_text_document' && !held) { held = true; await gate; }
    return request(op, data, options);
  };
  const structural = { async request() { throw new Error('Unexpected structural worker request'); }, async dispose() {}, cleanupFailure: null };
  const services = new WorkspaceServices({}, { officeWorker: structural, pdfTextWorker: native });
  t.after(async () => { await services.close(); await rm(workspace, { recursive: true, force: true }); });
  const read = extra => services.readResource({ workspace, source: source(), format: 'pdf', ...extra });

  const inFlight = read();
  for (let round = 0; round < 1000 && !held; round++) await pause(10);
  assert.ok(held);
  const service = services.forWorkspace(workspace);
  const nextPage = read({ page: 3 });
  release();
  assert.equal((await inFlight).lines[0].text, '[page 1]');
  assert.deepEqual((await nextPage).lines.map(line => line.text), ['[page 3]', 'three']);
  assert.equal(services.services.size, 1);
  assert.equal(services.forWorkspace(workspace), service);
  assert.equal(native.disposed, 0);
  assert.deepEqual((await read({ page: 1 })).lines.map(line => line.text), ['[page 1]', 'one']);
});

test('direct text/Markdown/HTML/JSON export shares the native representation without a structural serialization worker', async t => {
  const { service, native, structural } = await setup(t);
  const input = { source: source(), format: 'pdf' };
  await service.readResource(input);
  const text = await service.exportResource({ ...input, exportFormat: 'text' });
  assert.equal(text.mainFiles[0].data.toString(), '[page 1]\none\n[page 2]\n[visual-only page]\n\n[page 3]\nthree\n');
  const markdown = await service.exportResource({ ...input, exportFormat: 'markdown' });
  assert.match(markdown.mainFiles[0].data.toString(), /^\[page 1\]\none/);
  const html = await service.exportResource({ ...input, exportFormat: 'html' });
  assert.match(html.mainFiles[0].data.toString(), /<pre>\[page 1\]/);
  const json = await service.exportResource({ ...input, exportFormat: 'json' });
  const raw = JSON.parse(json.mainFiles[0].data.toString());
  assert.equal(raw.schema, 'pdf-native-text-v1');
  assert.deepEqual(raw.pages.map(page => page.text), ['one\n', '\n', 'three\n']);
  assert.equal(native.calls.filter(call => call.op === 'pdf_text_document').length, 1);
  assert.deepEqual(structural.calls, []);
});

test('text identity includes effective UTF-16 projection widths and excludes render settings', async t => {
  const a = await setup(t, { renderDpi: 72, pdfTextTimeoutMs: 10000 });
  const b = await setup(t, { renderDpi: 300, pdfPageRenderTimeoutMs: 20000 });
  const x = await a.service.derivePdfDocumentText({ source: source(), format: 'pdf' });
  const y = await b.service.derivePdfDocumentText({ source: source(), format: 'pdf' });
  assert.equal(x.metadata.derivedId, y.metadata.derivedId);
  a.service.config.lineWidth = 1000;
  const narrower = await a.service.derivePdfDocumentText({ source: source(), format: 'pdf' });
  assert.notEqual(narrower.metadata.derivedId, x.metadata.derivedId);
  assert.equal(narrower.metadata.projectionPolicy.lineWidth, 1000);
});

test('health cache belongs to the loaded worker generation and projection policy', async t => {
  const { service, native } = await setup(t);
  await Promise.all([service.pdfTextHealth(), service.pdfTextHealth()]);
  await service.pdfTextHealth();
  assert.equal(native.calls.length, 1);
  native.generation++;
  await service.pdfTextHealth();
  assert.equal(native.calls.length, 2);
  service.config.readMaxLineLength = 1800;
  await service.pdfTextHealth();
  assert.equal(native.calls.length, 3);
});

test('concurrent native readers share one authorized job and preserve the input when one cancels', async t => {
  const native = backend();
  const original = native.request.bind(native);
  const started = Promise.withResolvers(), release = Promise.withResolvers();
  let snapshot;
  native.request = async (op, data, options) => {
    if (op === 'pdf_text_document') {
      snapshot = data.source; started.resolve(); await release.promise;
      assert.equal((await readFile(snapshot)).toString(), '%PDF-fixture');
      assert.equal(options.signal.aborted, false);
    }
    return original(op, data, options);
  };
  const { service } = await setup(t, {}, native);
  t.after(() => release.resolve());
  const controller = new AbortController();
  const first = service.derivePdfDocumentText({ source: source(), format: 'pdf', signal: controller.signal });
  const cancelled = assert.rejects(first, { code: 'FS_ABORTED' });
  await started.promise;
  const second = service.derivePdfDocumentText({ source: source(), format: 'pdf' });
  while ((await readdir(join(service.root, 'jobs'))).length !== 1) await pause(5);
  controller.abort(); await cancelled;
  release.resolve();
  assert.equal((await second).metadata.sealed, true);
  assert.equal(native.calls.filter(call => call.op === 'pdf_text_document').length, 1);
});

test('source drift and a later-page worker failure never publish a complete cache entry; retry starts fresh', async t => {
  const native = backend();
  const original = native.request.bind(native);
  let failure = true;
  native.request = async (...args) => {
    if (args[0] === 'pdf_text_document' && failure) throw Object.assign(new Error('page three failed'), { code: 'DOCUMENT_INVALID_INPUT', failedPage: 3 });
    return original(...args);
  };
  const { service } = await setup(t, {}, native);
  await assert.rejects(service.readResource({ source: source(), format: 'pdf', limit: 1 }), { code: 'DOCUMENT_INVALID_INPUT' });
  assert.equal(service.cache.entries.size, 0);
  failure = false;
  let checks = 0;
  await assert.rejects(service.derivePdfDocumentText({ source: source({ stat: async () => ({ kind: 'file', version: ++checks < 3 ? 'v1' : 'v2', size: 12 }) }), format: 'pdf' }), { code: 'DOCUMENT_SOURCE_CHANGED' });
  assert.equal(service.cache.entries.size, 0);
  assert.equal((await service.readResource({ source: source(), format: 'pdf', limit: 1 })).totalLines, 7);
});

test('dispose closes the actual injected worker exactly once even when it fills all three roles', async t => {
  const native = backend();
  const { service } = await setup(t, {}, native, { officeWorker: native, rendererWorker: native });
  await service.close();
  assert.equal(native.disposed, 1);
});

function rehash(fixture) {
  const manifest = JSON.parse(fixture.artifacts['manifest.json']);
  for (const entry of Object.values(manifest.artifacts)) {
    entry.bytes = fixture.artifacts[entry.path].length;
    entry.sha256 = createHash('sha256').update(fixture.artifacts[entry.path]).digest('hex');
  }
  fixture.artifacts['manifest.json'] = Buffer.from(JSON.stringify(manifest));
}

test('PDF vector regions require matching reading notes and raw, page and aggregate alerts', () => {
  const fixture = pdfNativeFixture({ texts: ['Diagram\n'] });
  const set = (target, name, value) => { target.artifacts[name] = Buffer.from(JSON.stringify(value)); };
  const json = name => JSON.parse(fixture.artifacts[name]);
  const vectorAlert = pdfVectorDiagramAlert(1);
  const note = pdfVectorDiagramNote(1, 1);
  const raw = json('raw.json'), diagnostics = json('diagnostics.json');
  raw.pages[0].vectorDiagramClusters = [[20, 20, 100, 70]];
  raw.pages[0].diagnostics.alerts = [vectorAlert];
  diagnostics.pages[0].alerts = [vectorAlert];
  diagnostics.alerts = [{ page: 1, ...vectorAlert }];
  set(fixture, 'raw.json', raw);
  set(fixture, 'diagnostics.json', diagnostics);
  const map = json('source-map.json'), index = json('page-index.json'), manifest = json('manifest.json');
  index.pages[0].endLine = index.pages[0].readingRange.endLine = 3;
  fixture.metadata.totalLines = manifest.totalLines = index.totalLines = map.totalLines = 3;
  map.lines[1].line = 3;
  map.lines.splice(1, 0, { line: 2, page: 1, origin: 'generated', reason: PDF_VECTOR_NOTE_REASON });
  set(fixture, 'page-index.json', index);
  set(fixture, 'source-map.json', map);
  set(fixture, 'manifest.json', manifest);
  fixture.artifacts['reading.txt'] = Buffer.from(`[page 1]\n${note}\nDiagram\n`);
  rehash(fixture);
  const validate = ({ metadata, artifacts }) => validateResult('pdf_text_document', metadata, artifacts, DEFAULTS, 'pdf');
  validate(fixture);
  for (const [name, change] of [
    ['raw.json', value => { delete value.pages[0].vectorDiagramClusters; }],
    ['raw.json', value => { value.pages[0].vectorDiagramClusters = [[100, 20, 20, 70]]; }],
    ['raw.json', value => { value.pages[0].diagnostics.alerts = []; }],
    ['diagnostics.json', value => { value.pages[0].alerts = []; }],
    ['diagnostics.json', value => { value.alerts[0].page = 2; }],
    ['source-map.json', value => { value.lines[1].reason = 'visual-graphics-note'; }],
  ]) {
    const tampered = { metadata: fixture.metadata, artifacts: { ...fixture.artifacts } };
    const value = json(name);
    change(value);
    set(tampered, name, value);
    rehash(tampered);
    assert.throws(() => validate(tampered), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  }
});

for (const [name, corrupt] of [
  ['incomplete state', value => { value.metadata.sealed = false; }],
  ['incorrect declared digest', value => { value.artifacts['reading.txt'][9] ^= 1; }],
  ['physical page missing', value => { const index = JSON.parse(value.artifacts['page-index.json']); index.pages.splice(1, 1); value.artifacts['page-index.json'] = Buffer.from(JSON.stringify(index)); rehash(value); }],
  ['marker impersonates source text', value => { const map = JSON.parse(value.artifacts['source-map.json']); map.lines[0] = { ...map.lines[1], line: 1 }; value.artifacts['source-map.json'] = Buffer.from(JSON.stringify(map)); rehash(value); }],
  ['source falsely claims geometry', value => { const map = JSON.parse(value.artifacts['source-map.json']); map.lines[1].bbox = [0, 0, 1, 1]; value.artifacts['source-map.json'] = Buffer.from(JSON.stringify(map)); rehash(value); }],
  ['invalid UTF-8', value => { value.artifacts['reading.txt'][9] = 255; rehash(value); }],
  ['hidden CR newline', value => { value.artifacts['reading.txt'][9] = 13; rehash(value); }],
]) test(`whole native validation rejects ${name}`, () => {
  const fixture = pdfNativeFixture(); corrupt(fixture);
  assert.throws(() => validateResult('pdf_text_document', fixture.metadata, fixture.artifacts, DEFAULTS, 'pdf'), { code: 'DOCUMENT_WORKER_PROTOCOL' });
});

test('printed line number joins require real source digits and replay every wrapped part', () => {
  const config = { ...DEFAULTS, lineWidth: 64, readMaxLineLength: 64 };
  const code = 'longIdentifier;'.repeat(5);
  const fixture = pdfNativeFixture({ texts: [code + '\n21\n'], config });
  const map = JSON.parse(fixture.artifacts['source-map.json']);
  const parts = [...projectPdfLineText('21    ' + code, fixture.metadata.projectionPolicy, false)];
  assert.equal(parts.length, 2);
  for (const [index, part] of parts.entries()) Object.assign(map.lines[index + 1], {
    sourceLine: 2, layoutEvidence: 'printed-line-number-column', bbox: [20, 10, 180, 20], bboxScope: 'source-native-line-union',
    contentLayer: 'body', coordinateOrigin: 'TOPLEFT', unit: 'pdf-point', transformationScope: 'source-line-before-wrap',
    rules: ['align-printed-line-number', ...part.rules],
  });
  Object.assign(map.lines[1], { mergedSourceLines: [2, 1], mergedJoiners: ['    '] });
  fixture.artifacts['reading.txt'] = Buffer.from('[page 1]\n' + parts.map(part => part.value).join('\n') + '\n');
  const check = value => {
    fixture.artifacts['source-map.json'] = Buffer.from(JSON.stringify(value));
    rehash(fixture);
    return validateResult('pdf_text_document', fixture.metadata, fixture.artifacts, config, 'pdf');
  };
  check(map);
  for (const corrupt of [
    item => { item.lines[1].mergedJoiners = ['XX']; },
    item => { item.lines[1].mergedSourceLines = [2, 2]; },
    item => { item.lines[1].mergedSourceLines = [2, 3]; },
    item => { item.lines[1].sourceLine = 1; item.lines[1].mergedSourceLines = [1, 2]; },
    item => { item.lines[2].rules[0] = 'rejoin-split-script-line'; },
  ]) {
    const tampered = structuredClone(map);
    corrupt(tampered);
    assert.throws(() => check(tampered), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  }
});

test('validates joined PDF source lines, declarations and all wrapped reading parts', () => {
  const config = { ...DEFAULTS, lineWidth: 64, readMaxLineLength: 64 };
  const first = 'An instrument measures v2';
  const last = ' and displays the result on an independent secondary display.';
  const untouched = 'Unrelated declaration';
  const source = `${first}\r\n${last}\n${untouched}\n`;
  const fixture = pdfNativeFixture({ texts: [source], config });
  const raw = JSON.parse(fixture.artifacts['raw.json']);
  raw.pages[0].declarations = [first.length - 1, first.length + 3, first.length + last.length + 3].map(offset => ({
    kind: 'ActualText', text: source[offset], nativeRange: [offset, offset + 1], logicalRange: [offset, offset + 1],
    source: { pageId: '1 0 R', type: 'marked-content', location: { streamId: '2 0 R', invocation: 'page', offset },
      showRange: [0, 1], objectPaths: [[1]] },
  }));
  fixture.artifacts['raw.json'] = Buffer.from(JSON.stringify(raw));
  const map = JSON.parse(fixture.artifacts['source-map.json']);
  const reading = 'An instrument measures v^{2}' + last;
  const parts = [...projectPdfLineText(reading, fixture.metadata.projectionPolicy, false)];
  assert.equal(parts.length, 2);
  const firstPart = { sourceLine: 1, bbox: [20, 10, 130, 20], bboxScope: 'source-native-line-union',
    contentLayer: 'body', coordinateOrigin: 'TOPLEFT', unit: 'pdf-point',
    declarationRange: [0, 2], transformationScope: 'source-line-before-wrap' };
  for (const [index, part] of parts.entries()) {
    Object.assign(map.lines[index + 1], firstPart, {
      rules: ['rejoin-split-script-line', 'inline-style-annotation', 'source-declared-text', ...part.rules],
    });
  }
  Object.assign(map.lines[1], { mergedSourceLines: [1, 2], mergedJoiners: [''],
    inlineStyles: [{ kind: 'super', start: first.length - 1, end: first.length }] });
  Object.assign(map.lines[3], { sourceLine: 3, rules: ['source-declared-text'],
    declarationRange: [2, 3], transformationScope: 'source-line-before-wrap' });
  fixture.artifacts['reading.txt'] = Buffer.from(`[page 1]\n${parts.map(part => part.value).join('\n')}\n${untouched}\n`);
  const validateMap = value => {
    fixture.artifacts['source-map.json'] = Buffer.from(JSON.stringify(value));
    rehash(fixture);
    return validateResult('pdf_text_document', fixture.metadata, fixture.artifacts, config, 'pdf');
  };
  validateMap(map);
  for (const change of [
    value => { value.lines[1].mergedSourceLines = [1, 1]; },
    value => { value.lines[1].mergedJoiners = [' ']; },
    value => { delete value.lines[1].mergedSourceLines; },
    value => { value.lines[2].sourceLine = 2; },
    value => { value.lines[2].rules = value.lines[2].rules.filter(rule => rule !== 'rejoin-split-script-line'); },
    value => { value.lines[1].declarationRange = [0, 1]; },
    value => { value.lines[1].declarationRange = [0, 3]; },
    value => { value.lines[2].declarationRange = [0, 1]; },
  ]) {
    const tampered = structuredClone(map);
    change(tampered);
    assert.throws(() => validateMap(tampered), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  }
});

for (const wrap of [false, true]) test(`validates unstyled PDF glyph reordering${wrap ? ' across wraps' : ''}`, () => {
  const config = { ...DEFAULTS, lineWidth: 64, readMaxLineLength: 64 };
  const tail = wrap ? '丁'.repeat(72) : '';
  const raw = '甲丙 乙' + tail;
  const reading = '甲乙丙' + tail;
  const fixture = pdfNativeFixture({ texts: [raw + '\n'], config });
  const parts = [...projectPdfLineText(reading, fixture.metadata.projectionPolicy, false)];
  assert.equal(parts.length, wrap ? 2 : 1);
  const count = parts.length + 1;
  fixture.metadata.totalLines = count;
  const map = JSON.parse(fixture.artifacts['source-map.json']);
  const template = map.lines[1];
  map.totalLines = count;
  map.lines = [map.lines[0], ...parts.map(({ rules }, offset) => ({
    ...template, line: offset + 2, sourceLine: 1, rules: ['horizontal-glyph-order', ...rules],
  }))];
  map.lines[1].transformationScope = 'source-line-before-wrap';
  map.lines[1].inlineSourceRangesUtf16 = [[0, 1], [3, 4], [1, 2], ...(tail ? [[4, raw.length]] : [])];
  const pageIndex = JSON.parse(fixture.artifacts['page-index.json']);
  pageIndex.totalLines = count;
  pageIndex.pages[0].endLine = count;
  pageIndex.pages[0].readingRange.endLine = count;
  const manifest = JSON.parse(fixture.artifacts['manifest.json']);
  manifest.totalLines = count;
  fixture.artifacts['page-index.json'] = Buffer.from(JSON.stringify(pageIndex));
  fixture.artifacts['manifest.json'] = Buffer.from(JSON.stringify(manifest));
  const validate = (records, values) => {
    fixture.artifacts['source-map.json'] = Buffer.from(JSON.stringify(records));
    fixture.artifacts['reading.txt'] = Buffer.from(`[page 1]\n${values.join('\n')}\n`);
    rehash(fixture);
    return validateResult('pdf_text_document', fixture.metadata, fixture.artifacts, config, 'pdf');
  };
  const genuine = parts.map(part => part.value);
  validate(map, genuine);
  const wrongFirst = ['wrong text', ...genuine.slice(1)];
  assert.throws(() => validate(map, wrongFirst), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  if (wrap) {
    assert.throws(() => validate(map, [genuine[0], '[continued] forged row']), { code: 'DOCUMENT_WORKER_PROTOCOL' });
    const missingRule = structuredClone(map);
    missingRule.lines[2].rules = missingRule.lines[2].rules.filter(rule => rule !== 'horizontal-glyph-order');
    assert.throws(() => validate(missingRule, genuine), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  }
});

function puaFixture() {
  const fixture = pdfNativeFixture({ texts: ['😀\uf0c5\n'] });
  const puaPolicy = pdfPuaPolicy();
  const table = symbolFontTable('Symbol');
  const mapping = { sourceOffsetUtf16: 2, sourceLine: 1, sourceCodepoint: 'U+F0C5', decoded: '⊕', pageTextObjectId: 3,
    baseFont: 'ABCDEF+Symbol', embedded: false,
    recovery: { mode: 'strict', policyVersion: puaPolicy.recoveryPolicyVersion, sourceLayer: 'original',
      derivation: 'conventional-mapping', evidenceStatus: 'supported', decision: 'accept' },
    sourceFont: 'Symbol', canonicalFont: 'Symbol', mappedByte: 197, mapVersion: table.evidence.mapVersion, mapSha256: table.evidence.mapSha256,
    basis: table.evidence.source, encodingReduction: 'Symbol F000 byte-offset', mappingScope: puaPolicy.mappingScope, rule: 'declared-font-map' };
  fixture.metadata.textPolicy = { puaPolicy };
  const raw = JSON.parse(fixture.artifacts['raw.json']), diagnostics = JSON.parse(fixture.artifacts['diagnostics.json']), map = JSON.parse(fixture.artifacts['source-map.json']);
  const detail = { ...raw.pages[0].diagnostics,
    counts: { privateUseCharacters: 1, decodedPrivateUseCharacters: 1, unresolvedPrivateUseCharacters: 0 },
    pua: { policy: puaPolicy.version, mappingScope: mapping.mappingScope, rawPrivateUseCharacters: 1, decodedPrivateUseCharacters: 1,
      unresolvedPrivateUseCharacters: 0, mappings: [mapping], unmapped: [], unmappedMarkers: [] } };
  raw.pages[0].diagnostics = detail; diagnostics.pages[0] = detail; diagnostics.counts = detail.counts;
  map.lines[1] = { ...map.lines[1], sourceLine: 1, rules: ['font-pua-decode'], puaMappings: [mapping], transformationScope: 'source-line-before-wrap' };
  fixture.artifacts['reading.txt'] = Buffer.from('[page 1]\n😀⊕\n');
  fixture.artifacts['raw.json'] = Buffer.from(JSON.stringify(raw)); fixture.artifacts['diagnostics.json'] = Buffer.from(JSON.stringify(diagnostics)); fixture.artifacts['source-map.json'] = Buffer.from(JSON.stringify(map));
  const manifest = JSON.parse(fixture.artifacts['manifest.json']); manifest.textPolicy = fixture.metadata.textPolicy;
  fixture.artifacts['manifest.json'] = Buffer.from(JSON.stringify(manifest)); rehash(fixture);
  return fixture;
}

function changePuaMapping(fixture, change) {
  for (const [file, mappings] of [['raw.json', value => value.pages[0].diagnostics.pua.mappings], ['diagnostics.json', value => value.pages[0].pua.mappings], ['source-map.json', value => value.lines[1].puaMappings]]) {
    const value = JSON.parse(fixture.artifacts[file]); change(mappings(value)[0]); fixture.artifacts[file] = Buffer.from(JSON.stringify(value));
  }
  rehash(fixture);
}

test('PUA audit uses raw UTF-16 positions and keeps raw text distinct from decoded reading characters', () => {
  const fixture = puaFixture();
  validateResult('pdf_text_document', fixture.metadata, fixture.artifacts, DEFAULTS, 'pdf');
  assert.equal(JSON.parse(fixture.artifacts['raw.json']).pages[0].text, '😀\uf0c5\n');
  assert.equal(fixture.artifacts['reading.txt'].toString(), '[page 1]\n😀⊕\n');
});

for (const [name, change] of [
  ['an offset inside a surrogate pair', mapping => { mapping.sourceOffsetUtf16 = 1; }],
  ['a false raw codepoint', mapping => { mapping.sourceCodepoint = 'U+F0C6'; }],
  ['a false source line', mapping => { mapping.sourceLine = 2; }],
  ['a control character replacement', mapping => { mapping.decoded = '\u202e'; }],
  ['a PUA replacement', mapping => { mapping.decoded = '\uf0c6'; }],
  ['a malformed embedded-font digest', mapping => { mapping.embeddedFontSha256 = 'wrong'; }],
  ['a missing source text object', mapping => { delete mapping.pageTextObjectId; }],
  ['an unbound symbol table digest', mapping => { mapping.mapSha256 = 'c'.repeat(64); }],
]) test(`PUA validation rejects ${name} even when all duplicated evidence and file digests agree`, () => {
  const fixture = puaFixture(); changePuaMapping(fixture, change);
  assert.throws(() => validateResult('pdf_text_document', fixture.metadata, fixture.artifacts, DEFAULTS, 'pdf'), { code: 'DOCUMENT_WORKER_PROTOCOL' });
});

test('embedded-glyph PUA validation binds the decoded value to a one-code operand and checks CID/GID evidence', () => {
  const fixture = puaFixture();
  changePuaMapping(fixture, mapping => {
    for (const field of ['canonicalFont', 'mappedByte', 'mapVersion', 'mapSha256', 'encodingReduction', 'embeddedFontName']) delete mapping[field];
    Object.assign(mapping, {
      rule: 'reverse-cmap', basis: 'reverse-cmap', fontProgramId: '6 0 R', sourceFont: 'ProofGlyphs', baseFont: 'ProofGlyphs', glyphId: 2,
      cid: 2, cidToGidMap: 'Identity', encoding: 'Identity-H', embedded: true, embeddedFontSha256: 'b'.repeat(64),
      source: { pageId: '3 0 R', streamId: '8 0 R', invocation: 'page', offset: 40, operator: 'Tj', fontId: '7 0 R',
        objectPath: [1], stringIndex: 0, operandRange: [30, 38], byteRange: [0, 2], sourceCode: '0002', codeCount: 1 },
    });
  });
  validateResult('pdf_text_document', fixture.metadata, fixture.artifacts, DEFAULTS, 'pdf');
  for (const change of [mapping => { mapping.cid = 3; }, mapping => { mapping.glyphId = 3; },
    mapping => { mapping.glyphId = 0; }, mapping => { mapping.basis = 'glyph-name'; },
    mapping => { mapping.source.codeCount = 2; }, mapping => { mapping.source.sourceCode = '0003'; }]) {
    const tampered = structuredClone(fixture);
    tampered.artifacts = Object.fromEntries(Object.entries(tampered.artifacts).map(([name, bytes]) => [name, Buffer.from(bytes)]));
    changePuaMapping(tampered, change);
    assert.throws(() => validateResult('pdf_text_document', tampered.metadata, tampered.artifacts, DEFAULTS, 'pdf'),
      { code: 'DOCUMENT_WORKER_PROTOCOL' });
  }
});

function synchronizePuaConflictAlerts(fixture) {
  const raw = JSON.parse(fixture.artifacts['raw.json']), diagnostics = JSON.parse(fixture.artifacts['diagnostics.json']);
  const details = raw.pages[0].diagnostics;
  const alert = pdfPuaConflictAlert(details.pua.mappings);
  details.alerts = alert ? [alert] : [];
  diagnostics.pages[0].alerts = details.alerts;
  diagnostics.alerts = alert ? [{ ...alert, page: 1 }] : [];
  fixture.artifacts['raw.json'] = Buffer.from(JSON.stringify(raw));
  fixture.artifacts['diagnostics.json'] = Buffer.from(JSON.stringify(diagnostics));
  rehash(fixture);
}

test('ranked PUA validation binds a Base14 recovery and conflict to the operand, locked label and public alert', () => {
  const fixture = puaFixture();
  changePuaMapping(fixture, mapping => {
    mapping.rule = 'source-symbol-byte';
    mapping.decoded = '∃';
    mapping.mappedByte = 0x24;
    mapping.encodingReduction = 'Symbol direct-byte';
    mapping.embedded = false;
    delete mapping.embeddedFontName;
    delete mapping.embeddedFontSha256;
    mapping.source = { pageId: '3 0 R', streamId: '8 0 R', invocation: 'page', offset: 40, operator: 'Tj', fontId: '7 0 R',
      objectPath: [1], stringIndex: 0, operandRange: [30, 38], byteRange: [0, 1], sourceCode: '24', codeCount: 1 };
    mapping.conflict = { selected: { rule: 'source-symbol-byte', text: '∃', mappedByte: 0x24 },
      alternatives: [{ rule: 'declared-font-map', text: '⊕', mappedByte: 0xc5 }] };
  });
  fixture.artifacts['reading.txt'] = Buffer.from('[page 1]\n😀∃\n');
  synchronizePuaConflictAlerts(fixture);
  validateResult('pdf_text_document', fixture.metadata, fixture.artifacts, DEFAULTS, 'pdf');
  for (const change of [mapping => { mapping.conflict.selected.mappedByte = 0x25; },
    mapping => { mapping.conflict.alternatives[0].text = 'α'; },
    mapping => { mapping.conflict.alternatives[0].rule = 'reverse-cmap'; },
    mapping => { mapping.conflict.alternatives[0].glyphName = 'circleplus'; },
    mapping => { mapping.baseFont = 'Wingdings'; },
    mapping => { mapping.source.sourceCode = '25'; }]) {
    const tampered = { metadata: fixture.metadata, artifacts: { ...fixture.artifacts } };
    changePuaMapping(tampered, change);
    synchronizePuaConflictAlerts(tampered);
    assert.throws(() => validateResult('pdf_text_document', tampered.metadata, tampered.artifacts, DEFAULTS, 'pdf'),
      { code: 'DOCUMENT_WORKER_PROTOCOL' });
  }
  const diagnostics = JSON.parse(fixture.artifacts['diagnostics.json']);
  diagnostics.alerts = [];
  fixture.artifacts['diagnostics.json'] = Buffer.from(JSON.stringify(diagnostics));
  rehash(fixture);
  assert.throws(() => validateResult('pdf_text_document', fixture.metadata, fixture.artifacts, DEFAULTS, 'pdf'),
    { code: 'DOCUMENT_WORKER_PROTOCOL' });
});

test('PUA validation rejects duplicate projection responsibility and contradictory raw diagnostics', () => {
  const duplicated = puaFixture(), map = JSON.parse(duplicated.artifacts['source-map.json']);
  map.lines[1].puaMappings.push(structuredClone(map.lines[1].puaMappings[0]));
  duplicated.artifacts['source-map.json'] = Buffer.from(JSON.stringify(map)); rehash(duplicated);
  assert.throws(() => validateResult('pdf_text_document', duplicated.metadata, duplicated.artifacts, DEFAULTS, 'pdf'), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  const contradictory = puaFixture(), raw = JSON.parse(contradictory.artifacts['raw.json']);
  raw.pages[0].diagnostics.pua.decodedPrivateUseCharacters = 0;
  contradictory.artifacts['raw.json'] = Buffer.from(JSON.stringify(raw)); rehash(contradictory);
  assert.throws(() => validateResult('pdf_text_document', contradictory.metadata, contradictory.artifacts, DEFAULTS, 'pdf'), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  const aggregate = puaFixture(), diagnostics = JSON.parse(aggregate.artifacts['diagnostics.json']);
  diagnostics.counts.decodedPrivateUseCharacters = 0;
  aggregate.artifacts['diagnostics.json'] = Buffer.from(JSON.stringify(diagnostics)); rehash(aggregate);
  assert.throws(() => validateResult('pdf_text_document', aggregate.metadata, aggregate.artifacts, DEFAULTS, 'pdf'), { code: 'DOCUMENT_WORKER_PROTOCOL' });
});
