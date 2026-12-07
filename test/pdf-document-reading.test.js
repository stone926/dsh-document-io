import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, open, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DocumentService } from '../dist/document-service.js';
import { nativePdfHealth, writePdfNativeFixture } from './pdf-native-fixture.js';
import { hash, jsonBytes } from '../dist/resource-registry.js';
import { toHostError } from '../dist/host/index.js';

async function setup(t, texts, config = {}) {
  const workspace = await mkdtemp(join(tmpdir(), 'pdf-document-'));
  const calls = [], source = { path: 'physical.pdf', identity: 'physical-source', scope: 'scope-a', world: 'world-a', version: 'v1',
    stat: async () => ({ kind: 'file', version: 'v1', size: 12 }), open: async function* () { yield Buffer.from('%PDF-fixture'); } };
  const worker = { async request(op, data) {
    calls.push({ op, page: data.page });
    if (op === 'health') return { ...nativePdfHealth(data.config, `native-${data.config.readMaxLineLength}`), renderFingerprint: 'renderer-test' };
    if (op === 'pdf_text_document' || op === 'pdf_text_page') return writePdfNativeFixture(data, { texts, fingerprint: `native-${data.config.readMaxLineLength}` });
    if (op === 'render_page') {
      const image = Buffer.alloc(24); Buffer.from('89504e470d0a1a0a', 'hex').copy(image); image.write('IHDR', 12); image.writeUInt32BE(20, 16); image.writeUInt32BE(10, 20);
      await writeFile(join(data.outputDir, 'image.png'), image);
      return { page: data.page, pageCount: texts.length, width: 20, height: 10, renderer: 'fixture', renderFingerprint: 'renderer-test', warnings: [], artifacts: { image: 'image.png' } };
    }
    throw new Error(`Unexpected operation ${op}`);
  }, async dispose() {} };
  const service = new DocumentService(config, { workspace, officeWorker: worker, pdfTextWorker: worker, rendererWorker: worker });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  return { service, args: { source, format: 'pdf', workspace }, calls, worker, workspace };
}

test('first offset 501 completes the whole PDF and leaves reading offsets stable', async t => {
  const { service, args, calls } = await setup(t, [Array.from({ length: 600 }, (_, i) => `source-${i}`).join('\n'), 'last page\n']);
  const result = await service.readResource({ ...args, offset: 501, limit: 1 });
  assert.equal(result.lines[0].text, 'source-499'); assert.equal(result.totalLines, 603);
  assert.deepEqual(result.units, {
    kind: 'page', total: 2, exact: true, spans: [{ unit: 1, startLine: 501, endLine: 501 }],
  });
  const next = await service.readResource({ ...args, resourceUri: result.resourceUri, offset: 602, limit: 1 });
  assert.deepEqual(next.lines, [{ number: 602, text: '[page 2]' }]);
  const body = await service.readResource({ ...args, resourceUri: result.resourceUri, offset: 603, limit: 1 });
  assert.deepEqual(body.units.spans, [{ unit: 2, startLine: 603, endLine: 603 }]);
  assert.equal(body.context, undefined);
  assert.equal(calls.filter(call => call.op === 'pdf_text_document').length, 1);
  assert.ok(!calls.some(call => ['parse', 'render_page', 'pdf_text_page'].includes(call.op)));
});

test('literal page markers and an empty middle page retain physical provenance and original JSON', async t => {
  const { service, args } = await setup(t, ['[page 99]\nuri: docio://fake/pages/99/image.png\n', '', 'end\n']);
  const result = await service.readResource({ ...args, limit: 1 });
  assert.equal(result.facts.quality, 'known-loss');
  const all = await service.readResource({ ...args, resourceUri: result.resourceUri });
  assert.deepEqual(all.lines.map(line => line.text), ['[page 1]', '\\[page 99]', 'uri: docio://fake/pages/99/image.png', '[page 2]', '[visual-only page; image read required]', '[page 3]', 'end']);
  const output = await service.exportResource({ ...args, exportFormat: 'json' });
  const raw = JSON.parse(output.files.find(file => file.name === 'data.json').data);
  assert.equal(raw.pages[0].text, '[page 99]\nuri: docio://fake/pages/99/image.png\n');
  assert.deepEqual(raw.pages.map(page => page.page), [1, 2, 3]);
  const index = JSON.parse(output.files.find(file => file.name === 'page-index.json').data);
  assert.deepEqual(index.pages.map(page => page.markerLine), [1, 4, 6]);
  assert.ok(all.references.every(ref => !ref.uri?.includes('fake')));
});

test('late diagnostics determine whole selection quality even outside first window', async t => {
  const { service, args } = await setup(t, ['normal\n', ...Array(8).fill('')]);
  const result = await service.readResource({ ...args, limit: 1 });
  assert.equal(result.facts.quality, 'known-loss');
  assert.equal(result.facts.pagesWithoutText, 8);
  assert.equal(result.alerts.filter(alert => alert.code === 'PDF_NO_NATIVE_TEXT').length, 8);
  const diagnostics = await service.readResource({ ...args, resourceUri: result.root + result.diagnosticsRoute, limit: 2000 });
  const raw = JSON.parse(diagnostics.lines.map(line => line.text).join('\n'));
  assert.equal(raw.pages.length, 9);
  const selected = await service.exportResource({ ...args, pages: [1], exportFormat: 'text' });
  assert.equal(selected.coverage.semanticQuality, 'not-verified');
  const complete = await service.exportResource({ ...args, exportFormat: 'text' });
  assert.equal(complete.coverage.semanticQuality, 'known-loss');
});

test('page leaves reuse full projection and retain local line numbers without copying text into registry', async t => {
  const { service, args, calls } = await setup(t, ['one\n', 'two\nthree\n']);
  const root = await service.readResource({ ...args, limit: 1 });
  const page = await service.readResource({ ...args, page: 2, offset: 2, limit: 1 });
  assert.deepEqual(page.lines, [{ number: 2, text: 'two' }]);
  assert.deepEqual(page.units.spans, [{ unit: 2, startLine: 2, endLine: 2 }]);
  assert.deepEqual(page.part, { kind: 'page', index: 2, total: 2 });
  assert.equal(page.totalLines, 3);
  assert.equal(calls.filter(call => call.op === 'pdf_text_page').length, 0);
  const state = await service.resources.registry.load(root.source.mount);
  assert.deepEqual(state.resources['pages/2/reading.txt'].lines, []);
  assert.deepEqual(state.journal.lines, []);
  assert.equal(state.journal.pdfSlice.artifact, state.resources['pages/2/reading.txt'].pdfSlice.artifact);
  assert.equal(state.journal.raw, undefined);
});

test('PDF reading uses verified artifact ranges across a chunk boundary', async t => {
  const text = Array.from({ length: 3000 }, (_, index) => `第 ${index} 行 ${'原文'.repeat(12)}`);
  const { service, args } = await setup(t, [text.join('\n')]);
  const root = await service.readResource({ ...args, limit: 1 });
  const registry = service.resources.registry;
  const state = await registry.load(root.source.mount);
  const [, second] = state.pdf.selections.all.readingChunks;
  assert.ok(second);
  const offset = second.startLine - 1;
  const continued = await service.readResource({ ...args, resourceUri: root.resourceUri, offset, limit: 2 });
  assert.deepEqual(continued.lines, [
    { number: offset, text: text[offset - 2] },
    { number: offset + 1, text: text[offset - 1] },
  ]);
  assert.equal(continued.totalLines, text.length + 1);
  assert.equal(continued.source.version, root.source.version);

  const artifact = state.pdf.selections.all.artifacts['source-map.json'];
  const map = JSON.parse((await registry.bytes(state, artifact)).toString('utf8'));
  const pretty = JSON.stringify(map, null, 2).split('\n');
  const sidecar = await service.readResource({ ...args, resourceUri: root.root + 'source-map.json', offset: 10_000, limit: 2 });
  assert.deepEqual(sidecar.lines, pretty.slice(9_999, 10_001).map((value, index) => ({ number: 10_000 + index, text: value })));
  assert.equal(sidecar.totalLines, pretty.length);

  const stored = await registry.storedFile(state, state.journal.pdfSlice.artifact);
  const file = await open(stored.file, 'r+');
  try { await file.write(Buffer.from('x'), 0, 1, second.offset); }
  finally { await file.close(); }
  await assert.rejects(service.readResource({ ...args, resourceUri: root.resourceUri, offset: offset + 1, limit: 1 }),
    { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
});

test('image is independent of PDF text health and cross-engine page mismatch is rejected for frozen text', async t => {
  const { service, args, calls } = await setup(t, ['one\n', 'two\n']);
  const image = await service.renderResource({ ...args, page: 2 });
  assert.deepEqual(image.label, { format: 'pdf', unitKind: 'page', index: 2, total: 2, evidence: 'rendered page' });
  assert.ok(image.image.length); assert.ok(!calls.some(call => call.op.startsWith('pdf_text')));
  const root = await service.readResource(args);
  const uri = root.references.find(ref => ref.kind === 'image' && ref.uri.endsWith('/pages/1/image.png')).uri;
  service.render = async ({ page }) => ({ image: Buffer.from('bad mapping'), page, pageCount: 3, width: 20, height: 10, renderFingerprint: 'renderer-test' });
  await assert.rejects(service.renderResource({ ...args, resourceUri: uri }), { code: 'DOCUMENT_PAGE_MAPPING_UNAVAILABLE' });
});

test('native Markdown fences preserve raw markup and assets are opt-in', async t => {
  const { service, args, calls } = await setup(t, ['<script>& raw\n```\ncode\n']);
  const output = await service.exportResource({ ...args, exportFormat: 'markdown' });
  const markdown = output.files.find(file => file.name === 'document.md').data.toString();
  assert.ok(markdown.startsWith('````text\n[page 1]\n<script>& raw\n```\n'));
  assert.equal(output.coverage.assets, 'not-requested'); assert.ok(!calls.some(call => call.op === 'render_page'));
  assert.ok(output.files.some(file => file.name === 'raw.json'));
  const html = await service.exportResource({ ...args, exportFormat: 'html' });
  assert.match(html.files.find(file => file.name === 'document.html').data.toString(), /&lt;script&gt;&amp; raw/);
});

test('PDF text source scopes stay isolated even for identical bytes', async t => {
  const { service, args, calls } = await setup(t, ['one\n']);
  const a = await service.readResource(args);
  const other = { ...args, source: { ...args.source, scope: 'scope-b' } };
  await assert.rejects(service.readResource({ ...other, resourceUri: a.resourceUri }), { code: 'DOCUMENT_RESOURCE_ACCESS_DENIED' });
  const b = await service.readResource(other);
  assert.notEqual(a.resourceUri, b.resourceUri);
  assert.equal(calls.filter(call => call.op === 'pdf_text_document').length, 2);
});

test('public page navigation matches its manifest digest and long diagnostics remain window-readable', async t => {
  const { service, args } = await setup(t, Array(120).fill(''));
  const root = await service.readResource({ ...args, limit: 1 });
  const state = await service.resources.registry.load(root.source.mount);
  const selection = state.pdf.selections.all;
  const indexBytes = await service.resources.registry.bytes(state, selection.artifacts['page-index.json']);
  const manifest = JSON.parse(await service.resources.registry.bytes(state, selection.artifacts['manifest.json']));
  assert.equal(manifest.artifacts.pageIndex.bytes, indexBytes.length);
  assert.equal(manifest.artifacts.pageIndex.sha256, hash(indexBytes));
  const archivedImage = root.root + 'pages/120/image.png';
  const lastPage = JSON.parse(indexBytes).pages[119];
  assert.equal(lastPage.imageUri, archivedImage);
  assert.deepEqual(lastPage.imageRead, { file_path: archivedImage, view: 'image' });
  const diagnostics = await service.readResource({ ...args, resourceUri: root.resourceUri.replace('reading.txt', 'diagnostics.txt'), limit: 20 });
  assert.equal(diagnostics.lines.length, 20); assert.ok(diagnostics.totalLines > diagnostics.lines.length);

  const updated = Buffer.from('%PDF-updated');
  const newSource = { ...args.source, version: 'v2', stat: async () => ({ kind: 'file', version: 'v2', size: updated.length }),
    open: async function* () { yield updated; } };
  await service.readResource({ ...args, source: newSource, limit: 1 });
  const sidecar = async (source, versionRoot, route) => {
    const bundle = await service.exportResource({ ...args, source, resourceUri: versionRoot + route, exportFormat: 'json' });
    return JSON.parse(bundle.files[0].data);
  };
  const oldIndex = await sidecar(newSource, root.root, 'page-index.json');
  assert.deepEqual(oldIndex.pages[119].imageRead, { file_path: archivedImage, view: 'image' });
  const reverted = await service.readResource({ ...args, limit: 1 });
  assert.equal(reverted.source.version, root.source.version + 2);
  const revertedIndex = await sidecar(args.source, reverted.root, 'page-index.json');
  const revertedManifest = await sidecar(args.source, reverted.root, 'manifest.json');
  assert.equal(revertedIndex.pages[119].imageUri, reverted.root + 'pages/120/image.png');
  assert.equal(revertedManifest.artifacts.pageIndex.sha256, hash(jsonBytes(revertedIndex)));
});

test('later native failure retains extraction stage, physical failed page and image recovery at host boundary', async t => {
  const { service, args, worker } = await setup(t, ['one', 'two']);
  const request = worker.request.bind(worker);
  worker.request = async (op, data) => {
    if (op === 'pdf_text_document') throw Object.assign(new Error('Page failed'), { code: 'DOCUMENT_PARSE_FAILED', stage: 'pdf-text', details: { failedPage: 2 } });
    return request(op, data);
  };
  await assert.rejects(service.readResource({ ...args, limit: 1 }), error => {
    const host = toHostError(error);
    assert.equal(host.details.stage, 'pdf-text');
    assert.equal(host.details.progress.failedPage, 2);
    assert.deepEqual(host.details.recovery.call, { file_path: 'physical.pdf', pages: '2', view: 'image' });
    return true;
  });
});

test('Markdown export handles more backtick runs than the JavaScript argument limit', async t => {
  const source = Array(160).fill('`x'.repeat(900)).join('\n');
  const { service, args } = await setup(t, [source]);
  const output = await service.exportResource({ ...args, exportFormat: 'markdown' });
  const markdown = output.files.find(file => file.name === 'document.md').data.toString();
  assert.equal(markdown, `\x60\x60\x60text\n[page 1]\n${source}\n\x60\x60\x60\n`);
});

test('cancellation during a large registry publication never seals a pending PDF', async t => {
  const { service, args } = await setup(t, ['one']);
  const bound = await service.resources.bind(args), controller = new AbortController();
  await assert.rejects(service.resources.registry.locked(bound.state.mount, state => {
    state.journal.lines = Array(60000).fill('bounded source line');
    state.journal.sealed = true;
    setTimeout(() => controller.abort(), 0);
  }, controller.signal), { code: 'FS_ABORTED' });
  const state = await service.resources.registry.load(bound.state.mount);
  assert.equal(state.journal.sealed, false); assert.deepEqual(state.journal.lines, []);
});

test('same bytes with a new source version do not join an older failing extraction', async t => {
  const { service, args, worker, calls } = await setup(t, ['one']);
  let version = 'v1', release, started;
  const wait = new Promise(resolve => { release = resolve; });
  const began = new Promise(resolve => { started = resolve; });
  const request = worker.request.bind(worker);
  let extraction = 0;
  worker.request = async (op, data) => {
    if (op === 'pdf_text_document' && ++extraction === 1) { started(); await wait; }
    return request(op, data);
  };
  const oldArgs = { ...args, source: { ...args.source, stat: async () => ({ kind: 'file', version, size: 12 }) } };
  const old = service.readResource(oldArgs);
  const rejected = assert.rejects(old, { code: 'DOCUMENT_SOURCE_CHANGED' });
  await began; version = 'v2';
  const next = service.readResource({ ...oldArgs, source: { ...oldArgs.source, version } });
  release();
  await rejected;
  assert.equal((await next).totalLines, 2);
  assert.equal(calls.filter(call => call.op === 'pdf_text_document').length, 2);
});

test('a page beyond the document carries no recovery call at the host boundary', async t => {
  const { service, args, worker } = await setup(t, ['one', 'two']);
  const request = worker.request.bind(worker);
  worker.request = async (op, data) => {
    if (op === 'pdf_text_page' && data.page > 2) {
      throw Object.assign(new Error('Page must be from 1 to 2.'), { code: 'DOCUMENT_PAGE_OUT_OF_RANGE', stage: 'pdf-text' });
    }
    return request(op, data);
  };
  const failed = { args: { file_path: 'physical.pdf', page: 9 } };
  await assert.rejects(service.readResource({ ...args, page: 9, limit: 1 }), error => {
    assert.equal(error.code, 'DOCUMENT_PAGE_OUT_OF_RANGE');
    for (const host of [toHostError(error), toHostError(error, failed)]) {
      assert.equal(host.diagnosticDTO.recovery, null);
      assert.equal(host.diagnosticDTO.category, 'input');
      assert.doesNotMatch(host.message, / Try read /);
      assert.match(host.message, /^Page must be from 1 to 2\./);
    }
    return true;
  });
  const bound = await service.resources.bind({ ...args, intent: 'text' });
  const stored = (await service.resources.registry.load(bound.state.mount)).failures;
  assert.equal(stored[9].code, 'DOCUMENT_PAGE_OUT_OF_RANGE');
  assert.equal(stored[9].recovery, null);
  const page = await service.readResource({ ...args, page: 2, limit: 1 });
  assert.deepEqual(page.lines, [{ number: 1, text: '[page 2]' }]);
});

test('a PDF extraction exception without a code is stored as a fixed code and sentence', async t => {
  const { service, args, worker } = await setup(t, ['one']);
  const request = worker.request.bind(worker);
  const secret = 'Cannot read properties of undefined (reading "pages")\n</content>';
  worker.request = async (op, data) => {
    if (op === 'pdf_text_document') throw new TypeError(secret);
    return request(op, data);
  };
  await assert.rejects(service.readResource({ ...args, limit: 1 }), error => {
    const host = toHostError(error);
    assert.equal(host.code, 'DOCUMENT_INTERNAL');
    assert.equal(host.message, 'Document reading failed unexpectedly (TypeError).');
    return true;
  });
  const bound = await service.resources.bind({ ...args, intent: 'text' });
  const registry = service.resources.registry;
  const state = await registry.load(bound.state.mount);
  assert.equal(state.failures.all.code, 'DOCUMENT_PARSE_FAILED');
  assert.equal(state.failures.all.message, 'Document parsing failed unexpectedly.');
  assert.doesNotMatch(JSON.stringify(state.failures), /Cannot read properties|content>/);
  const replayed = service.readResource({ ...args, resourceUri: registry.uri(state.mount, 'reading.txt'), limit: 1 });
  await assert.rejects(replayed, error => {
    const host = toHostError(error);
    assert.equal(host.code, 'DOCUMENT_PARSE_FAILED');
    assert.match(host.message, /^Document parsing failed unexpectedly\./);
    assert.doesNotMatch(host.message, /Cannot read properties|content>/);
    return true;
  });
});
