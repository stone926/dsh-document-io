import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { zipSync, strToU8 } from 'fflate';
import { DocumentService } from '../dist/document-service.js';
import { WorkspaceServices } from '../dist/workspace-services.js';
import { documentFormat } from '../dist/host/index.js';
import { NodeDocumentJobs } from '../dist/node-document-jobs.js';

function book({ missing = false } = {}) {
  return Buffer.from(zipSync({
    mimetype: [strToU8('application/epub+zip'), { level: 0 }],
    'META-INF/container.xml': strToU8('<container xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="OPS/package.opf" media-type="application/oebps-package+xml"/></rootfiles></container>'),
    'OPS/package.opf': strToU8('<package xmlns="http://www.idpf.org/2007/opf" version="3.0"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>阅读回归书</dc:title><dc:creator>Test author</dc:creator><dc:language>zh</dc:language></metadata><manifest><item id="two" href="two.xhtml" media-type="application/xhtml+xml"/><item id="one" href="one.xhtml" media-type="application/xhtml+xml"/></manifest><spine><itemref idref="one"/><itemref idref="two"/></spine></package>'),
    'OPS/two.xhtml': strToU8('<html xmlns="http://www.w3.org/1999/xhtml"><body><h1>第二章</h1><p>最后一个段落，尾部完整。</p></body></html>'),
    ...(!missing ? { 'OPS/one.xhtml': strToU8('<html xmlns="http://www.w3.org/1999/xhtml"><body><h1 id="chapter-one">第一章</h1><p>中文与 emoji 😀，literal &amp; &lt;tag&gt;。</p><p>H<sub>2</sub>O and E=mc<sup>2</sup></p><table><tr><th>列 A</th><th>列 B</th></tr><tr><td>甲</td><td>乙</td></tr></table><img src="missing.png" alt="图像替代文本"/><script>DO_NOT_EXECUTE_OR_INCLUDE</script></body></html>') } : {}),
  }));
}

function source(bytes, path = 'book.epub') {
  return { path, identity: path, version: 'v1', world: 'ebook-test', scope: 'test-session',
    stat: async () => ({ kind: 'file', version: 'v1', size: bytes.length }),
    open: async function* () { yield bytes; } };
}

async function setup(t, config = {}) {
  const workspace = await mkdtemp(join(tmpdir(), 'docio-ebook-test-'));
  const worker = { request: async () => { throw new Error('Ebook must not start Python/Office'); }, dispose: async () => {} };
  const service = new DocumentService({ ...config, parseTimeoutMs: 30000 }, { workspace, worker });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  return { service, workspace, args: { source: source(book()), format: 'epub', workspace } };
}

test('EPUB public reading preserves spine order, source map and frozen continuation without Python', async t => {
  const { service, args } = await setup(t);
  const limit = 4;
  let result = await service.readResource({ ...args, limit });
  assert.equal(result.source.format, 'epub');
  assert.equal(result.source.locationKind, 'ebook-section');
  const uri = result.resourceUri, lines = [...result.lines];
  let reads = 0;
  while (lines.length < result.totalLines) {
    assert.ok(++reads < 100);
    const offset = result.lines.at(-1).number + 1;
    const { resourceUri, cursor } = result;
    const resolved = await service.resolveResource({ uri: resourceUri });
    assert.equal(resolved.format, 'epub');
    result = await service.readResource({ ...args, resourceUri, offset, limit, cursor });
    lines.push(...result.lines);
  }
  assert.deepEqual(lines.map(line => line.number), Array.from({ length: lines.length }, (_, index) => index + 1));
  const text = lines.map(line => line.text).join('\n');
  assert.ok(text.indexOf('第一章') < text.indexOf('第二章'));
  for (const expected of ['中文与 emoji 😀', '最后一个段落，尾部完整。', '甲', '乙', '图像替代文本']) assert.ok(text.includes(expected), expected);
  assert.ok(!text.includes('DO_NOT_EXECUTE_OR_INCLUDE'));
  const mapped = await service.exportResource({ ...args, resourceUri: uri.replace(/reading\.txt$/, 'source-map.json'), exportFormat: 'json' });
  const map = JSON.parse(mapped.files.find(file => file.name === mapped.main).data.toString('utf8'));
  assert.ok(map.blocks.some(block => block.locations.some(location => location.section === 1 && location.href === 'OPS/one.xhtml')));
  assert.ok(map.blocks.some(block => block.locations.some(location => location.section === 2 && location.href === 'OPS/two.xhtml')));
  const exported = await service.exportResource({ ...args, exportFormat: 'text' });
  assert.match(exported.files.find(file => file.name === exported.main).data.toString('utf8'), /最后一个段落/);
  const withAssets = await service.exportResource({ ...args, exportFormat: 'text', include_assets: true });
  assert.equal(withAssets.coverage.assets, 'partial');
  assert.ok(withAssets.alerts.some(alert => alert.code === 'OPTIONAL_ASSET_UNAVAILABLE'));
  const whole = await service.readResource({ ...args, limit: 2000 });
  assert.equal(whole.facts.quality, 'known-loss');
  assert.equal(exported.coverage.semanticQuality, whole.facts.quality);
  assert.equal(withAssets.coverage.semanticQuality, whole.facts.quality);
  assert.equal(whole.facts.visualOnlyObjectCount, 1);
  assert.ok(whole.references.some(reference => reference.kind === 'image' && reference.status === 'unavailable'));
  const portable = await service.exportResource({ ...args, exportFormat: 'markdown' });
  assert.equal(portable.coverage.semanticQuality, whole.facts.quality);
  assert.equal(portable.alerts.filter(alert => alert.code === 'OPTIONAL_ASSET_UNAVAILABLE').length, 1);
  assert.ok(portable.files.some(file => file.name === 'assets.json'));
});

test('ebook extension detection and shared selectors reject unsupported fixed pages/images', async t => {
  const { service, args } = await setup(t);
  for (const format of ['epub', 'azw3', 'mobi']) assert.equal(documentFormat(`BOOK.${format.toUpperCase()}`), format);
  assert.equal(documentFormat('book.awz3'), undefined);
  await assert.rejects(service.readResource({ ...args, page: 1 }), { code: 'DOCUMENT_PAGE_TEXT_UNAVAILABLE' });
  await assert.rejects(service.renderResource(args), { code: 'DOCUMENT_PAGE_TEXT_UNAVAILABLE' });
  await assert.rejects(service.exportResource({ ...args, exportFormat: 'png', pages: 'all' }), { code: 'DOCUMENT_PAGE_TEXT_UNAVAILABLE' });
  await assert.rejects(service.readResource({ ...args, selection: { sheet: 'Sheet1' } }), { code: 'INVALID_ARGS' });
});

test('incomplete EPUB fails without publishing a partial reading', async t => {
  const { service, args } = await setup(t);
  await assert.rejects(service.readResource({ ...args, source: source(book({ missing: true })) }), { code: 'DOCUMENT_CORRUPT' });
});

test('EPUB content is identified behind an Office extension', async t => {
  const { service, args } = await setup(t);
  const result = await service.readResource({ ...args, source: source(book(), 'aliased.docx'), format: 'docx' });
  assert.equal(result.source.format, 'epub');
});

test('Node ebook reads and resource continuation work without a Python setup binding', async t => {
  const { workspace, args } = await setup(t);
  const services = new WorkspaceServices({}, {}, { resolveBinding: async () => { throw new Error('No Python setup'); } });
  t.after(() => services.close());
  const first = await services.readResource({ ...args, workspace, limit: 2 });
  const resolved = await services.resolveResource({ uri: first.resourceUri, workspace });
  assert.equal(resolved.format, 'epub');
  assert.ok(first.totalLines > first.lines.length);
  const following = await services.readResource({ ...args, resourceUri: first.resourceUri, offset: 3, limit: 2, cursor: first.cursor });
  assert.equal(following.lines[0].number, 3);
});

test('ebook worker queue waits for cleanup, bounds admission and removes canceled jobs', async () => {
  const jobs = new NodeDocumentJobs(1), events = [];
  let release;
  const first = jobs.run(async () => { events.push('first'); await new Promise(resolve => { release = resolve; }); events.push('cleaned'); });
  await Promise.resolve();
  const controller = new AbortController();
  const canceled = jobs.run(async () => { events.push('canceled-work'); }, controller.signal);
  await assert.rejects(jobs.run(async () => {}), { code: 'DOCUMENT_BUSY' });
  const cancellation = assert.rejects(canceled, { code: 'FS_ABORTED' });
  controller.abort();
  await cancellation;
  const second = jobs.run(async () => { events.push('second'); throw new Error('parser failure'); });
  const failed = assert.rejects(second, /parser failure/);
  assert.deepEqual(events, ['first']);
  release();
  await first; await failed;
  await jobs.run(async () => { events.push('third'); });
  assert.deepEqual(events, ['first', 'cleaned', 'second', 'third']);
});

test('an ebook timeout does not freeze a failure into subsequent reads', async t => {
  const { service, args } = await setup(t);
  service.config.parseTimeoutMs = 1;
  await assert.rejects(service.readResource(args), error => error.code === 'DOCUMENT_TIMEOUT' && error.retryable);
  service.config.parseTimeoutMs = 30000;
  const result = await service.readResource(args);
  assert.ok(result.lines.some(line => line.text.includes('第一章')));
});
