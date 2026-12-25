import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { zipSync, strToU8 } from 'fflate';
import sharp from 'sharp';
import { fontWithCmap } from './word-embedded-font-fixture.js';
import { DocumentService } from '../dist/document-service.js';
import { WorkspaceServices } from '../dist/workspace-services.js';
import { documentFormat } from '../dist/host/source.js';
import { NodeDocumentJobs } from '../dist/node-document-jobs.js';
import { sharedWorkers } from './helpers/worker-pool.js';

function book({ missing = false, missingAll = false } = {}) {
  return Buffer.from(zipSync({
    mimetype: [strToU8('application/epub+zip'), { level: 0 }],
    'META-INF/container.xml': strToU8('<container xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="OPS/package.opf" media-type="application/oebps-package+xml"/></rootfiles></container>'),
    'OPS/package.opf': strToU8('<package xmlns="http://www.idpf.org/2007/opf" version="3.0"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>阅读回归书</dc:title><dc:creator>Test author</dc:creator><dc:language>zh</dc:language></metadata><manifest><item id="two" href="two.xhtml" media-type="application/xhtml+xml"/><item id="one" href="one.xhtml" media-type="application/xhtml+xml"/></manifest><spine><itemref idref="one"/><itemref idref="two"/></spine></package>'),
    ...(!missingAll ? { 'OPS/two.xhtml': strToU8('<html xmlns="http://www.w3.org/1999/xhtml"><body><h1>第二章</h1><p>最后一个段落，尾部完整。</p></body></html>') } : {}),
    ...(!missing && !missingAll ? { 'OPS/one.xhtml': strToU8('<html xmlns="http://www.w3.org/1999/xhtml"><body><h1 id="chapter-one">第一章</h1><p>中文与 emoji 😀，literal &amp; &lt;tag&gt;。</p><p>H<sub>2</sub>O and E=mc<sup>2</sup></p><table><tr><th>列 A</th><th>列 B</th></tr><tr><td>甲</td><td>乙</td></tr></table><img src="missing.png" alt="图像替代文本"/><script>DO_NOT_EXECUTE_OR_INCLUDE</script></body></html>') } : {}),
  }));
}

function source(bytes, path = 'book.epub') {
  return { path, identity: path, version: 'v1', world: 'ebook-test', scope: 'test-session',
    stat: async () => ({ kind: 'file', version: 'v1', size: bytes.length }),
    open: async function* () { yield bytes; } };
}

async function setup(t, config = {}) {
  const workspace = await mkdtemp(join(tmpdir(), 'docio-ebook-test-'));
  const worker = { request: async () => { throw new Error('Unexpected Office worker request from ebook reading'); }, dispose: async () => {} };
  const service = new DocumentService({ ...config, parseTimeoutMs: 30000 }, { workspace, officeWorker: worker, ebookThread: sharedWorkers.ebookThread() });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  return { service, workspace, args: { source: source(book()), format: 'epub', workspace } };
}

test('EPUB public reading preserves spine order, source map and frozen continuation', async t => {
  const { service, args } = await setup(t);
  const limit = 4;
  let result = await service.readResource({ ...args, limit });
  assert.equal(service.cache.entries.size, 0);
  assert.equal(result.source.format, 'epub');
  assert.equal(result.source.locationKind, 'ebook-section');
  const uri = result.resourceUri, lines = [...result.lines];
  let reads = 0;
  while (lines.length < result.totalLines) {
    assert.ok(++reads < 100);
    const offset = result.lines.at(-1).number + 1;
    const { resourceUri } = result;
    const resolved = await service.resolveResource({ uri: resourceUri });
    assert.equal(resolved.format, 'epub');
    result = await service.readResource({ ...args, resourceUri, offset, limit });
    lines.push(...result.lines);
  }
  assert.deepEqual(lines.map(line => line.number), Array.from({ length: lines.length }, (_, index) => index + 1));
  const text = lines.map(line => line.text).join('\n');
  assert.ok(text.indexOf('第一章') < text.indexOf('第二章'));
  for (const expected of ['中文与 emoji 😀', '最后一个段落，尾部完整。', '甲', '乙', '图像替代文本']) assert.ok(text.includes(expected), expected);
  assert.ok(!text.includes('DO_NOT_EXECUTE_OR_INCLUDE'));
  const mapped = await service.exportResource({ ...args, resourceUri: uri.replace(/reading\.txt$/, 'meta/source-map.json'), exportFormat: 'json' });
  const map = JSON.parse(mapped.mainFiles.find(file => file.name === mapped.main).data.toString('utf8'));
  assert.ok(map.entries.some(entry => entry.section === 1 && entry.href === 'OPS/one.xhtml'));
  assert.ok(map.entries.some(entry => entry.section === 2 && entry.href === 'OPS/two.xhtml'));
  const exported = await service.exportResource({ ...args, exportFormat: 'text' });
  assert.match(exported.mainFiles.find(file => file.name === exported.main).data.toString('utf8'), /最后一个段落/);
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
  assert.equal(portable.assetRecords.length, 1);
  assert.equal(portable.assetRecords[0].status, 'unavailable');
});

test('ebook extension detection and shared selectors reject unsupported fixed pages/images', async t => {
  const { service, args } = await setup(t);
  for (const format of ['epub', 'azw3', 'mobi']) assert.equal(documentFormat(`BOOK.${format.toUpperCase()}`), format);
  assert.equal(documentFormat('book.awz3'), undefined);
  await assert.rejects(service.readResource({ ...args, page: 1 }), { code: 'DOCUMENT_PAGE_TEXT_UNAVAILABLE' });
  await assert.rejects(service.renderResource(args), { code: 'DOCUMENT_PAGE_TEXT_UNAVAILABLE' });
  await assert.rejects(service.exportResource({ ...args, exportFormat: 'png', pages: '1-' }), { code: 'DOCUMENT_PAGE_TEXT_UNAVAILABLE' });
  await assert.rejects(service.readResource({ ...args, selection: { sheet: 'Sheet1' } }), { code: 'INVALID_ARGS' });
});

test('EPUB with all spine resources missing fails while partially missing spine degrades with explicit loss warning', async t => {
  const { service, args } = await setup(t);
  await assert.rejects(service.readResource({ ...args, source: source(book({ missingAll: true })) }), { code: 'DOCUMENT_CORRUPT' });
  const partial = await service.readResource({ ...args, source: source(book({ missing: true }), 'partial.epub') });
  assert.equal(partial.facts.quality, 'known-loss');
  assert.ok(partial.lines.some(line => line.text.includes('第二章')));
  assert.ok(partial.alerts.some(alert => alert.code === 'EBOOK_SPINE_RESOURCE_MISSING'));
  const ledger = await service.readResource({ ...args, source: source(book({ missing: true }), 'partial.epub'), resourceUri: partial.resourceUri.replace(/reading\.txt$/, 'issues.txt') });
  assert.match(ledger.lines.map(line => line.text).join('\n'), /EBOOK_SPINE_RESOURCE_MISSING/);
});

test('EPUB content is identified behind an Office extension', async t => {
  const { service, args } = await setup(t);
  const result = await service.readResource({ ...args, source: source(book(), 'aliased.docx'), format: 'docx' });
  assert.equal(result.source.format, 'epub');
});

test('workspace ebook reading resolves a registered continuation', async t => {
  const { workspace, args } = await setup(t);
  const services = new WorkspaceServices({});
  t.after(() => services.close());
  const first = await services.readResource({ ...args, workspace, limit: 2 });
  const resolved = await services.resolveResource({ uri: first.resourceUri, workspace });
  assert.equal(resolved.format, 'epub');
  assert.ok(first.totalLines > first.lines.length);
  const following = await services.readResource({ ...args, resourceUri: first.resourceUri, offset: 3, limit: 2 });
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
  service.config.totalTimeoutMs = 1;
  await assert.rejects(service.readResource(args), error => error.code === 'DOCUMENT_TIMEOUT' && error.retryable);
  service.config.totalTimeoutMs = 30000;
  const result = await service.readResource(args);
  assert.ok(result.lines.some(line => line.text.includes('第一章')));
});

test('ambiguous EPUB characters preserve every location in the source map and deduplicate ledger samples', async t => {
  const { service, args } = await setup(t);
  args.source = source(Buffer.from(zipSync({
    mimetype: strToU8('application/epub+zip'),
    'META-INF/container.xml': strToU8('<container><rootfiles><rootfile full-path="book.opf"/></rootfiles></container>'),
    'book.opf': strToU8('<package><manifest><item id="a" href="text.xhtml" media-type="application/xhtml+xml"/>'
      + '<item id="f" href="book.ttf" media-type="font/ttf"/></manifest><spine><itemref idref="a"/></spine></package>'),
    'text.xhtml': strToU8('<html><head><style>@font-face{font-family:Local;src:url(book.ttf)}p{font-family:Local}</style>'
      + '</head><body><p>One &#xE101;</p><p>Second &#xE101;</p></body></html>'),
    'book.ttf': fontWithCmap([[0xe101, 2], [0x003d, 2], [0x00bc, 2]]),
  })));
  const root = await service.readResource(args);
  assert.deepEqual(root.lines.map(line => line.text), ['One [unknown symbol]', 'Second [unknown symbol]']);
  const read = async route => {
    const resourceUri = root.resourceUri.replace(/reading\.txt$/, route);
    const result = await service.readResource({ ...args, resourceUri });
    return result.lines.map(line => line.text).join('\n');
  };
  const map = JSON.parse(await read('meta/source-map.json'));
  assert.equal(map.entries.length, 2);
  assert.deepEqual(map.unresolvedCharacters.map(item => item.offset), [4, 7]);
  assert.notEqual(map.unresolvedCharacters[0].node, map.unresolvedCharacters[1].node);
  for (const item of map.unresolvedCharacters) {
    assert.equal(item.marker, '[unknown symbol]');
    assert.deepEqual(item.candidates.map(c => c.text).sort(), ['=', '¼']);
  }
  const ledger = await read('issues.txt');
  assert.equal(ledger.match(/SYMBOL_PUA_UNMAPPED/g).length, 1);
  assert.equal(ledger.match(/Possible readings · /g).length, 1);
});

test('visual-only CSS background sections and ruby gaiji images deliver real figure pixels without duplicate stylesheet assets', async t => {
  const { service, args } = await setup(t);
  const bgPng = await sharp({ create: { width: 4, height: 3, channels: 4, background: '#114488' } }).png().toBuffer();
  const gaijiPng = await sharp({ create: { width: 2, height: 2, channels: 4, background: '#884411' } }).png().toBuffer();
  args.source = source(Buffer.from(zipSync({
    mimetype: [strToU8('application/epub+zip'), { level: 0 }],
    'META-INF/container.xml': strToU8('<container xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="OPS/book.opf" media-type="application/oebps-package+xml"/></rootfiles></container>'),
    'OPS/book.opf': strToU8('<package xmlns="http://www.idpf.org/2007/opf" version="3.0"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Visual</dc:title></metadata><manifest>'
      + '<item id="s1" href="Text/part.xhtml" media-type="application/xhtml+xml"/>'
      + '<item id="s2" href="Text/ch1.xhtml" media-type="application/xhtml+xml"/>'
      + '<item id="css" href="Styles/part.css" media-type="text/css"/>'
      + '<item id="bg" href="Images/divider.png" media-type="image/png"/>'
      + '<item id="g" href="Images/gaiji.png" media-type="image/png"/>'
      + '</manifest><spine><itemref idref="s1"/><itemref idref="s2"/></spine></package>'),
    'OPS/Styles/part.css': strToU8('body.divider { background-image: url(../Images/divider.png); }'),
    'OPS/Text/part.xhtml': strToU8('<html xmlns="http://www.w3.org/1999/xhtml"><head><title></title><link rel="stylesheet" href="../Styles/part.css"/></head><body class="divider"></body></html>'),
    'OPS/Text/ch1.xhtml': strToU8('<html xmlns="http://www.w3.org/1999/xhtml"><head><title>一</title></head><body><p><ruby>去<rt>チー</rt><img src="../Images/gaiji.png" alt=""/><rt>ナー</rt>啊<rt>ア</rt></ruby></p></body></html>'),
    'OPS/Images/divider.png': bgPng,
    'OPS/Images/gaiji.png': gaijiPng,
  })), 'visual.epub');
  const root = await service.readResource({ ...args, limit: 200 });
  assert.deepEqual(root.lines.map(line => line.text), [
    '[figure figures/1]',
    '去(チー)[figure figures/2](ナー)啊(ア)',
  ]);
  assert.ok(!root.alerts.some(alert => alert.code === 'EBOOK_EMPTY_SECTION'));
  assert.equal(root.references.filter(ref => ref.kind === 'image').length, 2);
  for (const [index, dims] of [[1, [4, 3]], [2, [2, 2]]]) {
    const imgUri = root.resourceUri.replace(/reading\.txt$/, `figures/${index}/image.png`);
    const rendered = await service.renderResource({ ...args, resourceUri: imgUri });
    assert.equal(rendered.width, dims[0]);
    assert.equal(rendered.height, dims[1]);
  }
});
