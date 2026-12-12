import { parsePageSelection, resolvePages } from '../dist/view/pages.js';
import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtemp, writeFile, readFile, mkdir, rm, symlink, readdir } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DocumentService } from '../dist/document-service.js';
import { WorkspaceServices } from '../dist/workspace-services.js';
import { escapePortableMarkdown } from '../dist/portable-text.js';
import { nativePdfHealth, writePdfNativeFixture } from './pdf-native-worker-fixture.js';

function source(text = '%PDF-synthetic', path = 'report.pdf') {
  const bytes = Buffer.from(text);
  return { identity: 'source', path, version: 'v1',
    stat: async () => ({ version: 'v1', kind: 'file', size: bytes.length }), open: async function* () { yield bytes; } };
}
function backend() {
  return { parses: 0, renders: [],
    async request(op, data) {
      if (op === 'health') return { parseFingerprint: 'p', workbookFingerprint: 'w', renderFingerprint: 'r' };
      if (op === 'parse') {
        this.parses++;
        const workbook = data.format === 'xlsx';
        const raw = workbook ? {
          schema: 'Workbook', selection: data.selection,
          sheets: [{ name: ' Data ', order: 1, expanded: true, state: 'visible', merges: [],
            cells: [
              { address: 'A1', kind: 'string', value: '00123 <markup>' },
              { address: 'B1', kind: 'formula', formula: '=1/0', cached: { status: 'error', value: '#DIV/0!' } },
            ] }],
        } : { name: 'parsed', pages: { 1: {} }, texts: [], pictures: [], tables: [] };
        await writeFile(join(data.outputDir, 'document.json'), JSON.stringify(raw));
        await writeFile(join(data.outputDir, 'view.txt'), 'Reading body <markup> & data\n');
        await writeFile(join(data.outputDir, 'index.json'), JSON.stringify({ totalLines: 1, blocks: [] }));
        return {
          format: data.format, pageCount: workbook ? null : 1, selection: data.selection ?? {},
          locationKind: workbook ? 'worksheet-cell' : 'physical-page', coverage: {}, warnings: [],
          totalLines: 1, parserFingerprint: workbook ? 'w' : 'p', serializerVersion: 's',
          artifacts: { document: 'document.json', view: 'view.txt', index: 'index.json' },
        };
      }
      const makeFakePng = width => {
        const png = Buffer.alloc(24);
        Buffer.from('89504e470d0a1a0a', 'hex').copy(png);
        png.write('IHDR', 12);
        png.writeUInt32BE(width, 16);
        png.writeUInt32BE(10, 20);
        return png;
      };
      if (op === 'render_pages') {
        const pageCount = 3;
        const selected = resolvePages(data.pages, 3, data.maxImages);
        if (selected.length > data.maxImages) {
          throw Object.assign(new Error(`Document has ${pageCount} pages, exceeding ${data.maxImages}.`), { code: 'DOCUMENT_TOO_LARGE' });
        }
        const sourceSha256 = createHash('sha256').update(await readFile(data.source)).digest('hex');
        const renderedPages = [];
        for (const page of selected) {
          if (page > pageCount) {
            throw Object.assign(new Error(`Page must be from 1 to ${pageCount}.`), { code: 'DOCUMENT_PAGE_OUT_OF_RANGE' });
          }
          this.renders.push({ page, dpi: data.config.renderDpi, bytes: data.config.maxImageBytes });
          const artifact = `page-${page}.png`;
          await writeFile(join(data.outputDir, artifact), makeFakePng(data.config.renderDpi));
          renderedPages.push({ page, width: data.config.renderDpi, height: 10, dpi: data.config.renderDpi, artifact, warnings: [] });
        }
        return { sourceSha256, pageCount, dpi: data.config.renderDpi, renderer: 'fake', renderFingerprint: data.renderFingerprint ?? 'r', warnings: [], renderedPages };
      }
      assert.equal(op, 'render_page');
      this.renders.push({ page: data.page, dpi: data.config.renderDpi, bytes: data.config.maxImageBytes });
      await writeFile(join(data.outputDir, 'page.png'), makeFakePng(data.config.renderDpi));
      return { page: data.page, pageCount: 3, width: data.config.renderDpi, height: 10, renderer: 'fake', renderFingerprint: 'r', warnings: [], artifacts: { image: 'page.png' } };
    }, async dispose() {},
  };
}
async function setup(t, config = {}, dependencies = {}) {
  const workspace = await mkdtemp(join(tmpdir(), 'document-export-'));
  const worker = backend();
  const service = new DocumentService(config, { workspace, officeWorker: worker, workbookWorker: worker, rendererWorker: worker, ...dependencies });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  return { service, worker, workspace };
}

test('page selections parse increasing positive ranges and deduplicate page numbers', () => {
  assert.deepEqual(parsePageSelection('3-5, 1, 3', 200), [1, 3, 4, 5]);
  assert.deepEqual(parsePageSelection('10,8-9,10', 3), [8, 9, 10]);
  for (const [spec, expected] of [['-2', [1, 2]], ['1-', [1, 2, 3, 4]], ['-1,3-', [1, 3, 4]], ['4-, 2-3, 3', [2, 3, 4]]]) {
    const selection = parsePageSelection(spec, 4);
    assert.deepEqual(resolvePages(JSON.parse(JSON.stringify(selection)), 4, 4), expected);
  }
  assert.throws(() => resolvePages(parsePageSelection('4-', 2), 3, 2), { code: 'DOCUMENT_PAGE_OUT_OF_RANGE' });
  assert.throws(() => resolvePages(parsePageSelection('1,3-', 2), 4, 2), { code: 'DOCUMENT_TOO_LARGE' });
  assert.throws(() => parsePageSelection('1,3,5-', 2), { code: 'INVALID_ARGS' });
  assert.throws(() => parsePageSelection('2,4,6', 2), { code: 'INVALID_ARGS' });
  for (const value of ['', '0', 'all', '2-1', '1,', '1.5', '1-10000000000', [1]]) assert.throws(() => parsePageSelection(value, 200), { code: 'INVALID_ARGS' });
});

test('read and multiple exports reuse the same full parse, including when read populates the cache first', async t => {
  const { service, worker, workspace } = await setup(t);
  const input = { source: source('synthetic presentation', 'presentation.pptx'), format: 'pptx' };
  await service.readResource(input);
  const txt = await service.exportResource({ ...input, exportFormat: 'text' });
  const md = await service.exportResource({ ...input, exportFormat: 'markdown' });
  const html = await service.exportResource({ ...input, exportFormat: 'html' });
  const json = await service.exportResource({ ...input, exportFormat: 'json' });
  assert.equal(worker.parses, 1);
  const mainText = output => output.mainFiles.find(file => file.name === output.main).data.toString();
  assert.match(mainText(txt), /^Reading body <markup> & data/);
  assert.match(mainText(md), /Reading body &lt;markup&gt; &amp; data/);
  assert.match(mainText(html), /<pre>Reading body &lt;markup&gt; &amp; data/);
  assert.equal(JSON.parse(mainText(json)).name, 'parsed');
  assert.ok(service.root.startsWith(join(workspace, '.agents', 'docio', 'cache')));
});

test('original export works across formats while xml export rejects non-Word documents', async t => {
  const { service } = await setup(t);
  for (const [format, path] of [['pdf', 'report.pdf'], ['pptx', 'deck.pptx']]) {
    const raw = await service.exportResource({ source: source('synthetic', path), format, exportFormat: 'original' });
    assert.equal(raw.category, 'raw');
    assert.equal(raw.mainFiles.length, 1);
    assert.equal(raw.mainFiles[0].data.toString(), 'synthetic');
    await assert.rejects(
      service.exportResource({ source: source('synthetic', path), format, exportFormat: 'xml' }),
      error => error.code === 'DOCUMENT_INVALID_ARGUMENT' && /xml export applies only to Word/.test(error.message),
    );
  }
});

test('portable Markdown escaping preserves math spans, trusted inline tags and blockquotes while escaping raw HTML', () => {
  assert.equal(
    escapePortableMarkdown('> Quote with <tag> & $L=<a, b>$ and x<sub>1</sub> + y<sup>2</sup>'),
    '> Quote with &lt;tag&gt; &amp; $L=<a, b>$ and x<sub>1</sub> + y<sup>2</sup>',
  );
  assert.equal(
    escapePortableMarkdown('| line1<br>line2 & <tag> | literal\\<br> |'),
    '| line1<br>line2 &amp; &lt;tag&gt; | literal\\&lt;br&gt; |',
  );
  assert.equal(
    escapePortableMarkdown('<strong>Bold</strong> <em>Italic</em> <u>Under</u> <span style="color:red">Red</span> <span data-pdf-encoding="unverified">B</span>'),
    '<strong>Bold</strong> <em>Italic</em> <u>Under</u> <span style="color:red">Red</span> <span data-pdf-encoding="unverified">B</span>',
  );
  assert.equal(
    escapePortableMarkdown('\\<strong>lit</strong> <script>x</script> <span onclick="x">y</span> <span>z</span>'),
    '\\&lt;strong&gt;lit</strong> &lt;script&gt;x&lt;/script&gt; &lt;span onclick="x"&gt;y</span> &lt;span&gt;z</span>',
  );
});

test('PNG export renders whole document when pages omitted and preserves dimensions independently of attachment limits', async t => {
  const { service, worker } = await setup(t);
  const input = { source: source(), format: 'pdf', exportFormat: 'png', imageLimits: { maxImageBytes: 1 } };
  const whole = await service.exportResource(input);
  assert.deepEqual(whole.mainFiles.map(file => file.name), ['page-0001.png', 'page-0002.png', 'page-0003.png']);
  assert.deepEqual(whole.mainFiles.map(file => file.page), [1, 2, 3]);
  assert.equal(whole.main, null);
  const selected = await service.exportResource({ ...input, pages: '3,1,3', dpi: 200 });
  assert.deepEqual(selected.mainFiles.map(file => file.page), [1, 3]);
  assert.equal(selected.mainFiles[0].data.readUInt32BE(16), 200);
  await service.exportResource({ ...input, pages: '1,3', dpi: 200 });
  assert.equal(worker.renders.length, 5);
  assert.ok(worker.renders.every(call => call.bytes === service.config.maxImageBytes));
  await assert.rejects(service.exportResource({ ...input, pages: '4' }), { code: 'DOCUMENT_PAGE_OUT_OF_RANGE' });
});

test('whole PNG export stops at the page budget while explicit high pages remain selectable', async t => {
  const { service } = await setup(t, { maxDocumentPages: 2 });
  const args = { source: source(), format: 'pdf', exportFormat: 'png' };
  await assert.rejects(service.exportResource({ ...args, pages: '1-' }), { code: 'DOCUMENT_TOO_LARGE' });
  const selected = await service.exportResource({ ...args, pages: '2-' });
  assert.deepEqual(selected.mainFiles.map(file => file.page), [2, 3]);
});

test('workbook exports preserve exact selection, formula caches and source value types', async t => {
  const { service, worker } = await setup(t);
  const selection = { sheet: ' Data ', range: 'A1:B2' };
  const args = { source: source('synthetic worksheet', 'workbook.xlsx'), format: 'xlsx', selection };
  const result = await service.exportResource({ ...args, exportFormat: 'json' });
  const workbook = JSON.parse(result.mainFiles.find(file => file.name === result.main).data);
  assert.equal(workbook.schema, 'Workbook');
  assert.deepEqual(workbook.selection, selection);
  assert.equal(workbook.sheets[0].cells[0].value, '00123 <markup>');
  assert.equal(workbook.sheets[0].cells[1].cached.value, '#DIV/0!');
  assert.equal(worker.parses, 1);
  const html = await service.exportResource({ ...args, exportFormat: 'html' });
  assert.match(html.mainFiles.find(file => file.name === html.main).data.toString(), /00123 &lt;markup&gt;/);
});

test('workspace routing is lazy and isolated, with no user cache fallback', async t => {
  const workspace = await mkdtemp(join(tmpdir(), 'document-workspaces-'));
  let parses = 0;
  const pdfTextWorker = {
    async request(op, data) {
      if (op === 'health') return nativePdfHealth(data.config);
      assert.equal(op, 'pdf_text_document');
      parses++;
      return writePdfNativeFixture(data);
    },
    async dispose() {},
  };
  const services = new WorkspaceServices({}, { pdfTextWorker });
  t.after(async () => { await services.close(); await rm(workspace, { recursive: true, force: true }); });
  assert.equal(services.services.size, 0);
  assert.throws(() => services.forWorkspace(undefined), { code: 'DOCUMENT_WORKSPACE_REQUIRED' });
  assert.throws(() => services.forWorkspace('relative'), { code: 'DOCUMENT_WORKSPACE_REQUIRED' });
  const a = services.forWorkspace(join(workspace, 'a')), b = services.forWorkspace(join(workspace, 'b'));
  assert.notEqual(a, b);
  assert.notEqual(a.cache.root, b.cache.root);
  assert.equal(services.forWorkspace(join(workspace, 'a')), a);
  await a.derivePdfDocumentText({ source: source(), format: 'pdf' });
  assert.equal(b.cache.entries.size, 0);
  await b.derivePdfDocumentText({ source: source(), format: 'pdf' });
  assert.equal(parses, 2);
  assert.equal(a.cache.entries.size, 1);
  assert.equal(b.cache.entries.size, 1);
});

test('export counts the complete bundle against its artifact budget', async t => {
  const { service } = await setup(t);
  const args = { source: source(), format: 'pdf', exportFormat: 'png', pages: '1-' };
  const first = await service.exportResource(args);
  const total = first.mainFiles.reduce((sum, file) => sum + file.data.length, 0);
  assert.ok(first.mainFiles.length > 1);
  service.config.maxArtifactBytes = total;
  const boundary = await service.exportResource(args);
  assert.deepEqual(boundary.mainFiles, first.mainFiles);
  service.config.maxArtifactBytes = total - 1;
  await assert.rejects(service.exportResource(args), { code: 'DOCUMENT_TOO_LARGE' });
});

test('workspace cache refuses a junction instead of storing source snapshots outside the workspace', async t => {
  const root = await mkdtemp(join(tmpdir(), 'document-cache-alias-'));
  t.after(() => rm(root, { recursive: true, force: true }));
  const workspace = join(root, 'workspace'), outside = join(root, 'outside');
  await mkdir(join(workspace, '.agents', 'docio'), { recursive: true });
  await mkdir(outside);
  await symlink(outside, join(workspace, '.agents', 'docio', 'cache'), process.platform === 'win32' ? 'junction' : 'dir');
  const service = new DocumentService({}, { workspace, officeWorker: backend() });
  await assert.rejects(service.readResource({ source: source(), format: 'pdf' }), { code: 'DOCUMENT_STORAGE_UNAVAILABLE' });
  await assert.rejects(service.close(), { code: 'DOCUMENT_STORAGE_UNAVAILABLE' });
  assert.deepEqual(await readdir(outside), []);
});
