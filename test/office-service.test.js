import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdir, mkdtemp, readFile, writeFile, rm, readdir } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DocumentService } from '../dist/document-service.js';

const pause = ms => new Promise(resolve => setTimeout(resolve, ms));
function source(bytes, extra = {}) {
  return { path: 'synthetic', identity: 'source', scope: 'session', world: 'fs', version: 'v1', size: bytes.length,
    stat: async () => ({ kind: 'file', version: 'v1', size: bytes.length }), open: async function* () { yield bytes; }, ...extra };
}
function worker() {
  return { parses: 0, renders: 0,
    async request(op, data) {
      if (op === 'health') return { workbookFingerprint: 'workbook-1', parseFingerprint: 'parser-1', renderFingerprint: 'raster-1' };
      if (op === 'inspect') return { format: data.format, pageCount: data.format === 'pptx' ? 2 : null };
      if (op === 'parse') {
        this.parses++;
        const content = `A1 formula cache-origin=${data.valueOrigin}; selection=${JSON.stringify(data.selection)}\n`;
        await writeFile(join(data.outputDir, 'book.json'), JSON.stringify({ valueOrigin: data.valueOrigin, selection: data.selection, sheets: [] }));
        await writeFile(join(data.outputDir, 'view.txt'), content);
        await writeFile(join(data.outputDir, 'index.json'), JSON.stringify({ totalLines: 1, blocks: [{ blockId: 'cell:A1', startLine: 1, endLine: 1, locations: [{ sheet: data.selection?.sheet ?? 'Data', address: 'A1', coordinateSpace: 'worksheet-cell' }] }] }));
        return { format: 'xlsx', selection: data.selection ?? {}, pageCount: null, locationKind: 'worksheet-cell', coverage: {}, warnings: [], totalLines: 1,
          parserFingerprint: 'workbook-1', serializerVersion: 'workbook-1', artifacts: { document: 'book.json', view: 'view.txt', index: 'index.json' } };
      }
      this.renders++;
      const png = Buffer.alloc(24); Buffer.from('89504e470d0a1a0a', 'hex').copy(png); png.write('IHDR', 12); png.writeUInt32BE(10, 16); png.writeUInt32BE(10, 20);
      await writeFile(join(data.outputDir, 'page.png'), png);
      return { page: data.page ?? 1, pageCount: 2, width: 10, height: 10, renderer: 'pdfium-mock', renderFingerprint: 'raster-1', warnings: [], artifacts: { image: 'page.png' } };
    }, async dispose() {},
  };
}
async function service(t, config = {}, dependencies = {}) {
  const cacheDir = await mkdtemp(join(tmpdir(), 'document-phase2-service-'));
  const backend = worker();
  const value = new DocumentService(config, { officeWorker: backend, rendererWorker: backend, workbookWorker: backend, workspace: cacheDir, ...dependencies });
  t.after(async () => { await value.close(); await rm(cacheDir, { recursive: true, force: true }); });
  return { value, backend };
}

test('XLSX selection and security scope identify stable views without loading an Office runtime', async t => {
  const { value, backend } = await service(t, {}, { getOfficeProvider: () => assert.fail('Native XLSX parsing requested an Office provider') });
  const input = source(Buffer.from('synthetic-workbook'));
  const first = await value.derive('parse', { source: input, format: 'xlsx', selection: { sheet: ' 财务 ', range: '$a$1' } });
  const again = await value.derive('parse', { source: input, format: 'xlsx', selection: { sheet: ' 财务 ', range: 'A1' } });
  const otherRange = await value.derive('parse', { source: input, format: 'xlsx', selection: { sheet: ' 财务 ', range: 'B1' } });
  const otherScope = await value.derive('parse', { source: { ...input, scope: 'other-session' }, format: 'xlsx', selection: { sheet: ' 财务 ', range: 'A1' } });
  assert.equal(first.metadata.derivedId, again.metadata.derivedId);
  assert.notEqual(first.metadata.derivedId, otherRange.metadata.derivedId);
  assert.notEqual(first.metadata.derivedId, otherScope.metadata.derivedId);
  assert.equal(JSON.parse(first.artifacts['document.json']).valueOrigin, 'source-file');
  assert.equal(JSON.parse(first.artifacts['document.json']).selection.range, 'A1');
  assert.equal(backend.parses, 3);
});

test('legacy normalization is cached independently of selection and labels normalized formula caches', async t => {
  let conversions = 0;
  const normalizer = { async normalize(snapshot) {
    conversions++;
    await pause(30);
    const file = join(snapshot.directory, 'normalized.xlsx');
    await writeFile(file, `synthetic-normalization-${conversions}`);
    return { file, format: 'xlsx', fingerprint: 'kit-1', manifest: { warnings: ['lossy conversion'], engineBackend: 'native' } };
  } };
  const { value } = await service(t, {}, { normalizer, provider: { generation: 'host-1', convertTo: () => assert.fail('Injected normalizer handles the conversion') } });
  const input = source(Buffer.from('synthetic-legacy'));
  const a = await value.derive('parse', { source: input, format: 'xls', selection: { sheet: 'Data', range: 'A1' } });
  await value.derive('parse', { source: input, format: 'xls', selection: { sheet: 'Data', range: 'B1' } });
  const again = await value.derive('parse', { source: input, format: 'xls', selection: { sheet: 'Data', range: 'A1' } });
  assert.equal(conversions, 1);
  assert.equal(a.metadata.derivedId, again.metadata.derivedId);
  assert.equal(a.metadata.normalization.explicitRecalculation, false);
  assert.equal(a.metadata.normalization.sourceFormat, 'xls');
  assert.equal(JSON.parse(a.artifacts['document.json']).valueOrigin, 'normalized-file');
  assert.deepEqual(await readdir(join(value.root, 'jobs')), []);
});

test('a replacement Office service gets its own in-flight legacy reading', async t => {
  const provider = { generation: 'first', convertTo() {} };
  const normalizer = { async normalize(snapshot, format, { expectedGeneration }) {
    const file = join(snapshot.directory, 'normalized.xlsx');
    await writeFile(file, expectedGeneration);
    return { file, format: 'xlsx', fingerprint: expectedGeneration, manifest: { warnings: [] } };
  } };
  const entered = Promise.withResolvers(), resume = Promise.withResolvers();
  const parser = worker(), request = parser.request.bind(parser);
  parser.request = async (op, data, options) => {
    if (op === 'parse' && await readFile(data.source, 'utf8') === 'first') {
      entered.resolve();
      await resume.promise;
    }
    return request(op, data, options);
  };
  const { value } = await service(t, {}, { normalizer, provider, workbookWorker: parser });
  const args = { source: source(Buffer.from('synthetic-legacy')), format: 'xls', selection: { sheet: 'Data', range: 'A1' } };
  const first = assert.rejects(value.derive('parse', args), { code: 'DOCUMENT_BACKEND_CHANGED' });
  await entered.promise;
  provider.generation = 'second';
  const second = value.derive('parse', args);
  resume.resolve();
  await first;
  assert.equal((await second).metadata.normalization.normalizedFormat, 'xlsx');
  assert.equal(parser.parses, 2);
});

test('Office PDF uses a verified format-detection snapshot, provider identity, and original source freshness', async t => {
  let generation = 'provider-1', version = 'v1', opens = 0, conversions = 0, rasterizations = 0, corrupt = false;
  const pdf = Buffer.from('%PDF-synthetic');
  const officePdf = { async convert({ source: input }) {
    conversions++;
    const chunks=[];for await(const chunk of input.open())chunks.push(chunk);
    assert.equal(Buffer.concat(chunks).toString(),'office');
    assert.equal(opens, conversions+1, 'provider consumes frozen bytes without reopening the original source');
    return { pdf, missingFonts: [], cacheKey: 'pdf-key', generation, backend: 'test-office', inspection: { pageCount: 2, warnings: ['Ignored an unreferenced workbook extension relationship.'] } };
  } };
  const renderer = worker(), render = renderer.request.bind(renderer);
  renderer.request = async (op, request, options) => {
    if (op === 'render_page') {
      rasterizations++;
      assert.deepEqual(await readFile(request.source), pdf);
      assert.equal(request.page, 2);
    }
    const result = await render(op, request, options);
    if (op === 'render_page' && corrupt) result.page = 1;
    return result;
  };
  const { value, backend } = await service(t, {}, { officePdf, rendererWorker: renderer });
  const input = source(Buffer.from('office'), {
    open: async function* () { opens++; yield Buffer.from('office'); },
    stat: async () => ({ kind: 'file', version, size: 6 }),
  });
  await assert.rejects(value.render({ source: input, format: 'xlsx' }), { code: 'INVALID_ARGS', reason: 'selector-required' });
  const first = await value.render({ source: input, format: 'xlsx', page: 2 });
  const second = await value.render({ source: input, format: 'xlsx', page: 2 });
  assert.equal(first.renderId, second.renderId);
  assert.equal(first.pageKind, 'printed-page');
  assert.equal(first.mapping, 'unavailable');
  assert.ok(first.warnings.includes('Ignored an unreferenced workbook extension relationship.'));
  assert.equal(first.page, 2);
  assert.equal(first.pageCount, 2);
  assert.equal(rasterizations, 1);
  generation = 'provider-2';
  const third = await value.render({ source: input, format: 'xlsx', page: 2 });
  assert.notEqual(first.renderId, third.renderId);
  assert.equal(rasterizations, 2);
  generation = 'provider-3';
  corrupt = true;
  await assert.rejects(value.render({ source: input, format: 'xlsx', page: 2 }), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  version = 'changed';
  await assert.rejects(value.render({ source: input, format: 'xlsx', page: 2 }), { code: 'DOCUMENT_SOURCE_CHANGED' });
  assert.equal(backend.renders, 0);
  assert.deepEqual(await readdir(join(value.root, 'jobs')), []);
});

test('slide mapping cannot succeed if provider drops hidden slides', async t => {
  const { value } = await service(t, {}, { officePdf: { convert: async () => ({ pdf: Buffer.from('%PDF-fixture'), generation: 'g', cacheKey: 'k', missingFonts: [], inspection: { pageCount: 3, slideCount: 3, liveSlideCount: 3, truncatedSlideCount: 0, hiddenSlides: [2], pageMapping: 'source-order-verified' } }) } });
  await assert.rejects(value.render({ source: source(Buffer.from('slides')), format: 'pptx', page: 1 }), { code: 'DOCUMENT_PAGE_MAPPING_UNAVAILABLE' });
});

test('slide image requests delegate layout caching to the Host and retain the original hidden ordinal', async t => {
  let conversions = 0;
  const officePdf = {
    async convert({ sourceSlides }) {
      conversions++;
      assert.equal(sourceSlides, true);
      return { pdf: Buffer.from('%PDF-synthetic'), generation: 'host-1', cacheKey: 'k', fingerprint: 'layout-1',
        backend: 'dsh-office-kit', missingFonts: [], inspection: { slideCount: 2, liveSlideCount: 2,
          truncatedSlideCount: 0, hiddenSlides: [2], pageMapping: 'source-order-verified' } };
    },
  };
  const { value } = await service(t, {}, { officePdf });
  const input = source(Buffer.from('source deck'));
  const [first, hidden] = await Promise.all([1, 2].map(page => value.render({ source: input, format: 'pptx', page })));
  assert.equal(conversions, 2);
  assert.equal(first.pageKind, 'slide');
  assert.equal(first.sourceSlideHidden, false);
  assert.equal(hidden.page, 2);
  assert.equal(hidden.sourceSlideHidden, true);
  assert.equal((await value.render({ source: input, format: 'pptx', page: 2 })).renderId, hidden.renderId);
  assert.equal(conversions, 3);
});

test('direct slide painting checks the original ordinal, paints the prepared copy and caches the image', async t => {
  const backend = worker(), request = backend.request.bind(backend);
  const digest = bytes => createHash('sha256').update(bytes).digest('hex');
  const prepared = Buffer.from('same slides with slide 2 visible');
  backend.request = async (op, data) => {
    if (op !== 'prepare_slide_pdf') return request(op, data);
    await mkdir(data.outputDir);
    await writeFile(join(data.outputDir, 'visible.pptx'), prepared);
    return { artifacts: { source: 'visible.pptx' }, sourceSha256: digest(await readFile(data.source)), preparedSha256: digest(prepared),
      slideCount: 2, liveSlideCount: 2, truncatedSlideCount: 0, hiddenSlides: [2], pageMapping: 'source-order-verified' };
  };
  const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC', 'base64');
  let paints = 0, pageCount = 2;
  const provider = { generation: 'host-direct', async renderImages({ source: input, pages, dpi }, signal) {
    const read = await input.read(signal, 1024);
    assert.deepEqual(read.bytes, prepared);
    assert.deepEqual(pages, [2]);
    paints++;
    return { pageCount, dpi, missingFonts: ['example-font'], images: [{ page: 2, width: 1, height: 1, png }] };
  }, convert() { assert.fail('Direct slide painting requested a layout PDF'); } };
  const { value } = await service(t, {}, { provider, workbookWorker: backend });
  const input = source(Buffer.from('source deck'));
  await assert.rejects(value.render({ source: input, format: 'pptx' }), { code: 'DOCUMENT_PAGE_REQUIRED' });
  const args = { source: input, format: 'pptx', page: 2 };
  const slide = await value.render(args);
  assert.equal(slide.renderer, 'dsh-office-kit-slide');
  assert.equal(slide.page, 2);
  assert.equal(slide.pageCount, 2);
  assert.equal(slide.sourceSlideHidden, true);
  assert.deepEqual(slide.image, png);
  assert.ok(slide.warnings.some(warning => warning.includes('example-font')));
  assert.equal((await value.render(args)).renderId, slide.renderId);
  assert.equal(paints, 1);
  pageCount = 1;
  provider.generation = 'host-drops-a-slide';
  await assert.rejects(value.render(args), { code: 'DOCUMENT_PAGE_MAPPING_UNAVAILABLE' });
  assert.equal(paints, 2);
});

test('a truncated source-slide map stays unverified even when the provider page count matches the recorded prefix', async t => {
  const inspection = { pageCount: 2, slideCount: 2, liveSlideCount: 5, truncatedSlideCount: 3, pageMapping: 'truncated', warnings: [] };
  const { value } = await service(t, {}, { officePdf: { convert: async () => ({ pdf: Buffer.from('%PDF-fixture'), generation: 'g', cacheKey: 'k', missingFonts: [], inspection }) } });
  await assert.rejects(value.render({ source: source(Buffer.from('slides')), format: 'pptx', page: 1 }),
    { code: 'DOCUMENT_PAGE_MAPPING_UNAVAILABLE', stage: 'export-pdf', reason: 'page-mapping-truncated' });
  await assert.rejects(value.render({ source: source(Buffer.from('slides')), format: 'ppt', page: 1 }),
    { code: 'DOCUMENT_PAGE_MAPPING_UNAVAILABLE', reason: 'page-mapping-truncated' });
});

test('Office layout passes original OLE and external content to the engine without safety opt-in', async t => {
  const original = Buffer.from('OOXML with saved OLE preview and external relationship');
  let engineCalls = 0;
  const backend = worker(), request = backend.request.bind(backend);
  backend.request = async (op, data) => {
    assert.notEqual(op, 'prepare_office');
    if (op === 'inspect') return { format: data.format, warnings: ['Source metadata diagnostic.'] };
    return request(op, data);
  };
  const provider = { generation: 'original-provider', async convert(request) {
    engineCalls++;
    const read = await request.source.read(new AbortController().signal, 1024);
    assert.deepEqual(read.bytes, original);
    return { pdf: Buffer.from('%PDF-original'), missingFonts: [], generation: 'original-provider', cacheKey: 'original-key' };
  } };
  const { value } = await service(t, {}, { worker: backend, workbookWorker: backend, provider });
  const rendered = await value.render({ source: source(original), format: 'docx', page: 1 });
  assert.equal(engineCalls, 1);
  assert.equal(rendered.officePreparation, undefined);
  assert.ok(rendered.warnings.includes('Source metadata diagnostic.'));
  assert.deepEqual(await readdir(join(value.root, 'jobs')), []);
});

test('Office input inspection retains actual format errors', async t => {
  const backend = worker();
  backend.request = async () => { throw Object.assign(new Error('Invalid container signature'), { code: 'DOCUMENT_TYPE_MISMATCH' }); };
  const { value } = await service(t, {}, { worker: backend, workbookWorker: backend });
  await assert.rejects(value.inspectOfficeBytes(Buffer.from('original'), 'docx'), { code: 'DOCUMENT_TYPE_MISMATCH' });
});
