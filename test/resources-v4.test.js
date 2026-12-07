import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, writeFile, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { windowCandidate } from '../dist/resource-window.js';
import { DocumentService } from '../dist/document-service.js';
import { parseResourceUri, hash, jsonBytes, journalDigest } from '../dist/resource-registry.js';
import { nativePdfHealth, writePdfNativeFixture } from './pdf-native-fixture.js';
import { extractionAccounting, extractionAlert } from '../dist/reading-semantics.js';
import { keepDecodedStructure, takeDecodedStructure } from '../dist/decoded-structure.js';
import { noteText, resultNotes } from '../dist/presentation/notes.js';
import { selectedSlideFixture } from './pptx-structured-fixture.js';

test('symbol audit routes resolve and structured accounting controls header quality', async t=>{
  const {service}=await setup(t);
  const state={mount:'r_0123456789abcdef01234567',alias:'sample.pptx',source:{sourcePath:'sample.pptx'},format:'pptx',recipe:{selection:null},resources:{},journal:{alerts:[]}};
  const uri=service.resources.registry.uri(state.mount,'compatibility-audit.json');
  assert.equal(parseResourceUri(uri).route,'compatibility-audit.json');
  const messages=[extractionAlert('SYMBOL_PUA_UNMAPPED: {"slide":2,"message":"Unmapped font symbol","codePoints":["U+F077"],"severity":"warning"}')];
  const accounting = extractionAccounting(messages, 1, 'source slide 2', uri, uri);
  const resource = { type: 'text', lines: ['[U+F077]'], alerts: messages, references: [], sourceAccounting: accounting };
  const window = windowCandidate(service.resources, state, 'reading.txt', resource, 1, 10, 1);
  assert.deepEqual(window.alerts, messages);
  assert.deepEqual(window.alerts[0].unit,{kind:'slide',index:2});
  assert.equal(window.alerts[0].impact,'degraded');
  assert.deepEqual(window.facts, { quality: 'known-loss', visualOnlyObjectCount: 1 });
  assert.equal(accounting.readingImpact.degraded, 1);
  assert.equal(accounting.readingImpact['deferred-visual'], 1);
  assert.equal(extractionAccounting([{code:'KNOWN_LOSS',message:'Partial source',severity:'warning'}],0,'document',uri,uri).semanticQuality,'known-loss');
});

function source(text = '%PDF-test source', world = 'test-world') {
  const bytes = Buffer.from(text);
  return { path: 'source.pdf', identity: 'opaque-source', version: text, world, scope: 'session-1',
    stat: async () => ({ version: text, size: bytes.length, kind: 'file' }), open: async function* () { yield bytes; } };
}
function backend({ failPage, delay = 0 } = {}) {
  return { pages: [], images: [],
    async request(op, data) {
      if (op === 'health') return { ...nativePdfHealth(data.config), renderFingerprint: 'raster-v4' };
      if (op === 'pdf_text_document' || op === 'pdf_text_page') {
        if (!data.page && data.config.maxDocumentPages < 3) throw Object.assign(new Error('Whole PDF exceeds page budget'), { code: 'DOCUMENT_TOO_LARGE', stage: 'pdf-text' });
        const pages = data.page ? [data.page] : [1, 2, 3];
        this.pages.push(...pages);
        if (delay) await new Promise(done => setTimeout(done, delay));
        if (pages.includes(failPage)) throw Object.assign(new Error('Selected page failed'), { code: 'DOCUMENT_TIMEOUT', stage: 'pdf-text', details: { failedPage: failPage } });
        return writePdfNativeFixture(data, { texts: [1, 2, 3].map(page => `Source page ${page} body\nA second line\n`) });
      }
      if (op === 'inspect') return { pageCount: 3, warnings: [] };
      if (op === 'render_pages') {
        const pageCount = 3;
        const selected = data.pages === 'all' ? [1, 2, 3] : [...data.pages];
        const png = Buffer.alloc(24); Buffer.from('89504e470d0a1a0a', 'hex').copy(png); png.write('IHDR', 12); png.writeUInt32BE(20, 16); png.writeUInt32BE(10, 20);
        const sourceSha256 = hash(await readFile(data.source));
        const renderedPages = [];
        for (const page of selected) {
          this.images.push(page);
          const artifact = `page-${page}.png`;
          await writeFile(join(data.outputDir, artifact), png);
          renderedPages.push({ page, width: 20, height: 10, dpi: data.config.renderDpi, artifact, warnings: [] });
        }
        return { sourceSha256, pageCount, dpi: data.config.renderDpi, renderer: 'fixture', renderFingerprint: 'raster-v4', warnings: [], renderedPages };
      }
      if (op === 'render_page') {
        this.images.push(data.page);
        const png = Buffer.alloc(24); Buffer.from('89504e470d0a1a0a', 'hex').copy(png); png.write('IHDR', 12); png.writeUInt32BE(20, 16); png.writeUInt32BE(10, 20);
        await writeFile(join(data.outputDir, 'page.png'), png);
        return { page: data.page, pageCount: 3, width: 20, height: 10, renderer: 'fixture', renderFingerprint: 'raster-v4', warnings: [], artifacts: { image: 'page.png' } };
      }
      assert.equal(op, 'parse'); assert.ok(data.page, 'v4 PDF read must never parse the full document');
      this.pages.push(data.page);
      if (delay) await new Promise(done => setTimeout(done, delay));
      if (data.page === failPage) throw Object.assign(new Error('Selected page failed'), { code: 'DOCUMENT_TIMEOUT', stage: 'parse' });
      const lines = [`[Page ${data.page}]`, `Source page ${data.page} body`, 'A second line'];
      await writeFile(join(data.outputDir, 'document.json'), JSON.stringify({ name: 'fixture', pages: { [data.page]: {} }, texts: [], pictures: [], tables: [] }));
      await writeFile(join(data.outputDir, 'view.txt'), lines.join('\n') + '\n');
      await writeFile(join(data.outputDir, 'index.json'), JSON.stringify({ totalLines: lines.length, blocks: [{ startLine: 1, endLine: 3, blockId: '#/texts/0', locations: [{ page: data.page }] }] }));
      return { format: 'pdf', page: data.page, processing: 'complete', pageCount: 3, locationKind: 'physical-page', coverage: {}, warnings: [], totalLines: lines.length,
        parserFingerprint: 'parser-v4', serializerVersion: 'test', artifacts: { document: 'document.json', view: 'view.txt', index: 'index.json' } };
    }, async dispose() {},
  };
}
async function setup(t, options) {
  const workspace = await mkdtemp(join(tmpdir(), 'docio-v4-'));
  const worker = backend(options), service = new DocumentService({}, { workspace, officeWorker: worker, pdfTextWorker: worker, rendererWorker: worker });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  return { workspace, worker, service, args: { source: source(), format: 'pdf', workspace } };
}

test('a structure decoded by validation is handed to one projection; every other reader decodes its own', () => {
  const bytes = Buffer.from('{"sheets":[{"name":"Data","cells":[]}]}');
  const structure = JSON.parse(bytes.toString('utf8'));
  keepDecodedStructure(bytes, structure);
  assert.equal(takeDecodedStructure(bytes), structure);
  structure.sheets[0].annotated = true;
  const again = takeDecodedStructure(bytes);
  assert.notEqual(again, structure);
  assert.deepEqual(again, { sheets: [{ name: 'Data', cells: [] }] });
  keepDecodedStructure(bytes, structure);
  assert.notEqual(takeDecodedStructure(Buffer.from(bytes)), structure);
});

test('journal digest is incremental and byte-compatible with the legacy JSON digest', () => {
  for (const lines of [[], ['first'], ['first', '', '中文 "quoted"'], Array.from({ length: 1000 }, (_, index) => `line ${index} ${'x'.repeat(index % 40)}`)]) {
    assert.equal(journalDigest(lines), hash(jsonBytes(lines)));
  }
});

test('a serialization RangeError becomes a staged DOCUMENT_TOO_LARGE instead of a storage error', () => {
  assert.throws(() => jsonBytes({ toJSON() { throw new RangeError('Invalid string length'); } }), error => {
    assert.equal(error.code, 'DOCUMENT_TOO_LARGE');
    assert.equal(error.stage, 'register');
    assert.equal(error.reason, 'serialization-failed');
    assert.equal(error.cause?.name, 'RangeError');
    return true;
  });
});

test('docio URI syntax is validated before normalization and routes are allowlisted', () => {
  assert.deepEqual(parseResourceUri('docio://r_0123456789abcdef01234567/pages/17/reading.txt'), { mount: 'r_0123456789abcdef01234567', route: 'pages/17/reading.txt' });
  for (const uri of ['docio://r_0123456789abcdef01234567/../reading.txt', 'docio://r_0123456789abcdef01234567/pages//1/reading.txt', 'docio://r_0123456789abcdef01234567/%72eading.txt', 'docio://r_0123456789abcdef01234567/reading.txt#x', 'docio://r_0123456789abcdef01234567/source.bin', 'DOCIO://r_0123456789abcdef01234567/reading.txt']) assert.throws(() => parseResourceUri(uri), { code: 'DOCUMENT_INVALID_URI' });
});

test('portable markup encodes raw text once and old reading encodings require a fresh representation', async t => {
  const { service, args, workspace } = await setup(t);
  const first = await service.readResource(args);
  const raw = 'School & Applied; literal &amp; &lt; &#91; &amp;amp; </content>';
  const resource = { lines: [raw], references: [] };
  for (const format of ['html', 'markdown']) {
    const markup = await service.resources.portable({}, resource, format);
    assert.ok(markup.includes('School &amp; Applied; literal &amp;amp; &amp;lt; &amp;#91; &amp;amp;amp; &lt;/content&gt;'));
    assert.ok(!markup.includes('</content>'));
  }
  const quoted = 'Use `"hello"`\n```json\n{"value":"literal quotes"}\n```';
  assert.equal(await service.resources.portable({}, { lines: quoted.split('\n'), references: [] }, 'markdown'), quoted + '\n');
  const registered = await service.resources.registry.load(first.source.mount);
  const currentKey = registered.key;
  const state = await service.resources.registry.locked(registered.mount, state => {
    state.recipe.version = 'reading-v4.0.1-raw-text';
    state.key = hash(jsonBytes({ source: state.source, recipe: state.recipe }));
    return state;
  });
  assert.equal(service.resources.registry.root, join(workspace, '.agents', 'docio', 'resources-v7'));
  await rm(join(service.resources.registry.root, `key-${currentKey}.json`));
  await writeFile(join(service.resources.registry.root, `key-${state.key}.json`), JSON.stringify({ mount: state.mount }));
  await assert.rejects(service.readResource({ ...args, resourceUri: first.resourceUri }), { code: 'DOCUMENT_RESOURCE_RECIPE_CHANGED' });
  const fresh = await service.readResource({ ...args, resourceUri: service.resources.registry.uri(state.mount, first.route) });
  assert.equal(fresh.source.mount, first.source.mount);
  assert.equal(fresh.source.version, first.source.version + 1);
});

test('first PDF window completes every page and subsequent windows read fixed lines', async t => {
  const { service, worker, args } = await setup(t);
  const first = await service.readResource({ ...args, limit: 2 });
  assert.equal(first.totalLines, 9);
  assert.deepEqual(first.lines.map(line => line.number), [1, 2]);
  assert.deepEqual(worker.pages, [1, 2, 3]);
  const warm = await service.readResource({ ...args, resourceUri: first.resourceUri, offset: 3 });
  assert.deepEqual(worker.pages, [1, 2, 3]);
  assert.equal(warm.totalLines, 9);
  assert.equal(warm.lines.at(-1).number, warm.totalLines);
  const again = await service.readResource({ ...args, resourceUri: first.resourceUri, limit: 2 });
  assert.deepEqual(first.lines, again.lines);
  const eof = await service.readResource({ ...args, resourceUri: first.resourceUri, offset: warm.totalLines + 1 });
  assert.deepEqual(eof.lines, []); assert.equal(eof.totalLines, warm.totalLines);
});

test('a native image shares the current revision after the text parser identity changes', async t => {
  const { workspace } = await setup(t);
  let imageHealthChecks = 0;
  const worker = fingerprint => ({ async request(op) {
    assert.equal(op, 'health');
    if (fingerprint === 'image-only') imageHealthChecks++;
    return { parseFingerprint: fingerprint };
  }, async dispose() {} });
  const services = ['parser-a', 'parser-b', 'image-only'].map(fingerprint =>
    new DocumentService({}, { workspace, officeWorker: worker(fingerprint) }));
  t.after(() => Promise.all(services.map(service => service.close())));
  const input = { source: { ...source('mock slideshow'), path: 'deck.pptx' }, format: 'pptx' };
  const first = await services[0].resources.bind(input);
  const current = await services[1].resources.bind(input);
  const image = await services[2].resources.bind({ ...input, intent: 'image' });
  assert.equal(first.state.alias, current.state.alias);
  assert.notEqual(first.state.key, current.state.key);
  assert.equal(image.state.mount, current.state.mount);
  assert.equal(imageHealthChecks, 0);
  const reading = await services[2].resources.registry.load(current.state.alias);
  assert.equal(reading.recipe.backend, 'parser-b');
});

test('PDF filenames and page evidence stay semantic, distinct, and resolvable after restart', async t => {
  const { service, args, workspace } = await setup(t);
  args.source.path = '资料/分析 结果%23.pdf';
  const first = await service.readResource({ ...args, page: 1 });
  assert.equal(first.resourceUri, 'docio://分析%20结果%2523.pdf/versions/1/pages/1/reading.txt');
  const second = await service.readResource({ ...args, page: 2 });
  const all = [...first.references, ...second.references].filter(reference => reference.status === 'available');
  assert.ok(all.some(reference => reference.uri.endsWith('/pages/1/source-map.json')));
  assert.ok(all.some(reference => reference.uri.endsWith('/pages/2/data.json')));
  assert.ok(all.some(reference => reference.uri.endsWith('/pages/1/image.png')));
  assert.ok(all.every(reference => reference.uri.startsWith('docio://分析%20结果%2523.pdf/')));
  const state = await service.resources.registry.load(first.source.mount);
  await assert.rejects(service.resolveResource({ uri: `docio://${state.mount}/reading.txt` }), { code: 'DOCUMENT_INVALID_URI' });
  await service.close();
  const restarted = new DocumentService({}, { workspace, officeWorker: backend(), pdfTextWorker: backend(), rendererWorker: backend() });
  t.after(() => restarted.close());
  for (const reference of all) {
    const resolved = await restarted.resolveResource({ uri: reference.uri });
    assert.equal(resolved.sourceIdentity, args.source.identity);
    if (reference.kind === 'image') {
      const rendered = await restarted.renderResource({ ...args, resourceUri: reference.uri });
      assert.equal(rendered.resourceUri, reference.uri);
    } else {
      const read = await restarted.readResource({ ...args, resourceUri: reference.uri });
      assert.equal(read.resourceUri, reference.uri);
      assert.ok(read.lines.length);
    }
  }
});

test('a cached worksheet selection uses the current range image setting for reads and PNG exports', async t => {
  const { workspace, args, worker } = await setup(t);
  const input = { ...args, source: { ...source('mock worksheet bytes'), path: 'book.xlsx' }, format: 'xlsx' };
  const selection = { sheet: 'Budget', range: 'A1:B2' };
  const enabled = new DocumentService({ enableWorksheetRangeImages: true }, { workspace, officeWorker: worker });
  const disabled = new DocumentService({ enableWorksheetRangeImages: false }, { workspace, officeWorker: worker });
  t.after(() => Promise.all([enabled.close(), disabled.close()]));
  enabled.render = async () => ({
    image: Buffer.from('range pixels'), width: 20, height: 10, selection, pageKind: 'worksheet-range',
    renderFingerprint: 'range-renderer', generation: 1,
  });
  const { resourceUri } = await enabled.renderResource({ ...input, selection });
  const expected = { code: 'DOCUMENT_BACKEND_UNAVAILABLE', reason: 'worksheet-render-unavailable' };
  await assert.rejects(disabled.renderResource({ ...input, resourceUri }), expected);
  await assert.rejects(disabled.exportResource({ ...input, resourceUri, exportFormat: 'png' }), expected);
});

test('worksheet and source slide visibility notes survive direct reads, image leaf replay and PNG export', async t => {
  const { service } = await setup(t);
  const selection = { sheet: 'Budget', range: 'B2:D5' };
  const baseImage = { image: Buffer.from('pixels'), width: 20, height: 10, renderFingerprint: 'renderer', generation: 1 };
  service.render = async args => args.format === 'pptx'
    ? { ...baseImage, page: 2, pageCount: 3, pageKind: 'slide', sourceSlideHidden: true }
    : { ...baseImage, selection, pageKind: 'worksheet-range', worksheetVisibility: 'veryHidden', sourceWorksheetOrder: 2,
      worksheetRenderPreparation: { schema: 'worksheet-range-reveal-1', hiddenSheetRevealed: true, revealedRowRecords: 2, revealedColumnSpans: 1,
        defaultRowsHidden: false, defaultColumnsHidden: false, worksheetFilterRemoved: false } };
  for (const [format, selector, code, message] of [
    ['xlsx', { selection }, 'WORKSHEET_HIDDEN_CONTENT', /very hidden.*2 hidden rows and 1 hidden column span/],
    ['pptx', { page: 2 }, 'SOURCE_SLIDE_HIDDEN', /Slide 2 is hidden in the source presentation/],
  ]) {
    const path = `sample.${format}`;
    const args = { workspace: service.workspace, source: { ...source('mocked ' + path), identity: path, path }, format };
    const result = await service.renderResource({ ...args, ...selector });
    const replay = await service.renderResource({ ...args, resourceUri: result.resourceUri });
    const exported = await service.exportResource({ ...args, resourceUri: result.resourceUri, exportFormat: 'png' });
    for (const output of [result, replay, exported]) {
      const [note] = resultNotes(output.alerts, format);
      assert.equal(note?.code, code);
      assert.match(noteText(note), message);
    }
  }
});

test('semantic render routes preserve each published generation and reuse identical evidence', async t => {
  const { service, args } = await setup(t);
  let generation = 1, pixels = 1;
  service.render = async ({ page }) => ({ image: Buffer.from(`pixels-${pixels}`), page, pageCount: 3, width: 20, height: 10, renderFingerprint: 'renderer', generation });
  const first = await service.renderResource({ ...args, page: 1 });
  assert.equal(first.resourceUri, 'docio://source.pdf/versions/1/pages/1/image.png');
  const reading = await service.readResource({ ...args, page: 1, limit: 1 });
  assert.equal(reading.root, 'docio://source.pdf/versions/1/');
  assert.ok(reading.references.some(reference => reference.uri === first.resourceUri));
  assert.equal((await service.resolveResource({ uri: first.resourceUri })).resourceType, 'image');
  generation++; pixels++;
  const second = await service.renderResource({ ...args, page: 1 });
  assert.match(second.resourceUri, /\/pages\/1\/renders\/2\/image\.png$/);
  assert.equal((await service.renderResource({ ...args, page: 1 })).resourceUri, second.resourceUri);
  assert.deepEqual((await service.renderResource({ ...args, resourceUri: first.resourceUri })).image, Buffer.from('pixels-1'));
  assert.deepEqual((await service.renderResource({ ...args, resourceUri: second.resourceUri })).image, Buffer.from('pixels-2'));
  generation++;
  const third = await service.renderResource({ ...args, page: 1 });
  assert.match(third.resourceUri, /\/pages\/1\/renders\/3\/image\.png$/);
  assert.deepEqual(third.image, second.image);
  assert.equal((await service.readResource({ ...args, resourceUri: reading.resourceUri })).source.version, reading.source.version);
});

test('the first native PDF image fills the page recipe published by a text read', async t => {
  const { service, args, worker } = await setup(t);
  const reading = await service.readResource({ ...args, page: 2 });
  const uri = reading.root + 'pages/2/image.png';
  const rendered = await service.renderResource({ ...args, page: 2 });
  assert.equal(rendered.resourceUri, uri);
  assert.deepEqual((await service.renderResource({ ...args, resourceUri: uri })).image, rendered.image);
  assert.deepEqual(worker.images, [2]);
});

test('presentation pictures use their slide and object positions even when their bytes are identical', async t => {
  const { service } = await setup(t);
  const raw = { pictures: [{ prov: [{ page_no: 1 }] }, { prov: [{ page_no: 2 }] }], tables: [] };
  const parsed = { metadata: { warnings: [] }, artifacts: {
    'document.json': Buffer.from(JSON.stringify(raw)), 'view.txt': Buffer.from('[Figure #/pictures/0]\n[Figure #/pictures/1]\n'),
    'line-index.json': Buffer.from(JSON.stringify({ blocks: [1, 2].map((page, index) => ({ blockId: `#/pictures/${index}`, label: 'picture', startLine: page, endLine: page, locations: [{ page }] })) })),
  } };
  const projection = service.resources.project({ format: 'pptx', mount: '演示.pptx', source: {}, recipe: {} }, parsed,
    [0, 1].map(pictureIndex => ({ pictureIndex, evidenceKind: 'embedded-asset', imageHash: 'a'.repeat(64), artifact: 'private.png', mimeType: 'image/png', width: 1, height: 1 })));
  assert.deepEqual(projection.view.references.filter(reference => reference.kind === 'image').map(reference => reference.uri),
    ['docio://演示.pptx/slides/1/figures/1/image.png', 'docio://演示.pptx/slides/2/figures/2/image.png']);
  for (const [route] of projection.resources) assert.doesNotMatch(route, /(?:a_|g_|m_)[0-9a-f]|[0-9a-f]{16}/);
  assert.deepEqual(projection.view.lines, [
    '[figure slides/1/figures/1/image.png]', '[figure slides/2/figures/2/image.png]',
  ]);
});

test('slide resources and portable exports follow the relative markers without rewriting literal text', async t => {
  const { workspace } = await setup(t);
  const pictureRoute = 'slides/1/figures/1/image.png';
  const unavailableRoute = 'slides/1/figures/2/meta.json';
  const tableRoute = 'slides/1/tables/1/grid.txt';
  const pictureUri = `docio://deck.pptx/${pictureRoute}`;
  const literal = `A literal reference is ${pictureUri}`;
  const raw = {
    pages: { 1: {}, 2: {} },
    texts: [{ self_ref: '#/texts/0', text: literal, prov: [{ page_no: 1 }] }],
    pictures: [0, 1].map(index => ({ self_ref: `#/pictures/${index}`, prov: [{ page_no: 1 }] })),
    tables: [{ self_ref: '#/tables/0', prov: [{ page_no: 1 }], data: {
      num_rows: 1, num_cols: 2, table_cells: [
        { start_row_offset_idx: 0, start_col_offset_idx: 0, row_span: 1, col_span: 2, text: 'A merged cell' },
      ],
    } }],
  };
  const lines = [
    '[Slide 1]', literal, '[Figure #/pictures/0]', '[Figure #/pictures/1]', '[Table #/tables/0]',
    '[Slide 2]', '[no extracted text; view="image" page=2]',
  ];
  const ids = ['slide:1:marker', '#/texts/0', '#/pictures/0', '#/pictures/1', '#/tables/0', 'slide:2:marker', 'slide:2:no-extracted-text'];
  const blocks = ids.map((blockId, index) => ({
    blockId, startLine: index + 1, endLine: index + 1, locations: [{ page: index < 5 ? 1 : 2 }],
    ...(blockId.startsWith('#/pictures/') ? { label: 'picture' } : blockId.startsWith('#/tables/') ? { label: 'table' } : {}),
    ...(blockId.startsWith('slide:') ? { generated: true } : {}),
  }));
  const worker = structuredBackend(raw, 'pptx', lines, blocks);
  const request = worker.request.bind(worker);
  const picture = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC', 'base64');
  let parses = 0;
  worker.request = async (op, args) => {
    const result = await request(op, args);
    if (op !== 'parse' || args.page === 2) return result;
    parses++;
    const header = Buffer.alloc(4);
    header.writeUInt32LE(picture.length);
    await writeFile(join(args.outputDir, 'picture-assets.bin'), Buffer.concat([header, picture]));
    await writeFile(join(args.outputDir, 'picture-resources.json'), JSON.stringify([0, 1].map(pictureIndex => ({
      pictureIndex, evidenceKind: 'embedded-asset', artifact: `picture-0000${pictureIndex}.png`, mimeType: 'image/png', width: 1, height: 1,
    }))));
    return { ...result, artifacts: { ...result.artifacts, pictures: 'picture-resources.json' } };
  };
  const service = new DocumentService({}, { workspace, officeWorker: worker });
  t.after(() => service.close());
  const args = { workspace, source: { ...source('presentation'), path: 'deck.pptx' }, format: 'pptx' };
  const derived = await service.derive('parse', args);
  const cached = await service.derive('parse', args);
  assert.equal(parses, 1);
  assert.deepEqual(cached, derived);
  assert.ok(cached.artifacts['picture-00000.png']);
  assert.equal(cached.artifacts['picture-00001.png'], undefined);
  const read = await service.readResource(args);
  assert.equal(read.root, 'docio://deck.pptx/versions/1/');
  assert.deepEqual(read.lines.filter(line => line.text.startsWith('[figure')).map(line => line.text), [
    `[figure ${pictureRoute}]`, '[figure: not extracted; view="image" page=1]',
  ]);
  assert.ok(read.lines.some(line => line.text.startsWith(`[table ${tableRoute}; 1x2`)));
  assert.ok(!read.lines.some(line => /^\[(?:Figure .* provenance|Table data|Reading source map|Extracted structure)\]/.test(line.text)));

  const slideUri = read.root + 'slides/2/reading.txt';
  assert.equal((await service.resolveResource({ uri: slideUri })).route, 'slides/2/reading.txt');
  const selected = await service.readResource({ ...args, resourceUri: slideUri });
  assert.deepEqual(selected.lines.map(line => line.text), lines.slice(-2));
  assert.deepEqual(selected.lines, (await service.readResource({ ...args, page: 2 })).lines);
  const figure = await service.renderResource({ ...args, resourceUri: read.root + pictureRoute });
  assert.deepEqual(figure.image, picture);
  const unavailable = read.references.find(ref => ref.label === 'Figure 2');
  assert.equal(unavailable.reason, 'picture-artifact-unavailable');
  const metadata = await service.exportResource({ ...args, resourceUri: read.root + unavailableRoute, exportFormat: 'json' });
  assert.equal(JSON.parse(metadata.mainFiles[0].data).limitation, unavailable.reason);
  const picked = await service.exportResource({ ...args, resourceUri: read.root + 'slides/1/reading.txt', exportFormat: 'text' });
  assert.match(picked.mainFiles[0].data.toString(), /A merged cell/);
  const grid = await service.readResource({ ...args, resourceUri: read.root + tableRoute });
  assert.ok(grid.lines.some(line => line.text.includes('A merged cell')));

  for (const exportFormat of ['text', 'markdown', 'html']) {
    const exported = await service.exportResource({ ...args, exportFormat, include_assets: true, includeEvidence: true });
    assert.deepEqual(exported.assetFiles.find(file => file.name === 'image-001.png').data, picture);
    assert.equal(exported.coverage.assets, 'partial');
    assert.ok(exported.evidenceFiles.some(file => file.name === `tables/${tableRoute}`));
    assert.ok(exported.evidenceFiles.some(file => file.name === `tables/${tableRoute.replace('grid.txt', 'data.json')}`));
    const body = exported.mainFiles.find(file => file.name === exported.main).data.toString();
    assert.ok(body.includes(literal), 'source text with a literal URI remains unchanged');
    if (exportFormat === 'text') {
      assert.ok(body.includes(pictureRoute));
      assert.ok(body.includes(tableRoute));
    } else {
      assert.ok(body.includes('assets/image-001.png'));
      assert.equal(body.split('A merged cell').length - 1, 1, 'one full table replaces the preview');
    }
  }
});

test('a source beyond the whole-document page budget fails atomically, while explicit pages stay readable', async t => {
  const workspace = await mkdtemp(join(tmpdir(), 'docio-v4-partial-'));
  const worker = backend();
  worker.request = async function (op, data) {
    if (op === 'inspect') return { pageCount: 2, warnings: [] };
    const result = await backend().request.call(this, op, data);
    return op === 'parse' ? { ...result, pageCount: 2 } : result;
  };
  const service = new DocumentService({ maxDocumentPages: 1 }, { workspace, officeWorker: worker, pdfTextWorker: worker, rendererWorker: worker });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  const args = { source: source(), format: 'pdf', workspace };
  await assert.rejects(service.readResource({ ...args, limit: 1 }), { code: 'DOCUMENT_TOO_LARGE' });
  const pending = (await service.resources.bind(args)).state;
  assert.deepEqual(pending.journal.lines, []); assert.equal(pending.journal.sealed, false);
  const second = await service.readResource({ ...args, page: 2 });
  assert.equal(second.lines[0].text, '[page 2]');
  assert.equal(second.totalLines, second.lines.length);
});

test('published URI survives service restart, validates bytes/identity, and refuses remote offsets without eager work', async t => {
  const { service, worker, args, workspace } = await setup(t);
  const first = await service.readResource(args);
  await assert.rejects(service.readResource({ ...args, resourceUri: first.resourceUri, offset: 10000 }), { code: 'DOCUMENT_OFFSET_OUT_OF_RANGE' });
  assert.deepEqual(worker.pages, [1, 2, 3]);
  await service.close();
  const otherWorker = backend();
  const restored = new DocumentService({}, { workspace, officeWorker: otherWorker, pdfTextWorker: otherWorker }); t.after(() => restored.close());
  const replay = await restored.readResource({ ...args, resourceUri: first.resourceUri });
  assert.deepEqual(replay.lines, first.lines); assert.deepEqual(otherWorker.pages, []);
  const changed = { ...args, source: source('%PDF-changed') };
  const archived = await restored.readResource({ ...changed, resourceUri: first.resourceUri });
  assert.equal(archived.resourceUri, first.resourceUri);
  assert.deepEqual(archived.lines, first.lines);
  const refreshed = await restored.readResource({ ...changed, resourceUri: restored.resources.registry.uri(first.source.mount, first.route) });
  assert.equal(refreshed.source.mount, first.source.mount);
  assert.equal(refreshed.source.version, first.source.version + 1);
  await assert.rejects(restored.readResource({ ...args, source: source(undefined, 'other-world'), resourceUri: first.resourceUri }), { code: 'DOCUMENT_RESOURCE_ACCESS_DENIED' });
});

test('published leaves reject altered persistence, and a changed projection cannot append to an old journal', async t => {
  const { service, args, workspace } = await setup(t);
  const first = await service.readResource(args);
  const registered = await service.resources.registry.load(first.source.mount);
  const file = join(await service.resources.registry.directory(registered.mount), 'registry.json');
  const original = await readFile(file, 'utf8');
  await service.resources.registry.locked(registered.mount, state => {
    state.resources['pages/1/reading.txt'].lines[1] = 'changed after publication';
  });
  await assert.rejects(service.readResource({ ...args, resourceUri: `docio://${first.source.mount}/pages/1/reading.txt` }), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  await writeFile(file, original);
  await service.close();
  const changed = new DocumentService({ grid: { maxOutputColumns: 80 }, renderDpi: 200 }, { workspace, officeWorker: backend(), pdfTextWorker: backend() }); t.after(() => changed.close());
  assert.deepEqual((await changed.readResource({ ...args, resourceUri: first.resourceUri })).lines, first.lines);
  assert.equal((await changed.readResource(args)).resourceUri, first.resourceUri);
});

test('concurrent demand coalesces one page and selected page read does not fill earlier pages', async t => {
  const { service, worker, args } = await setup(t, { delay: 25 });
  const [a, b] = await Promise.all([service.readResource({ ...args, page: 3 }), service.readResource({ ...args, page: 3 })]);
  assert.equal(a.resourceUri, b.resourceUri); assert.deepEqual(worker.pages, [3]);
  assert.equal(a.totalLines, a.lines.length); assert.ok(a.lines.some(line => line.text.includes('Source page 3')));
  const root = await service.readResource(args); assert.deepEqual(worker.pages, [3, 1, 2, 3]); assert.equal(root.facts.unitTotal, 3);
});

test('whole-document failure never publishes a prefix; an explicit retry and image remain available', async t => {
  const { service, worker, args } = await setup(t, { failPage: 2 });
  await assert.rejects(service.readResource({ ...args, limit: 1 }), { code: 'DOCUMENT_TIMEOUT' });
  const pending = (await service.resources.bind(args)).state;
  assert.equal(pending.journal.sealed, false); assert.deepEqual(pending.journal.lines, []);
  await service.readResource({ ...args, page: 3 });
  await assert.rejects(service.readResource(args), { code: 'DOCUMENT_TIMEOUT' });
  assert.deepEqual(worker.pages, [1, 2, 3, 3, 1, 2, 3]);
  const image = await service.renderResource({ ...args, page: 2 });
  assert.deepEqual(worker.pages, [1, 2, 3, 3, 1, 2, 3]); assert.deepEqual(worker.images, [2]);
  const replay = await service.renderResource({ ...args, resourceUri: image.resourceUri });
  assert.deepEqual(replay.image, image.image); assert.deepEqual(worker.images, [2]);
});

test('a root byte cap cannot make an independently selected page inaccessible', async t => {
  const { worker, workspace, args } = await setup(t);
  const bounded = new DocumentService({ maxViewBytes: 45 }, { workspace, officeWorker: worker, pdfTextWorker: worker, rendererWorker: worker }); t.after(() => bounded.close());
  await assert.rejects(bounded.readResource(args));
  const second = await bounded.readResource({ ...args, page: 2 });
  assert.ok(second.lines.some(line => line.text.includes('Source page 2')));
  assert.equal((await bounded.resources.bind(args)).state.journal.sealed, false);
});

test('sheet context repeats the marker, first full row and only merges covering the first visible source row', async t => {
  const { service } = await setup(t);
  const state = { mount: 'r_0123456789abcdef01234567', format: 'xlsx', source: { sourcePath: 'book.xlsx' },
    resources: {}, journal: { alerts: [] } };
  const resource = {
    lines: ['before', '[Sheet 1/1 "Data" A1:C4]', 'C1="header"', 'A2:A4="merged" C2=2', 'C4=4', 'after'],
    references: [], alerts: [],
    workbookSheets: [{ index: 1, name: 'Data', startLine: 2, endLine: 5, header: { startLine: 3, endLine: 3 },
      rows: [{ startLine: 3, firstRow: 1, rowCount: 2, linesPerRow: 1 },
        { startLine: 5, firstRow: 4, rowCount: 1, linesPerRow: 1 }],
      merges: [{ firstRow: 2, lastRow: 4, token: 'A2:A4="merged"' }] }],
  };
  const atHeader = windowCandidate(service.resources, state, 'reading.txt', resource, 3, 2, 1);
  assert.deepEqual(atHeader.context.lines, [{ number: 2, text: resource.lines[1] }]);
  assert.equal(atHeader.context.merges, undefined);
  const atStart = windowCandidate(service.resources, state, 'reading.txt', resource, 2, 2, 1);
  assert.equal(atStart.context, undefined);
  const atEnd = windowCandidate(service.resources, state, 'reading.txt', resource, 5, 1, 1);
  assert.deepEqual(atEnd.context, {
    lines: [{ number: 2, text: resource.lines[1] }, { number: 3, text: resource.lines[2] }],
    merges: ['A2:A4="merged"'],
  });
});

function structuredBackend(raw, format, lines, blocks = []) {
  return { async request(op, data) {
    if (op === 'health') return { parseFingerprint: 'structured-test', workbookFingerprint: 'structured-test', renderFingerprint: 'raster-test' };
    assert.equal(op, 'parse');
    const page = format === 'pptx' ? data.page : undefined;
    const fixture = page === undefined ? { raw, lines, blocks } : selectedSlideFixture(raw, lines, blocks, page);
    await writeFile(join(data.outputDir, 'doc.json'), JSON.stringify(fixture.raw));
    await writeFile(join(data.outputDir, 'view.txt'), fixture.lines.length ? fixture.lines.join('\n') + '\n' : '');
    await writeFile(join(data.outputDir, 'index.json'), JSON.stringify({ totalLines: fixture.lines.length, blocks: fixture.blocks }));
    return { format, pageCount: ['docx', 'xlsx'].includes(format) ? null : 2, totalLines: fixture.lines.length,
      ...(page !== undefined && { page, pageKind: 'slide' }),
      selection: data.selection ?? {}, locationKind: format === 'xlsx' ? 'worksheet-cell' : 'structural', coverage: {}, warnings: [],
      parserFingerprint: 'structured-test', serializerVersion: 'test', artifacts: { document: 'doc.json', view: 'view.txt', index: 'index.json' } };
  }, async dispose() {} };
}

test('workbook root authorization hints follow the current alias and atomic registration', async t => {
  const { workspace, args } = await setup(t);
  const raw = { sheets: [{ name: 'Data', order: 1, expanded: true, cells: [{ address: 'A1', kind: 'string', value: 'cell' }], merges: [] }] };
  const service = new DocumentService({}, { workspace, workbookWorker: structuredBackend(raw, 'xlsx', []) });
  const other = new DocumentService({}, { workspace });
  t.after(() => Promise.all([service.close(), other.close()]));
  const input = source('workbook');
  const read = await service.readResource({ ...args, source: input, format: 'xlsx' });
  const alias = parseResourceUri(read.resourceUri).mount;
  const registry = service.resources.registry;
  const header = await registry.workbookRootSource(alias);
  assert.equal(header.sourceIdentity, input.identity);
  const state = await other.resources.registry.load(alias);
  await other.resources.registry.locked(state.mount, current => { current.inspection = { pageCount: null, warnings: ['updated'] }; });
  assert.equal(await registry.workbookRootSource(alias), undefined);
  const refreshed = await service.resolveResource({ uri: read.resourceUri });
  assert.equal(refreshed.sourceHash, header.sourceHash);
  assert.deepEqual(await registry.workbookRootSource(alias), header);
});

test('long worksheet JSON remains complete on export and portable HTML/Markdown include the full value', async t => {
  const { workspace, args } = await setup(t);
  const full = 'start-' + '长'.repeat(5000) + '-end';
  const raw = { schema: 'Workbook', dateSystem: '1900', sheets: [{ name: 'Data', order: 1, state: 'visible', expanded: true, selectedRange: 'A1:A1', cells: [{ address: 'A1', kind: 'string', value: full }], merges: [] }] };
  const service = new DocumentService({}, { workspace, workbookWorker: structuredBackend(raw, 'xlsx', ['placeholder']) }); t.after(() => service.close());
  const input = { ...args, source: source('mock worksheet bytes'), format: 'xlsx', selection: { sheet: 'Data', range: 'A1' } };
  const read = await service.readResource(input);
  assert.equal(read.route, 'sheets/s1/ranges/A1-A1/reading.txt');
  assert.equal(read.part.range, 'A1');
  const plain = { ...input, selection: undefined };
  const continuation = await service.readResource({ ...plain, resourceUri: read.resourceUri, offset: 2, limit: 1 });
  assert.equal(continuation.lines[0].text, read.lines[1].text);
  const whole = await service.readResource(plain);
  assert.equal(whole.root, read.root);
  assert.equal(whole.route, 'reading.txt');
  assert.notEqual(whole.resourceUri, read.resourceUri);
  const cell = service.resources.registry.uri(read.source.mount, 'sheets/s1/cells/A1.json');
  const selected = { ...input, selection: undefined, resourceUri: cell };
  const first = await service.readResource({ ...selected, limit: 1 });
  const reopened = new DocumentService({ readMaxLineLength: 200 }, {
    workspace, workbookWorker: structuredBackend(raw, 'xlsx', ['placeholder']),
  });
  t.after(() => reopened.close());
  const second = await reopened.readResource({ ...selected, resourceUri: first.resourceUri, offset: 2, limit: 1 });
  assert.equal(first.totalLines, second.totalLines);
  assert.equal(first.resourceUri, second.resourceUri);
  assert.equal(second.lines[0].number, 2);
  const json = await service.exportResource({ ...input, selection: undefined, resourceUri: cell, exportFormat: 'json' });
  assert.equal(JSON.parse(json.mainFiles[0].data).value, full);
  for (const exportFormat of ['html', 'markdown']) {
    const exported = await service.exportResource({ ...input, exportFormat, include_assets: false });
    const body = exported.mainFiles[0].data.toString();
    assert.ok(body.includes(full));
    assert.match(body, exportFormat === 'html' ? /<table>/ : /\| --- \|/);
  }
  const insideSheet = await service.readResource({ ...input, offset: 2, limit: 1 });
  assert.ok(insideSheet.context.lines.length);
  assert.ok(insideSheet.context.lines.every(line => line.number < insideSheet.offset));
});

test('a selected slide JSON/portable export cannot include another slide table', async t => {
  const { workspace, args } = await setup(t);
  const table = { self_ref: '#/tables/0', prov: [{ page_no: 1 }], data: { num_rows: 1, num_cols: 2, table_cells: [{ start_row_offset_idx: 0, start_col_offset_idx: 0, row_span: 1, col_span: 2, text: 'ONLY_SLIDE_ONE' }] } };
  const simpleTable = { self_ref: '#/tables/1', prov: [{ page_no: 1 }], data: { num_rows: 1, num_cols: 2, table_cells: [
    { start_row_offset_idx: 0, start_col_offset_idx: 0, row_span: 1, col_span: 1, text: 'ONLY_SIMPLE_TABLE' },
    { start_row_offset_idx: 0, start_col_offset_idx: 1, row_span: 1, col_span: 1, text: 'Second column' },
  ] } };
  const raw = { pages: { 1: {}, 2: {} }, tables: [table, simpleTable],
    texts: [{ self_ref: '#/texts/0', text: 'SECOND_SLIDE', prov: [{ page_no: 2 }] }], pictures: [] };
  const lines = [
    '[Slide 1]', '[Table #/tables/0]', '(r=1,c=1) ONLY_SLIDE_ONE', '[Table #/tables/1]', '[Slide 2]', 'SECOND_SLIDE',
  ];
  const blocks = [
    { startLine: 1, endLine: 1, blockId: 'slide:1:marker', locations: [{ page: 1 }] },
    { startLine: 2, endLine: 3, blockId: '#/tables/0', label: 'table', locations: [{ page: 1 }] },
    { startLine: 4, endLine: 4, blockId: '#/tables/1', label: 'table', locations: [{ page: 1 }] },
    { startLine: 5, endLine: 6, blockId: '#/texts/0', locations: [{ page: 2 }] },
  ];
  const service = new DocumentService({}, { workspace, officeWorker: structuredBackend(raw, 'pptx', lines, blocks) }); t.after(() => service.close());
  const input = { ...args, source: source('mock presentation bytes'), format: 'pptx' };
  const selected = await service.readResource({ ...input, page: 2 });
  for (const exportFormat of ['text', 'json', 'markdown', 'html']) {
    const output = await service.exportResource({ ...input, resourceUri: selected.resourceUri, exportFormat });
    const main = output.mainFiles[0].data.toString();
    assert.doesNotMatch(main, /ONLY_SLIDE_ONE|ONLY_SIMPLE_TABLE/);
    assert.match(main, /SECOND_SLIDE/);
  }
  const whole = await service.readResource(input);
  const tableRef = whole.references.find(r => r.kind === 'grid');
  assert.ok(whole.lines.some(line => line.text === '[table 1x2]'));
  const evidence = whole.references.find(reference => reference.role === 'evidence');
  assert.ok(evidence.uri.endsWith('/slides/1/tables/2/grid.txt'));
  const html = await service.exportResource({ ...input, resourceUri: tableRef.uri, exportFormat: 'html' });
  assert.match(html.mainFiles[0].data.toString(), /colspan="2"/);
});

test('PPTX source furniture evidence survives the reading source-map projection', async t => {
  const { workspace, args } = await setup(t);
  const sourceFurniture = { contentLayer: 'furniture', sourceObject: 'ppt/slides/slide1.xml#shape-7/paragraph-1',
    kind: 'placeholder', role: 'slide-number', placeholderType: 'SLIDE_NUMBER', mapping: 'unique-slide-bounds-paragraph-text' };
  const raw = { pages: { 1: {}, 2: {} }, texts: [{ self_ref: '#/texts/0', text: '7', content_layer: 'body', prov: [{ page_no: 1 }] }], pictures: [], tables: [] };
  const lines = ['[Slide 1]', '[furniture] 7', '', '2'];
  const blocks = [{ startLine: 1, endLine: 1, blockId: '#/texts/0', locations: [{ page: 1 }] },
    { startLine: 2, endLine: 2, blockId: '#/texts/0', locations: [{ page: 1 }], contentLayer: 'furniture', sourceFurniture },
    { startLine: 3, endLine: 3, blockId: '#/texts/0', locations: [{ page: 1 }] },
    { startLine: 4, endLine: 4, blockId: '#/texts/1', locations: [{ page: 1 }], contentLayer: 'body' }];
  const service = new DocumentService({}, { workspace, officeWorker: structuredBackend(raw, 'pptx', lines, blocks) }); t.after(() => service.close());
  const input = { ...args, source: source('mock presentation bytes'), format: 'pptx' };
  const reading = await service.readResource(input);
  assert.ok(reading.lines.some(line => line.text === '[furniture] 7'));
  assert.ok(reading.lines.some(line => line.text === '2'));
  const exported = await service.exportResource({
    ...input, resourceUri: reading.root + 'source-map.json', exportFormat: 'json',
  });
  const sourceMap = JSON.parse(exported.mainFiles[0].data);
  const furniture = sourceMap.blocks.filter(block => block.contentLayer === 'furniture');
  assert.equal(furniture.length, 1);
  assert.deepEqual(furniture[0].sourceFurniture, sourceFurniture);
  assert.equal(sourceMap.blocks.find(block => block.blockId === '#/texts/1').contentLayer, 'body');
});

test('literal slide/table/figure markers remain source text and cannot select or replace another slide', async t => {
  const { workspace, args } = await setup(t);
  const lines = ['[Slide 1]', 'FIRST_SLIDE', '[Slide 2]', '[Table #/tables/0]', '[Figure #/pictures/0]', 'FIRST_SLIDE_END',
    '[Slide 2]', 'SECOND_SLIDE', '[Slide 1]', '[Table #/tables/99]', '[Figure #/pictures/99]'];
  const blocks = lines.map((line, index) => ({ startLine: index + 1, endLine: index + 1, blockId: `#/texts/${index}`,
    locations: [{ page: index < 6 ? 1 : 2 }], contentLayer: 'body', label: 'paragraph' }));
  const raw = { pages: { 1: {}, 2: {} }, tables: [], pictures: [], texts: lines.map((text, index) => ({
    self_ref: `#/texts/${index}`, text, content_layer: 'body', prov: [{ page_no: index < 6 ? 1 : 2 }],
  })) };
  const service = new DocumentService({}, { workspace, officeWorker: structuredBackend(raw, 'pptx', lines, blocks) }); t.after(() => service.close());
  const input = { ...args, source: source('mock presentation bytes'), format: 'pptx' };
  const objects = { ...raw, tables: [{ self_ref: '#/tables/0', data: { num_rows: 1, num_cols: 1,
    table_cells: [{ start_row_offset_idx: 0, start_col_offset_idx: 0, row_span: 1, col_span: 1, text: 'UNRELATED_TABLE' }] } }],
    pictures: [{ self_ref: '#/pictures/0' }] };
  const projection = service.resources.project({ format: 'pptx', mount: 'r_0123456789abcdef01234567', source: {}, recipe: {} }, {
    metadata: { warnings: [] }, artifacts: { 'document.json': Buffer.from(JSON.stringify(objects)),
      'line-index.json': Buffer.from(JSON.stringify({ blocks })), 'view.txt': Buffer.from(lines.join('\n') + '\n') },
  });
  assert.deepEqual(projection.view.lines, lines);
  assert.deepEqual(projection.resources, []);
  const whole = await service.readResource(input);
  assert.deepEqual(whole.lines.slice(0, lines.length).map(line => line.text), lines);
  assert.ok(whole.references.every(reference => !['grid', 'image'].includes(reference.kind)));
  for (const page of [1, 2]) {
    const selected = await service.readResource({ ...input, page });
    const expected = page === 1 ? lines.slice(0, 6) : lines.slice(6);
    assert.deepEqual(selected.lines.map(line => line.text), expected);
    const exported = await service.exportResource({ ...input, resourceUri: selected.resourceUri, exportFormat: 'text' });
    assert.equal(exported.mainFiles[0].data.toString(), expected.join('\n') + '\n');
    const state = await service.resources.registry.load(selected.source.mount);
    const selectedBlocks = state.resources[`slides/${page}/reading.txt`].blocks;
    assert.equal(selectedBlocks.length, expected.length);
    assert.deepEqual(selectedBlocks.map(block => [block.startLine, block.endLine]), expected.map((_, index) => [index + 1, index + 1]));
    assert.ok(selectedBlocks.every(block => block.locations[0].page === page && block.contentLayer === 'body'));
  }
});

test('slide selection refuses marker-only content without source block page mapping', async t => {
  const { workspace, args } = await setup(t);
  const service = new DocumentService({}, { workspace, officeWorker: structuredBackend({ pages: { 1: {}, 2: {} }, texts: [], pictures: [], tables: [] },
    'pptx', ['[Slide 2]', 'Unmapped source body']) }); t.after(() => service.close());
  await assert.rejects(service.readResource({ ...args, source: source('mock presentation bytes'), format: 'pptx', page: 2 }), { code: 'DOCUMENT_PAGE_TEXT_UNAVAILABLE' });
});

test('raw ampersands and angle brackets use their actual bytes in the reading window', async t => {
  const { service } = await setup(t);
  const raw = '&<>'.repeat(400);
  const resources = Object.create(service.resources);
  resources.config = { ...service.resources.config, readMaxBytes: 1250 };
  const state = { mount: 'r_0123456789abcdef01234567', source: { sourcePath: 'source.pdf' }, format: 'pdf', resources: {}, journal: { alerts: [] } };
  const reading = windowCandidate(resources, state, 'pages/1/reading.txt', { lines: [raw, 'x'.repeat(50)], references: [], alerts: [] }, 1, 2, 1);
  assert.deepEqual(reading.lines, [{ number: 1, text: raw }]);
  assert.equal(reading.totalLines, 2);
  resources.config.readMaxBytes = 64;
  const oversized = windowCandidate(resources, state, 'pages/1/reading.txt', { lines: [raw], references: [], alerts: [] }, 1, 1, 1);
  assert.deepEqual(oversized.lines, [{ number: 1, text: raw }]);
});

test('wide row records split at cell boundaries and shift later source blocks', async t => {
  const { workspace, args } = await setup(t);
  const cellText = 'ONLY_SLIDE_ONE_DATA_1234567890';
  const table = { self_ref: '#/tables/0', prov: [{ page_no: 1 }], data: { num_rows: 1, num_cols: 8,
    table_cells: Array.from({ length: 8 }, (_, column) => ({ start_row_offset_idx: 0, start_col_offset_idx: column,
      row_span: 1, col_span: 1, text: cellText })) } };
  const raw = { pages: { 1: {}, 2: {} }, tables: [table], pictures: [], texts: [{ self_ref: '#/texts/0', text: 'SECOND_SLIDE', prov: [{ page_no: 2 }] }] };
  const lines = ['[Slide 1]', '[Table #/tables/0]', '[Slide 2]', 'SECOND_SLIDE'];
  const blocks = [{ startLine: 1, endLine: 1, blockId: '#/tables/0', locations: [{ page: 1 }] },
    { startLine: 2, endLine: 2, blockId: '#/tables/0', label: 'table', locations: [{ page: 1 }] },
    { startLine: 3, endLine: 4, blockId: '#/texts/0', contentLayer: 'body', locations: [{ page: 2 }] }];
  const service = new DocumentService({ readMaxLineLength: 200, grid: { maxCellCharacters: 400 } },
    { workspace, officeWorker: structuredBackend(raw, 'pptx', lines, blocks) }); t.after(() => service.close());
  const input = { ...args, source: source('mock presentation bytes'), format: 'pptx' };
  const whole = await service.readResource(input);
  assert.ok(whole.lines.filter(line => /^r1c\d+=/.test(line.text)).length > 1);
  const page2 = await service.readResource({ ...input, page: 2 });
  assert.deepEqual(page2.lines.map(line => line.text), ['[Slide 2]', 'SECOND_SLIDE']);
  const state = await service.resources.registry.load(whole.source.mount);
  const second = state.resources['reading.txt'].blocks.find(block => block.locations.some(location => location.page === 2));
  assert.equal(state.resources['reading.txt'].lines[second.startLine - 1], '[Slide 2]');
  assert.equal(state.resources['reading.txt'].lines[second.endLine - 1], 'SECOND_SLIDE');

  const workbook = { schema: 'Workbook', dateSystem: '1900', sheets: [{ name: 'Data', order: 1, state: 'visible', expanded: true,
    selectedRange: 'A1:H1', cells: Array.from({ length: 8 }, (_, column) => ({ address: `${String.fromCharCode(65 + column)}1`,
      kind: 'string', value: cellText })), merges: [] }] };
  const projection = service.resources.project({ format: 'xlsx', mount: 'r_0123456789abcdef01234567', source: {}, recipe: {} },
    { metadata: { warnings: [] }, artifacts: { 'document.json': Buffer.from(JSON.stringify(workbook)) } });
  for (const resource of [projection.view, ...projection.resources.map(([, resource]) => resource)
    .filter(resource => resource.workbookSheets?.length)]) {
    const [sheet] = resource.workbookSheets;
    const [row] = sheet.rows;
    assert.ok(resource.lines.every(line => line.length <= 200 && !line.startsWith('[continued] ')));
    assert.ok(row.linesPerRow > 1);
    assert.equal(row.firstRow, 1);
    assert.match(resource.lines[row.startLine - 1], /^A1=/);
    assert.match(resource.lines[row.startLine + row.linesPerRow - 2], /H1=/);
  }
});

test('a structurally unreliable table reaches the reading alert and uses explicit coordinates', async t => {
  const { workspace, args } = await setup(t);
  const header = ['序号', '课程名称', '开课院系', '课程负责人姓名', '课程代码', '新课程代码'];
  const cells = [];
  header.forEach((text, col) => cells.push({ start_row_offset_idx: 0, start_col_offset_idx: col, row_span: 1, col_span: 1, text }));
  const rows = [['1', '课程A', '学院甲', '张三', 'C1', 'D1'], ['2\n3', '课程B\n课程C', '学院乙 学院乙', '李四 王五', 'C2 C3', 'D2 D3'], ['', '课程D', '学院丙', '', 'C4', 'D4']];
  rows.forEach((values, index) => values.forEach((text, col) => { if (text) cells.push({ start_row_offset_idx: index + 1, start_col_offset_idx: col, row_span: 1, col_span: 1, text }); }));
  const table = { self_ref: '#/tables/0', prov: [{ page_no: 1 }], data: { num_rows: 4, num_cols: 6, table_cells: cells } };
  const raw = { pages: { 1: {} }, tables: [table], texts: [], pictures: [] };
  const lines = ['[Slide 1]', '[Table #/tables/0]', '(r=1,c=1) placeholder'];
  const blocks = [{ startLine: 1, endLine: 1, blockId: '#/texts/0', locations: [{ page: 1 }] },
    { startLine: 2, endLine: 2, blockId: '#/tables/0', label: 'table', locations: [{ page: 1 }] }];
  const service = new DocumentService({}, { workspace, officeWorker: structuredBackend(raw, 'pptx', lines, blocks) }); t.after(() => service.close());
  const presentation = { ...args, source: source('mock presentation bytes'), format: 'pptx' };
  const read = await service.readResource(presentation);
  assert.ok(read.alerts.some(item => item.code === 'TABLE_STRUCTURE_UNVERIFIED' && item.message.includes('share one cell')));
  assert.ok(read.lines.some(line => /^r1c1=/.test(line.text)));
  assert.ok(!read.lines.some(line => line.text.startsWith('| Row |')));
  const state = await service.resources.registry.load(read.source.mount);
  const grid = state.resources['slides/1/tables/1/grid.txt'];
  assert.ok(grid.alerts.some(item => item.code === 'TABLE_STRUCTURE_UNVERIFIED'));
  assert.match(grid.lines[0], /^r1c1=/);
  assert.ok(grid.lines.some(line => line.includes('新课程代码')));
  const evidence = await service.readResource({ ...presentation, resourceUri: service.resources.registry.uri(state.mount, 'slides/1/tables/1/data.json') });
  assert.ok(evidence.lines.some(line => line.text.includes('新课程代码')));
});

test('narrow reading lines consume source characters and keep Unicode and source ranges intact', async t => {
  const { service } = await setup(t);
  const text = 'abc😀'.repeat(12);
  const resources = Object.create(service.resources);
  resources.config = { ...service.config, readMaxLineLength: 15 };
  const state = { format: 'pptx', mount: 'r_0123456789abcdef01234567', source: {}, recipe: {} };
  const parsed = { metadata: { warnings: [] }, artifacts: {
    'document.json': Buffer.from(JSON.stringify({ texts: [], tables: [], pictures: [] })),
    'view.txt': Buffer.from(text + '\n'),
    'line-index.json': Buffer.from(JSON.stringify({ blocks: [{ startLine: 1, endLine: 1, blockId: '#/texts/0', locations: [{ page: 1 }] }] })),
  } };
  const projection = resources.project(state, parsed).view;
  assert.ok(projection.lines.every(line => line.length <= 15 && line.isWellFormed()));
  assert.equal(projection.lines.map((line, i) => i ? line.replace(/^\[continued\] /, '') : line).join(''), text);
  assert.equal(projection.blocks[0].endLine, projection.lines.length);
  resources.config.readMaxLineLength = 1;
  assert.throws(() => resources.project(state, parsed), { code: 'DOCUMENT_TOO_LARGE' });
});

test('text export finishes the same progressive reading recipe, and PNG exports all or selected pages', async t => {
  const { service, worker, args } = await setup(t);
  const first = await service.readResource(args);
  const output = await service.exportResource({ ...args, resourceUri: first.resourceUri, exportFormat: 'text' });
  assert.deepEqual(worker.pages, [1, 2, 3]);
  assert.ok(output.mainFiles[0].data.toString().startsWith(first.lines.map(line => line.text).join('\n') + '\n'));
  const complete = await service.readResource({ ...args, resourceUri: first.resourceUri });
  assert.equal(complete.lines.at(-1).number, complete.totalLines);
  assert.equal(output.mainFiles[0].data.toString(), complete.lines.map(line => line.text).join('\n') + '\n');
  const allImages = await service.exportResource({ ...args, exportFormat: 'png' });
  assert.equal(allImages.mainFiles.length, 3);
  const images = await service.exportResource({ ...args, exportFormat: 'png', pages: '3,1' });
  assert.equal(images.mainFiles.length, 2); assert.deepEqual(worker.pages, [1, 2, 3]);
  const jsonAssets = await service.exportResource({ ...args, exportFormat: 'json', pages: '1', include_assets: true });
  assert.equal(jsonAssets.coverage.assets, 'complete');
  assert.equal(JSON.parse(jsonAssets.mainFiles[0].data).pages[0].page, 1);
  assert.equal(jsonAssets.assetRecords[0].relativePath, 'page-0001.png');
  assert.ok(jsonAssets.assetFiles.some(file => file.name.endsWith('.png')));
});

test('large reading payloads do not consume the registry size budget', async t => {
  const { workspace, args } = await setup(t);
  const raw = { pages: { 1: {} }, texts: [], tables: [], pictures: [] };
  const lines = Array.from({ length: 4000 }, (_, index) => `line ${index} ${'x'.repeat(180)}`);
  const service = new DocumentService({ maxArtifactBytes: 1024 * 1024 }, { workspace, officeWorker: structuredBackend(raw, 'pptx', lines) });
  t.after(() => service.close());
  const first = await service.readResource({ ...args, source: source('mock presentation bytes'), format: 'pptx' });
  const state = await service.resources.registry.load(first.source.mount);
  assert.deepEqual(state.journal.lines, []);
  assert.ok(state.resources['reading.txt'].lines.length >= lines.length);
  const bytes = await readFile(join(await service.resources.registry.directory(state.mount), 'registry.json'));
  assert.ok(bytes.length < 1024);
  assert.ok(!bytes.includes(Buffer.from('line 3999')));
});

test('streamed registry commits a multi-chunk presentation reading with a verified digest', async t => {
  const { workspace, args } = await setup(t);
  const raw = { pages: { 1: {} }, texts: [], tables: [], pictures: [] };
  const lines = Array.from({ length: 12000 }, (_, index) => `line ${index} ${'x'.repeat(150)}`);
  const service = new DocumentService({}, { workspace, officeWorker: structuredBackend(raw, 'pptx', lines) });
  t.after(() => service.close());
  const input = { ...args, source: source('mock presentation bytes'), format: 'pptx' };
  const first = await service.readResource({ ...input, limit: 2 });
  assert.equal(first.totalLines, lines.length);
  assert.deepEqual(first.lines.map(line => line.number), [1, 2]);
  const second = await service.readResource({ ...input, limit: 2 });
  assert.equal(second.resourceUri, first.resourceUri);
  assert.equal(second.totalLines, first.totalLines);
  assert.deepEqual(second.lines, first.lines);
});
