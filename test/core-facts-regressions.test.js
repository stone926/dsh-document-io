import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { strToU8, zipSync } from 'fflate';
import { DocumentService } from '../dist/document-service.js';
import { distinctLeafAlerts, rangeInWindow, referenceInWindow, revisionCursor } from '../dist/reading-facts.js';
import { hash, jsonBytes } from '../dist/resource-registry.js';
import { projectWordResource } from '../dist/word-projector.js';
import { WordResources } from '../dist/word-resources.js';
import { binaryGraphBytes } from './word-fixture-reader.js';
import {
  CURSOR,
  memorySource,
  serviceFor,
  foreignMessage,
  staleMessage,
  structuredWorker,
  wordGraph,
  wordWorker,
} from './core-facts-fixtures.js';

const INLINE_LOSS = 'Inline source objects were not fully extracted; local markers identify the affected source blocks.';
const SLIDE_MARKER = { label: 'slide_marker', generated: true };

function block(startLine, endLine, blockId, page, extra = {}) {
  return { startLine, endLine, blockId, locations: [{ page }], ...extra };
}

function slideText(index, page) {
  return { self_ref: `#/texts/${index}`, text: `text ${index}`, prov: [{ page_no: page }] };
}

function deckFixture(slides) {
  const lines = [];
  const blocks = [];
  const texts = [];
  for (const [index, body] of slides.entries()) {
    const page = index + 1;
    lines.push(`[Slide ${page}]`);
    blocks.push(block(lines.length, lines.length, `slide:${page}:marker`, page, SLIDE_MARKER));
    for (const entry of body) {
      lines.push(entry.text);
      const extra = entry.loss ? { knownLoss: true } : {};
      blocks.push(block(lines.length, lines.length, `#/texts/${texts.length}`, page, extra));
      texts.push(slideText(texts.length, page));
    }
  }
  const pages = Object.fromEntries(slides.map((_, index) => [index + 1, {}]));
  return { raw: { pages, tables: [], pictures: [], texts }, lines, blocks };
}

function inlineLoss(window) {
  return window.alerts.find(alert => alert.code === 'KNOWN_LOSS' && alert.message === INLINE_LOSS);
}

test('a slide reading keeps only the inline losses of its own lines, in its own line numbers', async t => {
  const fixture = deckFixture([
    [{ text: 'one' }, { text: 'one b' }],
    [{ text: 'two' }],
    [{ text: 'three lossy', loss: true }],
  ]);
  const worker = structuredWorker({ ...fixture, format: 'pptx', pageCount: 3 });
  const { service } = await serviceFor(t, worker);
  const args = { source: memorySource('deck.pptx', 'synthetic deck with one inline loss'), format: 'pptx' };

  const whole = await service.readResource(args);
  assert.deepEqual(inlineLoss(whole).lines, [{ start: 7, end: 7 }]);
  assert.equal(whole.facts.quality, 'known-loss');

  const slides = [];
  for (const page of [1, 2, 3]) {
    slides.push(await service.readResource({ ...args, page }));
  }
  assert.deepEqual(slides.map(window => window.totalLines), [3, 2, 2]);
  assert.deepEqual(slides.map(window => inlineLoss(window)?.lines ?? null), [null, null, [{ start: 2, end: 2 }]]);
  assert.deepEqual(inlineLoss(slides[2]).unit, { kind: 'slide', index: 3 });
  const quality = window => window.facts.quality;
  assert.deepEqual(slides.map(quality), ['not-verified', 'not-verified', 'known-loss']);
  const visible = window => window.alerts.some(alert => alert.code === 'KNOWN_LOSS');
  assert.deepEqual(slides.map(visible), [false, false, true]);

  const marker = await service.readResource({ ...args, page: 3, offset: 1, limit: 1 });
  const lossy = await service.readResource({ ...args, page: 3, offset: 2, limit: 1 });
  assert.equal(lossy.lines[0].text, 'three lossy');
  for (const window of [marker, lossy]) {
    assert.deepEqual(inlineLoss(window).lines, [{ start: 2, end: 2 }]);
  }
  const inWindow = window => {
    const { number } = window.lines[0];
    return inlineLoss(window).lines.some(range => rangeInWindow(range, number, number));
  };
  assert.deepEqual([inWindow(marker), inWindow(lossy)], [false, true]);
});

test('a slide reading rebuilds inline loss lines that the whole deck could not store', async t => {
  const alternating = (count, label) => Array.from({ length: count }, (_, index) => [
    { text: `${label} lossy ${index}`, loss: true },
    { text: `${label} kept ${index}` },
  ]).flat();
  const fixture = deckFixture([alternating(40, 'first'), alternating(30, 'second'), [{ text: 'clean' }]]);
  const worker = structuredWorker({ ...fixture, format: 'pptx', pageCount: 3 });
  const { service } = await serviceFor(t, worker);
  const args = { source: memorySource('wide.pptx', 'synthetic deck with many inline losses'), format: 'pptx' };

  const whole = await service.readResource({ ...args, limit: 1 });
  assert.ok(inlineLoss(whole), 'the deck reports the loss');
  assert.equal(inlineLoss(whole).lines, undefined);

  const first = await service.readResource({ ...args, page: 1, limit: 1 });
  const second = await service.readResource({ ...args, page: 2, limit: 1 });
  const third = await service.readResource({ ...args, page: 3, limit: 1 });
  const everyOtherLine = count => Array.from({ length: count }, (_, index) => ({ start: 2 * index + 2, end: 2 * index + 2 }));
  assert.deepEqual(inlineLoss(first).lines, everyOtherLine(40));
  assert.deepEqual(inlineLoss(second).lines, everyOtherLine(30));
  assert.equal(inlineLoss(third), undefined);
});

function imageCellTable(index, page) {
  const cells = [0, 1].map(column => ({
    start_row_offset_idx: 0,
    start_col_offset_idx: column,
    row_span: 1,
    col_span: 1,
    text: '',
    visualOnly: true,
  }));
  return {
    self_ref: `#/tables/${index}`,
    prov: [{ page_no: page }],
    visualOnly: true,
    imageCells: [{ row: 0, column: 0 }, { row: 0, column: 1 }],
    data: { num_rows: 1, num_cols: 2, table_cells: cells },
  };
}

test('alerts of one code and message stay separate facts per source and collapse per repeated source', () => {
  const fact = (source, extra = {}) => ({
    code: 'TABLE_VISUAL_ONLY',
    message: 'same sentence',
    severity: 'warning',
    unit: { kind: 'slide', index: 1 },
    count: 2,
    ...(source ? { source } : {}),
    ...extra,
  });
  const repeated = distinctLeafAlerts([fact('#/tables/0'), fact('#/tables/1'), fact('#/tables/0', { count: 3 })]);
  assert.deepEqual(repeated, [fact('#/tables/0', { count: 3 }), fact('#/tables/1')]);
  const atLine = (source, line) => fact(source, { lines: [{ start: line, end: line }] });
  assert.deepEqual(distinctLeafAlerts([atLine('#/tables/0', 3), atLine('#/tables/0', 6)]), [
    fact('#/tables/0', { lines: [{ start: 3, end: 3 }, { start: 6, end: 6 }] }),
  ]);

  const unitOnly = { code: 'EBOOK_ACTIVE_CONTENT_OMITTED', message: 'omitted', severity: 'warning' };
  const spine = { ...unitOnly, unit: { kind: 'section', index: 1 }, source: 'sections/1' };
  const linked = { ...unitOnly, source: 'sections/2' };
  assert.deepEqual(distinctLeafAlerts([unitOnly, spine, linked]), [spine, linked]);
  assert.deepEqual(distinctLeafAlerts([linked, spine, linked]), [linked, spine]);
});

test('two image-cell tables of one slide keep their own alert facts', async t => {
  const raw = { pages: { 1: {} }, tables: [imageCellTable(0, 1), imageCellTable(1, 1)], pictures: [], texts: [] };
  const lines = ['[Slide 1]', '[Table #/tables/0]', '[Table #/tables/1]'];
  const blocks = [
    block(1, 1, 'slide:1:marker', 1, SLIDE_MARKER),
    block(2, 2, '#/tables/0', 1, { label: 'table' }),
    block(3, 3, '#/tables/1', 1, { label: 'table' }),
  ];
  const worker = structuredWorker({ raw, format: 'pptx', lines, blocks, pageCount: 1 });
  const { service } = await serviceFor(t, worker);
  const args = { source: memorySource('tables.pptx', 'synthetic deck with two image tables'), format: 'pptx' };

  const whole = await service.readResource(args);
  const slide = await service.readResource({ ...args, page: 1 });
  for (const window of [whole, slide]) {
    const facts = window.alerts.filter(alert => alert.code === 'TABLE_VISUAL_ONLY');
    assert.deepEqual(facts.map(alert => alert.source), ['slide:1:tables:1', 'slide:1:tables:2']);
    assert.deepEqual(facts.map(alert => alert.unit), Array(2).fill({ kind: 'slide', index: 1 }));
    const blocks = window.lines.filter(line => /^\[table slides\/1\/tables\/[12]\/grid\.txt; /u.test(line.text));
    assert.equal(blocks.length, 2);
    assert.ok(blocks.every(line => line.text.includes('2 image cells')));
    assert.deepEqual(facts.map(alert => alert.lines[0].start), blocks.map(line => line.number));
    assert.ok(facts[0].lines[0].end < facts[1].lines[0].start);
    assert.equal(facts.reduce((sum, alert) => sum + alert.count, 0), 4);
    assert.equal(window.alerts.filter(alert => alert.code === 'TABLE_VISUAL_ONLY').length, 2);
  }
  assert.equal(whole.facts.visualOnlyObjectCount, 4);
  assert.equal(slide.facts.visualOnlyObjectCount, 4);
  const evidence = await service.readResource({ ...args, resourceUri: whole.root + 'diagnostics.txt' });
  assert.equal(evidence.facts.visualOnlyObjectCount, undefined);
});

function linkedResourceBook() {
  const page = body => '<html xmlns="http://www.w3.org/1999/xhtml"><head><title>Probe</title></head>'
    + `<body>${body}</body></html>`;
  const container = '<container><rootfiles><rootfile full-path="OPS/book.opf" '
    + 'media-type="application/oebps-package+xml"/></rootfiles></container>';
  const opf = '<package version="3.0"><metadata><title>Probe</title></metadata><manifest>'
    + '<item id="main" href="main.xhtml" media-type="application/xhtml+xml"/>'
    + '<item id="extra" href="extra.xhtml" media-type="application/xhtml+xml"/>'
    + '</manifest><spine><itemref idref="main"/></spine></package>';
  const files = {
    mimetype: [strToU8('application/epub+zip'), { level: 0 }],
    'META-INF/container.xml': strToU8(container),
    'OPS/book.opf': strToU8(opf),
    'OPS/main.xhtml': strToU8(page('<p>Main <a href="extra.xhtml">linked resource</a></p><script>synthetic()</script>')),
    'OPS/extra.xhtml': strToU8(page('<p>Supplement</p><iframe src="about:blank"></iframe>')),
  };
  return Buffer.from(zipSync(files));
}

test('a linked book resource keeps its own omitted-content fact beside the spine section fact', async t => {
  const worker = {
    request: async () => {
      throw new Error('an ebook read must not start the Python worker');
    },
    dispose: async () => {},
  };
  const { service, registry } = await serviceFor(t, worker, { parseTimeoutMs: 30000 });
  const args = { source: memorySource('linked.epub', linkedResourceBook()), format: 'epub' };
  const whole = await service.readResource({ ...args, limit: 200 });
  const omitted = window => window.alerts.filter(alert => alert.code === 'EBOOK_ACTIVE_CONTENT_OMITTED');
  const facts = alert => [alert.unit, alert.source, alert.params];
  const spineFact = [{ kind: 'section', index: 1 }, 'sections/1', { elements: 'script', scriptOnly: true }];
  const linkedFact = [undefined, 'sections/2', { elements: 'iframe', scriptOnly: false }];

  assert.deepEqual(omitted(whole).map(facts), [spineFact, linkedFact]);
  assert.equal(whole.units.total, 1, 'only the spine section is a reading unit');
  assert.deepEqual(whole.units.spans.map(span => span.unit), [1]);
  const state = await registry.load(whole.source.mount);
  const leaf = await service.resources.materializeEbookText(state, state.resources['reading.txt'], false);
  const supplementLine = leaf.lines.findIndex(line => line.includes('Supplement')) + 1;
  assert.ok(supplementLine > whole.units.spans[0].endLine);
  const [linkedRange] = omitted(whole)[1].lines;
  assert.ok(rangeInWindow(linkedRange, supplementLine, supplementLine));
  assert.ok(linkedRange.start > whole.units.spans[0].endLine, 'the fact lies outside the spine section');
  assert.equal(whole.alerts.filter(alert => alert.code === 'EBOOK_ACTIVE_CONTENT_OMITTED').length, 2);

  const uri = route => whole.resourceUri.replace(/reading\.txt$/, route);
  const supplement = await service.readResource({ ...args, resourceUri: uri('sections/2/reading.txt') });
  assert.equal(supplement.lines[0].text, 'Supplement');
  assert.deepEqual(omitted(supplement).map(facts), [linkedFact]);
  const main = await service.readResource({ ...args, resourceUri: uri('sections/1/reading.txt') });
  assert.deepEqual(omitted(main).map(facts), [spineFact]);
});

test('a truncated deck counts its source slides and reads only the recorded ones', async t => {
  const fixture = deckFixture([[{ text: 'one' }], [{ text: 'two' }]]);
  const warnings = [
    'Presentation lists 3 source slides; the first 2 are recorded in source order and 1 are omitted by the '
      + 'slide budget.',
  ];
  const worker = structuredWorker({ ...fixture, format: 'pptx', pageCount: 2, warnings });
  const { service } = await serviceFor(t, worker);
  const args = { source: memorySource('long.pptx', 'synthetic truncated deck'), format: 'pptx' };

  const whole = await service.readResource(args);
  const truncated = whole.alerts.find(alert => alert.code === 'PRESENTATION_SLIDES_TRUNCATED');
  assert.deepEqual(truncated.params, { sourceSlides: 3, recordedSlides: 2, omittedSlides: 1 });
  assert.equal(whole.units.total, 3);
  assert.deepEqual(whole.units.spans.map(span => [span.unit, span.startLine, span.endLine]), [[1, 1, 2], [2, 3, 4]]);

  const second = await service.readResource({ ...args, page: 2 });
  assert.deepEqual(second.units, { kind: 'slide', total: 3, exact: false, spans: [{ unit: 2, startLine: 1, endLine: 2 }] });
  await assert.rejects(service.readResource({ ...args, page: 3 }), {
    code: 'DOCUMENT_PAGE_OUT_OF_RANGE',
    message: 'Slide must be from 1 to 2.',
  });
});

function tableGraph() {
  const graph = {
    schemaVersion: 'word-graph-v1',
    source: { format: 'docx', origin: 'original' },
    stories: [{ id: 'body', kind: 'body', route: 'body', rootIds: [] }],
    objects: [],
    representations: [],
    issues: [],
    inventory: {},
    coverage: {},
  };
  const add = (sourceId, kind, parentId, route, attributes = {}) => {
    const object = {
      sourceId,
      kind,
      storyId: 'body',
      parentId,
      route,
      childIds: [],
      representationIds: [],
      issueIds: [],
      attributes,
      locator: { kind: 'ooxml', part: 'word/document.xml', nodePath: [graph.objects.length] },
    };
    graph.objects.push(object);
    const parent = graph.objects.find(item => item.sourceId === parentId);
    (parent ? parent.childIds : graph.stories[0].rootIds).push(sourceId);
    return object;
  };
  add('table', 'table', null, 'body/tables/1');
  add('intro', 'paragraph', 'table', 'body/paragraphs/1');
  const run = add('intro-text', 'text', 'intro', 'body/texts/1', { text: 'Ordinary paragraph', disposition: 'represented' });
  run.representationIds.push('rep');
  graph.representations.push({
    id: 'rep',
    sourceId: 'intro-text',
    kind: 'text',
    status: 'ready',
    admission: 'accepted',
    text: 'Ordinary paragraph',
  });
  add('cell', 'cell', 'table', 'body/tables/1/cells/1', { row: 1, column: 1 });
  add('paragraph', 'paragraph', 'cell', 'body/paragraphs/2');
  add('opaque', 'opaque', 'paragraph', 'body/opaque/1', { disposition: 'unresolved' });
  return graph;
}

test('a Word table HTML leaf binds each reference to the lines that carry its marker or link', () => {
  const uri = route => `docio://fixture.docx/${route}`;
  const leaf = projectWordResource(tableGraph(), 'body/tables/1/table.html', { uri, lineWidth: 120 });
  assert.ok(leaf.lines.length > 3, 'the leaf spans several lines');
  const lineOf = text => leaf.lines.findIndex(line => line.includes(text)) + 1;
  const listed = line => leaf.references
    .filter(reference => referenceInWindow(reference, line, line))
    .map(reference => reference.uri.replace('docio://fixture.docx/', ''))
    .sort();

  assert.deepEqual(listed(lineOf('Ordinary paragraph')), []);
  assert.deepEqual(listed(lineOf('[Row 1]')), []);
  const last = leaf.lines.length;
  assert.match(leaf.lines[last - 1], /<aside>.*body\/opaque\/1\/recovery\.txt.*body\/tables\/1\/recovery\.txt/);
  assert.deepEqual(listed(last), [
    'body/opaque/1/data.json',
    'body/opaque/1/recovery.txt',
    'body/tables/1/data.json',
    'body/tables/1/recovery.txt',
  ]);
  const tableMarker = leaf.lines.findIndex(line => line === '[unresolved body/tables/1/recovery.txt]') + 1;
  assert.ok(tableMarker > 0 && tableMarker < last);
  assert.deepEqual(listed(tableMarker), ['body/tables/1/data.json', 'body/tables/1/recovery.txt']);
  for (const reference of leaf.references) {
    assert.equal(reference.inline, true, reference.label);
    assert.ok(reference.lines.every(range => range.start >= 1 && range.end <= last), reference.label);
  }
});

for (const [name, rejection] of [['null', null], ['undefined', undefined]]) {
  test(`a Word layout page reading that fails with ${name} keeps its fixed sentence and page image`, async () => {
    const layout = { pageCount: 1, warnings: [], pdfArtifact: 'layout.pdf', fingerprint: 'layout-test' };
    const state = { mount: 'r_test', key: 'key', source: { sourcePath: 'sample.docx' }, failures: {}, word: { projections: {}, layout } };
    const registry = {
      bytes: async () => Buffer.from('%PDF-synthetic'),
      uri: (_mount, route) => `docio://sample.docx/${route}`,
    };
    const service = {
      derivePdfDocumentText: async () => {
        throw rejection;
      },
    };
    const word = new WordResources({ registry, service });
    word.ensureLayout = async () => state;
    const bound = { state, args: {}, source: { stat: async () => ({ kind: 'file', version: 'v1' }) } };
    const route = 'layout/pages/1/reading.txt';
    const result = await word.layoutResource(bound, route);
    assert.deepEqual(result.resource.lines, [
      'Page text extraction failed: DOCUMENT_PARSE_FAILED: Document parsing failed unexpectedly.',
      'Source: sample.docx; rendered page 1',
      'Image recovery: docio://sample.docx/layout/pages/1/image.png',
    ]);
    assert.equal(result.resource.references[0].uri, 'docio://sample.docx/layout/pages/1/image.png');

    const controller = new AbortController();
    controller.abort();
    const cancelled = { ...bound, args: { signal: controller.signal } };
    await assert.rejects(word.layoutResource(cancelled, route), value => value === rejection);
    service.derivePdfDocumentText = async () => {
      throw Object.assign(new Error('cancelled'), { code: 'FS_ABORTED' });
    };
    await assert.rejects(word.layoutResource(bound, route), { code: 'FS_ABORTED' });
  });
}

function continuation(window) {
  return { resourceUri: window.resourceUri, offset: window.lines.at(-1).number + 1, limit: 1, cursor: window.cursor };
}

function binaryDocWorker() {
  const worker = wordWorker();
  const normalized = worker.request.bind(worker);
  worker.request = async (op, data) => {
    if (op !== 'word_binary' && op !== 'word_legacy') {
      return normalized(op, data);
    }
    worker.calls.push(op);
    const input = await readFile(data.source);
    const digest = hash(input);
    await mkdir(data.outputDir, { recursive: true });
    if (op === 'word_legacy') {
      await writeFile(join(data.outputDir, 'legacy.json'), jsonBytes({ originalSha256: digest, objects: [] }));
      return { sourceSha256: digest, artifacts: { inventory: 'legacy.json' } };
    }
    const graph = wordGraph(input.toString());
    graph.source = { format: 'doc', origin: 'original-binary', sha256: digest, originalSha256: digest };
    graph.objects[0].route = 'binary/body/paragraphs/1';
    graph.objects[1].route = 'binary/body/texts/1';
    const bytes = binaryGraphBytes(graph);
    await writeFile(join(data.outputDir, 'word-graph.json'), bytes);
    const files = [{ path: 'word-graph.json', bytes: bytes.length, sha256: hash(bytes) }];
    await writeFile(join(data.outputDir, 'manifest.json'), jsonBytes({ schemaVersion: 'word-manifest-v1', files }));
    return { artifacts: { manifest: 'manifest.json' } };
  };
  return worker;
}

test('an original DOC reading takes its revision token from the graph identity, not from its lines', async t => {
  const { service, registry } = await serviceFor(t, binaryDocWorker());
  service.normalize = async () => assert.fail('an original DOC reading must not start Office normalization');
  const source = memorySource('original.doc', 'first line\nsecond line\nthird line');
  const args = { source, format: 'doc' };
  const bound = await service.resources.bind({ ...args, intent: 'text' });
  const route = 'binary/body/reading.txt';
  const resourceUri = registry.uri(bound.state.mount, route);

  const first = await service.readResource({ ...args, resourceUri, limit: 1 });
  assert.match(first.cursor, CURSOR);
  assert.equal(first.lines[0].text, 'first line');
  const second = await service.readResource({ ...args, ...continuation(first) });
  assert.equal(second.lines[0].text, 'second line');
  const third = await service.readResource({ ...args, ...continuation(second) });
  assert.equal(third.lines[0].text, 'third line');
  assert.deepEqual([second.cursor, third.cursor], [first.cursor, first.cursor]);

  const state = await registry.load(first.source.mount);
  assert.match(state.word.binaryGraphArtifact, /^[0-9a-f]{64}\.jsonl$/);
  const lines = ['first line', 'second line', 'third line'];
  assert.notEqual(first.cursor, revisionCursor(state.key, route, hash(jsonBytes(lines))));
  const stale = { code: 'DOCUMENT_RESOURCE_SOURCE_CHANGED', message: staleMessage('original.doc') };
  const foreign = { code: 'DOCUMENT_RESOURCE_SOURCE_CHANGED', message: foreignMessage('original.doc') };
  await assert.rejects(service.readResource({ ...args, resourceUri, offset: 2, cursor: 'c_0000000000000000' }), foreign);

  const index = await service.readResource({ ...args, resourceUri: registry.uri(state.mount, 'binary/index.txt') });
  assert.match(index.cursor, CURSOR);
  assert.notEqual(index.cursor, first.cursor);
  source.replace('changed first\nchanged second\nchanged third');
  await assert.rejects(service.readResource({ ...args, ...continuation(first) }), stale);
});

test('a Word metadata leaf takes a new revision token when the state it prints changes', async t => {
  const { service, registry } = await serviceFor(t, wordWorker());
  const args = { source: memorySource('state.docx', 'only line'), format: 'docx' };
  const first = await service.readResource(args);
  const state = await registry.load(first.source.mount);
  const uri = route => registry.uri(state.mount, route);

  const before = await service.readResource({ ...args, resourceUri: uri('layout/recovery.txt') });
  const again = await service.readResource({ ...args, resourceUri: uri('layout/recovery.txt'), cursor: before.cursor });
  assert.equal(again.cursor, before.cursor);
  assert.equal(before.lines[0].text, 'Layout has not failed or has not been requested.');

  service.officePdf = {
    convert: async () => {
      throw new Error('synthetic renderer failure');
    },
  };
  await assert.rejects(service.readResource({ ...args, resourceUri: uri('layout/index.txt') }));
  const stale = { code: 'DOCUMENT_RESOURCE_SOURCE_CHANGED', message: staleMessage('state.docx') };
  const continued = { ...args, resourceUri: uri('layout/recovery.txt'), cursor: before.cursor };
  await assert.rejects(service.readResource(continued), stale);
  const after = await service.readResource({ ...args, resourceUri: uri('layout/recovery.txt') });
  assert.match(after.lines[0].text, /^Layout failed: DOCUMENT_RENDER_FAILED: /);
  assert.notEqual(after.cursor, before.cursor);
  const body = await service.readResource({ ...args, cursor: first.cursor });
  assert.equal(body.cursor, first.cursor);
});

test('an empty cursor is a supplied cursor: it is refused, and a changed source names the change', async t => {
  const fixture = deckFixture([[{ text: 'one' }]]);
  const worker = structuredWorker({ ...fixture, format: 'pptx', pageCount: 1 });
  const { service } = await serviceFor(t, worker);
  const source = memorySource('deck.pptx', 'first deck bytes');
  const args = { source, format: 'pptx' };
  const stale = { code: 'DOCUMENT_RESOURCE_SOURCE_CHANGED', message: staleMessage('deck.pptx') };
  const foreign = { code: 'DOCUMENT_RESOURCE_SOURCE_CHANGED', message: foreignMessage('deck.pptx') };

  const first = await service.readResource(args);
  const { resourceUri, cursor } = first;
  await assert.rejects(service.readResource({ ...args, cursor: '' }), foreign);
  await assert.rejects(service.readResource({ ...args, resourceUri, cursor: '' }), foreign);

  source.replace('second deck bytes');
  for (const supplied of [cursor, '']) {
    await assert.rejects(service.readResource({ ...args, resourceUri, cursor: supplied }), stale);
  }
  await assert.rejects(service.readResource({ ...args, cursor }), stale);
  await assert.rejects(service.readResource({ ...args, cursor: '' }), foreign);
  await assert.rejects(service.readResource({ ...args, resourceUri }), {
    code: 'DOCUMENT_RESOURCE_SOURCE_CHANGED',
    message: 'The source has changed; read its native path to establish a new revision.',
  });
});

test('a cursor on a changed Word source is refused; an omitted cursor rebinds the route', async t => {
  const worker = wordWorker();
  const { service } = await serviceFor(t, worker);
  const source = memorySource('notes.docx', 'first line\nsecond line');
  const args = { source, format: 'docx' };
  const stale = { code: 'DOCUMENT_RESOURCE_SOURCE_CHANGED', message: staleMessage('notes.docx') };
  const foreign = { code: 'DOCUMENT_RESOURCE_SOURCE_CHANGED', message: foreignMessage('notes.docx') };

  const first = await service.readResource(args);
  const { resourceUri } = first;
  await assert.rejects(service.readResource({ ...args, resourceUri, cursor: '' }), foreign);

  source.replace('changed first\nchanged second');
  const scans = () => worker.calls.filter(op => op === 'word_build').length;
  const before = scans();
  await assert.rejects(service.readResource({ ...args, resourceUri, cursor: '' }), stale);
  await assert.rejects(service.readResource({ ...args, resourceUri, cursor: first.cursor }), stale);
  assert.equal(scans(), before, 'a supplied cursor never rebuilds the reading of the changed source');
  await assert.rejects(service.readResource({ ...args, cursor: '' }), foreign);

  const rebound = await service.readResource({ ...args, resourceUri });
  assert.equal(rebound.lines[0].text, 'changed first');
  assert.notEqual(rebound.cursor, first.cursor);
});

test('a deadline or backend failure of a structural parse is retried; only a source failure is recorded', async t => {
  const fixture = deckFixture([[{ text: 'one' }]]);
  const parser = structuredWorker({ ...fixture, format: 'pptx', pageCount: 1 });
  let failure;
  const worker = {
    ...parser,
    request: (op, data) => op === 'parse' && failure ? (parser.calls.push(op), Promise.reject(failure)) : parser.request(op, data),
  };
  const { service, registry } = await serviceFor(t, worker);
  const args = { source: memorySource('deck.pptx', 'deck bytes'), format: 'pptx' };
  const parses = () => worker.calls.filter(op => op === 'parse').length;
  const recorded = async () => (await registry.load((await service.resources.bind({ ...args, intent: 'text' })).state.mount)).failures.all;

  for (const code of ['DOCUMENT_TIMEOUT', 'DOCUMENT_BACKEND_UNAVAILABLE', 'DOCUMENT_STORAGE_UNAVAILABLE', 'DOCUMENT_WORKER_CRASH']) {
    failure = Object.assign(new Error(`${code} happened`), { code, stage: 'parse' });
    const before = parses();
    const rejected = await service.readResource(args).catch(error => error);
    assert.equal(rejected.code, code);
    assert.equal(rejected.retryable, true, code);
    assert.equal(parses(), before + 1);
    assert.equal(await recorded(), undefined, `${code} is not recorded`);
  }

  failure = Object.assign(new Error('The document worker ran out of memory.'),
    { code: 'DOCUMENT_TOO_LARGE', stage: 'worker', reason: 'memory-exhausted' });
  for (let attempt = 0; attempt < 2; attempt++) {
    const before = parses();
    const rejected = await service.readResource(args).catch(error => error);
    assert.deepEqual([rejected.code, rejected.retryable], ['DOCUMENT_TOO_LARGE', true]);
    assert.equal(parses(), before + 1);
    assert.equal(await recorded(), undefined);
  }

  failure = Object.assign(new Error('The package is damaged.'), { code: 'DOCUMENT_CORRUPT', stage: 'parse' });
  await assert.rejects(service.readResource(args), { code: 'DOCUMENT_CORRUPT' });
  const afterCorrupt = parses();
  assert.equal((await recorded()).code, 'DOCUMENT_CORRUPT');
  const replayed = await service.readResource(args).catch(error => error);
  assert.deepEqual([replayed.code, replayed.message, replayed.retryable], ['DOCUMENT_CORRUPT', 'The package is damaged.', false]);
  assert.equal(parses(), afterCorrupt);

  const { state } = await service.resources.bind({ ...args, intent: 'text' });
  await registry.locked(state.mount, current => {
    current.failures.all = { unit: 'all', code: 'DOCUMENT_TIMEOUT', message: 'Document processing exceeded its time budget.', stage: 'parse', committedUnits: 0, recovery: null };
  });
  failure = undefined;
  const read = await service.readResource(args);
  assert.deepEqual(read.lines.map(line => line.text), ['[Slide 1]', 'one']);
  assert.equal(await recorded(), undefined);
});

test('a recorded source failure is parsed again under another service configuration', async t => {
  const fixture = deckFixture([[{ text: 'one' }]]);
  const parser = structuredWorker({ ...fixture, format: 'pptx', pageCount: 1 });
  let failure = Object.assign(new Error('The presentation exceeds its budget.'), { code: 'DOCUMENT_TOO_LARGE', stage: 'parse' });
  const worker = { ...parser, request: (op, data) => op === 'parse' && failure ? Promise.reject(failure) : parser.request(op, data) };
  const first = await serviceFor(t, worker);
  const args = { source: memorySource('deck.pptx', 'deck bytes'), format: 'pptx' };
  await assert.rejects(first.service.readResource(args), { code: 'DOCUMENT_TOO_LARGE' });
  failure = undefined;
  await assert.rejects(first.service.readResource(args), { code: 'DOCUMENT_TOO_LARGE' });
  await first.service.close();
  const raised = new DocumentService({ maxArtifactBytes: 512 * 1024 * 1024 }, { workspace: first.workspace, worker, officeWorker: worker, workbookWorker: worker, pdfTextWorker: worker });
  t.after(() => raised.close());
  assert.deepEqual((await raised.readResource(args)).lines.map(line => line.text), ['[Slide 1]', 'one']);
});
