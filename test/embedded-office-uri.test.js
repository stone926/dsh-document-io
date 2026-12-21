import assert from 'node:assert/strict';
import test from 'node:test';
import { resolveAdapterCaps } from '../dist/config.js';
import { assertDocioRead } from '../dist/contracts.js';
import { parseReadQueryArgs } from '../dist/host/query-args.js';
import { planWindow } from '../dist/presentation/window.js';
import { compileQuery } from '../dist/query/compile.js';
import { embeddedResourceMount, isEmbeddedResourceMount, parseResourceUri, resourceUri, VERSION_HISTORY_ROUTE } from '../dist/resource-uri.js';

test('version addresses accept canonical positive safe integers after the complete document mount', () => {
  const mount = embeddedResourceMount('deck.pptx', 'chart data.xlsx');
  const root = 'docio://deck.pptx/embedded/chart%20data.xlsx/versions/42';
  assert.equal(resourceUri(mount, '', 42), root);
  assert.equal(parseResourceUri(root).mount, mount);
  assert.equal(parseResourceUri(root).route, 'reading.txt');
  assert.equal(parseResourceUri(root).version, 42);
  assert.equal(parseResourceUri(root).nodeLevel, 'A');
  const sheetParsed = parseResourceUri(`${root}/sheets/1/reading.txt`);
  assert.equal(sheetParsed.mount, mount);
  assert.equal(sheetParsed.route, 'sheets/1/reading.txt');
  assert.equal(sheetParsed.version, 42);
  assert.equal(sheetParsed.nodeLevel, 'C');
  assert.equal(parseResourceUri(resourceUri('deck.pptx', 'slides/1/image.png', Number.MAX_SAFE_INTEGER)).version, Number.MAX_SAFE_INTEGER);
  for (const version of ['', '0', '-1', '01', '+1', '1.5', '1e2', '%31', '9007199254740992']) {
    assert.throws(() => parseResourceUri(`docio://deck.pptx/versions/${version}/reading.txt`), { code: 'DOCUMENT_INVALID_URI' });
  }
  assert.throws(() => resourceUri('deck.pptx', 'versions/1/reading.txt'), { code: 'DOCUMENT_INVALID_URI' });
});

test('version history uses a stable unqualified route at either document depth', () => {
  for (const mount of ['财务 #1.pptx', embeddedResourceMount('deck.pptx', 'child.xlsx')]) {
    const uri = resourceUri(mount, VERSION_HISTORY_ROUTE);
    assert.ok(uri.endsWith('/versions'));
    assert.equal(resourceUri(mount, VERSION_HISTORY_ROUTE + '/'), uri);
    assert.equal(parseResourceUri(uri).mount, mount);
    assert.equal(parseResourceUri(uri).route, VERSION_HISTORY_ROUTE);
    assert.equal(parseResourceUri(uri + '/').route, VERSION_HISTORY_ROUTE);
    assert.throws(() => parseResourceUri(uri + '/1/versions'), { code: 'DOCUMENT_INVALID_URI' });
    assert.throws(() => resourceUri(mount, VERSION_HISTORY_ROUTE, 1), { code: 'DOCUMENT_INVALID_URI' });
  }
});

test('embedded Office roots preserve original filenames and encode each mount segment once', () => {
  const parent = '报告 #1%.pptx';
  const deck = embeddedResourceMount(parent, '.embedded deck');
  const mount = embeddedResourceMount(deck, '原稿 %2F?#😀');
  const root = 'docio://报告%20%231%25.pptx/embedded/.embedded%20deck/embedded/原稿%20%252F%3F%23😀';
  assert.equal(resourceUri(mount, ''), root);
  assert.equal(resourceUri(mount, 'reading.txt'), root);
  assert.equal(isEmbeddedResourceMount(parent), false);
  assert.equal(isEmbeddedResourceMount(mount), true);
  for (const uri of [root, `${root}/`, `${root}/reading.txt`]) {
    const parsed = parseResourceUri(uri);
    assert.equal(parsed.mount, mount);
    assert.equal(parsed.route, 'reading.txt');
  }
  const cell = 'meta/sheets/1/cells/B2.json';
  assert.equal(resourceUri(mount, cell), `${root}/${cell}`);
  const recalc = parseResourceUri(`${root}/recalculated/${cell}`);
  assert.equal(recalc.mount, mount);
  assert.equal(recalc.route, `recalculated/${cell}`);
  assert.throws(() => parseResourceUri(`${root}/${cell}?recalculate=true`), { code: 'DOCUMENT_INVALID_URI' });
  const ordinary = embeddedResourceMount(parent, 'embedded');
  const para = parseResourceUri(resourceUri(ordinary, 'meta/objects/body/paragraphs/1/record.json'));
  assert.equal(para.mount, ordinary);
  assert.equal(para.route, 'meta/objects/body/paragraphs/1/record.json');
});

test('a bare top-level presentation URI selects the explicit reading route', () => {
  const mount = 'deck.pptx';
  const root = 'docio://deck.pptx';
  assert.equal(parseResourceUri(root).route, 'reading.txt');
  assert.equal(parseResourceUri(root).nodeLevel, 'A');
  assert.equal(parseResourceUri(`${root}/reading.txt`).route, 'reading.txt');
  assert.equal(parseResourceUri(`${root}/reading.txt`).nodeLevel, 'C');
  assert.equal(resourceUri(mount, 'reading.txt'), `${root}/reading.txt`);
});

test('a bare embedded document uses its reading leaf even if the supplied name looks like an image', () => {
  const resource = 'docio://deck.pptx/embedded/source.png';
  const caps = resolveAdapterCaps({ readLimit: 40 });
  for (const address of [resource, resource + '/', resource + '/reading.txt']) {
    assert.equal(parseResourceUri(address, { preferImage: false }).route, 'reading.txt');
    const compiled = compileQuery(address, { tool: 'read', caps });
    assert.equal(compiled.branches.length, 1);
    assert.equal(compiled.branches[0].path.text, address);
    assert.equal(compiled.branches[0].outline, false);
    assert.equal(compiled.branches[0].search, undefined);
  }
  const search = compileQuery(resource + " | rg -Fi 'title'", { tool: 'read', caps });
  assert.deepEqual([search.branches[0].search.literal, search.branches[0].search.ignoreCase, search.branches[0].search.pattern],
    [true, true, 'title']);
  // The same literal URI still names a virtual image leaf when read_image binds it.
  const leaf = resource + '/figures/1/image.png';
  assert.equal(parseResourceUri(leaf).route, 'figures/1/image.png');
  assert.equal(compileQuery(leaf, { tool: 'read_image', caps }).branches[0].path.text, leaf);
  assert.equal(compileQuery('source.png', { tool: 'read_image', caps }).branches[0].path.text, 'source.png');
  // The legacy argument vocabulary is rejected with an actionable query hint.
  for (const legacy of [{ file_path: resource, limit: 1 }, { file_path: leaf }, { file_path: 'source.png' }]) {
    assert.throws(() => parseReadQueryArgs(legacy, caps), { code: 'INVALID_ARGS', message: /put paths and stages in query/u });
  }
});

test('virtual image leaves normalize accepted aliases and keep their resource owner', () => {
  const mount = embeddedResourceMount('deck.pptx', 'source.docx');
  const base = 'figures/1/';
  const root = resourceUri(mount, '');
  const canonical = base + 'image.png';
  const caps = resolveAdapterCaps({ readLimit: 40 });
  for (const leaf of ['image.png', 'image', 'image.jpg', 'image.gif', 'image.webp', 'preview.png', 'preview.jpg']) {
    const path = `${root}/${base}${leaf}`;
    const parsed = parseResourceUri(path);
    assert.equal(parsed.mount, mount);
    assert.equal(parsed.route, canonical);
    assert.equal(resourceUri(mount, base + leaf), `${root}/${canonical}`);
    assert.equal(parseResourceUri(path, { preferImage: true }).route, canonical);
    const image = compileQuery(path, { tool: 'read_image', caps });
    assert.equal(image.branches.length, 1);
    assert.equal(image.branches[0].path.text, path);
    assert.equal(image.branches[0].pages, undefined);
    assert.throws(() => compileQuery(path + ' | hidden', { tool: 'read_image', caps }), /read_image does not support hidden/u);
  }
  for (const route of ['figures/1/imageXpng', 'figures/1/image.png.png', 'body/paragraphs/image.png']) {
    assert.throws(() => parseResourceUri(`${root}/${route}`), { code: 'DOCUMENT_INVALID_URI' });
  }
});

test('embedded filenames and nested leaves cannot cross a path boundary', () => {
  const invalid = { code: 'DOCUMENT_INVALID_URI' };
  for (const name of ['', '.', '..', 'bad/folder', 'bad\\name', '\u0000', '\ud800']) {
    assert.throws(() => embeddedResourceMount('deck.pptx', name), invalid);
  }
  const twice = embeddedResourceMount(embeddedResourceMount('deck.pptx', 'one'), 'two');
  assert.throws(() => embeddedResourceMount(twice, 'three', 2), invalid);
  assert.equal(embeddedResourceMount(twice, 'three'), 'deck.pptx/embedded/one/embedded/two/embedded/three');
  const parsedThree = parseResourceUri('docio://deck/embedded/one/embedded/two/embedded/three/reading.txt');
  assert.equal(parsedThree.mount, 'deck/embedded/one/embedded/two/embedded/three');
  assert.equal(parsedThree.route, 'reading.txt');
  assert.equal(parseResourceUri('docio://deck/embedded/one//reading.txt').route, 'reading.txt');
  for (const path of [
    'deck%2Fpptx/reading.txt', 'deck/embedded//reading.txt', 'deck/embedded/%2e%2e/reading.txt',
    'deck/embedded/a%2Fb/reading.txt', 'deck/embedded/%5c/reading.txt', 'deck/embedded/%00/reading.txt',
    'deck/embedded/%/reading.txt', 'deck/embedded/one/%72eading.txt', 'deck/embedded/one/source.bin',
  ]) {
    assert.throws(() => parseResourceUri('docio://' + path), invalid, path);
  }
  assert.throws(() => resourceUri('deck.pptx', 'embedded/filename/reading.txt'), invalid);
});

test('the public read contract and continuation identify the full child root', () => {
  const parent = 'Financials.pptx';
  const mount = embeddedResourceMount(parent, 'Forecast (final).xlsx');
  const version = 2;
  const root = resourceUri(mount, '', version);
  const route = 'recalculated/sheets/1/reading.txt';
  const uri = resourceUri(mount, route, version);
  const source = { displayPath: 'C:/work/' + parent, format: 'xlsx', mount, locationKind: 'worksheet',
    version, versionRoot: root };
  const candidate = {
    source, root, route, resourceUri: uri, offset: 1, totalLines: 2,
    lines: [{ number: 1, text: 'Balance' }, { number: 2, text: '100' }],
    facts: { quality: 'not-verified', recalculated: true }, references: [], alerts: [],
  };
  const value = planWindow(candidate, { explicitLimit: 1, targetBytes: 16384, maxBytes: 16384 });
  assert.equal(assertDocioRead(value), value);
  assert.deepEqual(value.window.next, { file_path: uri, lines: '2-', limit: 1 });
  assert.throws(() => assertDocioRead({ ...value, root: resourceUri(parent, '') }), /root and route/);
  assert.throws(() => assertDocioRead({ ...value, source: { ...source, mount: parent } }), /mount do not match/);
  assert.throws(() => assertDocioRead({ ...value, source: { ...source, version: 1 } }), /version do not match/);
  assert.throws(() => assertDocioRead({ ...value, source: { ...source, versionRoot: resourceUri(mount, '', 1) } }), /version do not match/);
  for (const other of [resourceUri(embeddedResourceMount(parent, 'another.xlsx'), route, version), resourceUri(mount, route, 1)]) {
    assert.throws(() => assertDocioRead({ ...value, window: { ...value.window, next: { ...value.window.next, file_path: other } } }),
      /document continuation/);
  }
});

test('image queries route virtual leaves and ordinary files to read_image while read points images there', async t => {
  const { hostHarness, makePdf } = await import('./host-document-fixture.js');
  const { writeFile } = await import('node:fs/promises');
  const { join } = await import('node:path');
  const { default: sharp } = await import('sharp');
  const h = await hostHarness(t);
  const png = await sharp({
    create: { width: 32, height: 24, channels: 4, background: { r: 20, g: 120, b: 220, alpha: 1 } },
  }).png().toBuffer();
  await writeFile(join(h.directory, 'source.png'), png);
  await writeFile(join(h.directory, 'doc.pdf'), await makePdf(['One', 'Two']));
  assert.equal((await h.call('read', { query: 'doc.pdf | pages 1' })).isError, false);

  // A virtual image leaf becomes a rendered document-image item.
  const leaf = await h.call('read_image', { query: 'docio://doc.pdf/pages/1/image.png' });
  assert.equal(leaf.isError, false, JSON.stringify(leaf.error));
  assert.equal(leaf.value.kind, 'docio-image');
  assert.equal(leaf.value.images.length, 1);
  assert.equal(leaf.value.images[0].resourceUri, 'docio://doc.pdf/pages/1/image.png');

  // An ordinary image file keeps the host original-image result rather than a docio-image batch.
  const image = await h.call('read_image', { query: 'source.png' });
  assert.equal(image.isError, false, JSON.stringify(image.error));
  assert.equal(image.value.kind, undefined);
  assert.match(image.value.path, /source\.png$/u);

  // The read tool points both image forms at read_image with a copyable query.
  for (const query of ['docio://doc.pdf/pages/1/image.png', 'source.png']) {
    const result = await h.call('read', { query });
    assert.equal(result.isError, true, query);
    assert.equal(result.error.info.code, 'INVALID_ARGS', query);
    assert.match(result.error.message, /is an image.*read_image.*same query/u, query);
  }
});
