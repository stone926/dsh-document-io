import assert from 'node:assert/strict';
import test from 'node:test';
import { assertDocioRead } from '../dist/contracts.js';
import { parseReadRequest } from '../dist/host/request.js';
import { planWindow } from '../dist/presentation/window.js';
import { embeddedResourceMount, isEmbeddedResourceMount, parseResourceUri, resourceUri, VERSION_HISTORY_ROUTE } from '../dist/resource-uri.js';

test('version addresses accept canonical positive safe integers after the complete document mount', () => {
  const mount = embeddedResourceMount('deck.pptx', 'chart data.xlsx');
  const root = 'docio://deck.pptx/embedded/chart%20data.xlsx/versions/42/';
  assert.equal(resourceUri(mount, '', 42), root);
  assert.deepEqual(parseResourceUri(root), { mount, route: 'reading.txt', version: 42 });
  assert.deepEqual(parseResourceUri(root + 'sheets/s1/reading.txt'), { mount, route: 'sheets/s1/reading.txt', version: 42 });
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
    assert.deepEqual(parseResourceUri(uri), { mount, route: VERSION_HISTORY_ROUTE });
    assert.deepEqual(parseResourceUri(uri + '/'), { mount, route: VERSION_HISTORY_ROUTE });
    assert.throws(() => parseResourceUri(uri + '//'), { code: 'DOCUMENT_INVALID_URI' });
    assert.throws(() => parseResourceUri(uri + '/1/versions'), { code: 'DOCUMENT_INVALID_URI' });
    assert.throws(() => resourceUri(mount, VERSION_HISTORY_ROUTE, 1), { code: 'DOCUMENT_INVALID_URI' });
  }
});

test('embedded Office roots preserve original filenames and encode each mount segment once', () => {
  const parent = '报告 #1%.pptx';
  const deck = embeddedResourceMount(parent, '.embedded deck');
  const mount = embeddedResourceMount(deck, '原稿 %2F?#😀');
  const root = 'docio://报告%20%231%25.pptx/embedded/.embedded%20deck/embedded/原稿%20%252F%3F%23😀/';
  assert.equal(resourceUri(mount, ''), root);
  assert.equal(resourceUri(mount, 'reading.txt'), root.slice(0, -1));
  assert.equal(isEmbeddedResourceMount(parent), false);
  assert.equal(isEmbeddedResourceMount(mount), true);
  for (const uri of [root, root.slice(0, -1), root + 'reading.txt']) {
    assert.deepEqual(parseResourceUri(uri), { mount, route: 'reading.txt' });
  }
  const cell = 'sheets/s1/cells/B2.json';
  assert.equal(resourceUri(mount, cell), root + cell);
  assert.deepEqual(parseResourceUri(root + 'recalculated/' + cell), { mount, route: 'recalculated/' + cell });
  assert.throws(() => parseResourceUri(root + cell + '?recalculate=true'), { code: 'DOCUMENT_INVALID_URI' });
  const ordinary = embeddedResourceMount(parent, 'embedded');
  assert.deepEqual(parseResourceUri(resourceUri(ordinary, 'body/paragraphs/1/reading.txt')), {
    mount: ordinary, route: 'body/paragraphs/1/reading.txt',
  });
});

test('a bare top-level presentation URI selects the explicit reading route', () => {
  const mount = 'deck.pptx';
  const root = 'docio://deck.pptx';
  assert.deepEqual(parseResourceUri(root), parseResourceUri(root + '/reading.txt'));
  assert.equal(resourceUri(mount, 'reading.txt'), root + '/reading.txt');
});

test('a bare embedded document uses its reading leaf even if the supplied name looks like an image', () => {
  const resource = 'docio://deck.pptx/embedded/source.png';
  const caps = { readLimit: 40 };
  for (const address of [resource, resource + '/', resource + '/reading.txt']) {
    assert.equal(parseReadRequest({ file_path: address, limit: 1 }, caps).kind, 'document-text');
    assert.equal(parseReadRequest({ file_path: address, pattern: 'title' }, caps).kind, 'document-search');
  }
  assert.equal(parseReadRequest({ file_path: resource + '/body/figures/1/image.png' }, caps).kind, 'document-image');
  assert.equal(parseReadRequest({ file_path: 'source.png' }, caps).kind, 'ordinary-image');
});

test('virtual image leaves normalize accepted aliases and keep their resource owner', () => {
  const mount = embeddedResourceMount('deck.pptx', 'source.docx');
  const base = 'body/pictures/1/';
  const root = resourceUri(mount, '');
  const canonical = base + 'image.png';
  for (const leaf of ['image.png', 'image', 'image.jpg', 'image.gif', 'image.webp', 'preview.png', 'preview.jpg']) {
    const path = root + base + leaf;
    assert.deepEqual(parseResourceUri(path), { mount, route: canonical });
    assert.equal(resourceUri(mount, base + leaf), root + canonical);
    assert.equal(parseReadRequest({ file_path: path }, { readLimit: 40 }).kind, 'document-image');
  }
  for (const route of ['body/pictures/1/imageXpng', 'body/pictures/1/image.png.png', 'body/paragraphs/image.png']) {
    assert.throws(() => parseResourceUri(root + route), { code: 'DOCUMENT_INVALID_URI' });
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
  assert.deepEqual(parseResourceUri('docio://deck/embedded/one/embedded/two/embedded/three/reading.txt'), {
    mount: 'deck/embedded/one/embedded/two/embedded/three',
    route: 'reading.txt',
  });
  for (const path of [
    'deck%2Fpptx/reading.txt', 'deck/embedded', 'deck/embedded//reading.txt', 'deck/embedded/%2e%2e/reading.txt',
    'deck/embedded/a%2Fb/reading.txt', 'deck/embedded/%5c/reading.txt', 'deck/embedded/%00/reading.txt',
    'deck/embedded/%/reading.txt', 'deck/embedded/one/%72eading.txt', 'deck/embedded/one/source.bin',
    'deck/embedded/one//reading.txt',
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
  const route = 'recalculated/sheets/s1/reading.txt';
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
  assert.deepEqual(value.window.next, { file_path: uri, offset: 2 });
  assert.throws(() => assertDocioRead({ ...value, root: resourceUri(parent, '') }), /root and route/);
  assert.throws(() => assertDocioRead({ ...value, source: { ...source, mount: parent } }), /mount do not match/);
  assert.throws(() => assertDocioRead({ ...value, source: { ...source, version: 1 } }), /version do not match/);
  assert.throws(() => assertDocioRead({ ...value, source: { ...source, versionRoot: resourceUri(mount, '', 1) } }), /version do not match/);
  for (const other of [resourceUri(embeddedResourceMount(parent, 'another.xlsx'), route, version), resourceUri(mount, route, 1)]) {
    assert.throws(() => assertDocioRead({ ...value, window: { ...value.window, next: { ...value.window.next, file_path: other } } }),
      /document continuation/);
  }
});
