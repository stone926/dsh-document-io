import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { zipSync, strToU8 } from 'fflate';
import { DocumentService } from '../dist/document-service.js';
import { ResourcePayloads } from '../dist/resource-payloads.js';
import { hash } from '../dist/resource-registry.js';

async function setup(t) {
  const workspace = await mkdtemp(join(tmpdir(), 'ebook-text-bindings-'));
  const book = text => Buffer.from(zipSync({ mimetype: strToU8('application/epub+zip'),
    'META-INF/container.xml': strToU8('<container><rootfiles><rootfile full-path="book.opf"/></rootfiles></container>'),
    'book.opf': strToU8('<package><manifest><item id="a" href="a.xhtml" media-type="application/xhtml+xml"/><item id="b" href="b.xhtml" media-type="application/xhtml+xml"/></manifest><spine><itemref idref="a"/><itemref idref="b"/></spine></package>'),
    'a.xhtml': strToU8(`<h1>First</h1><p>${text}</p><a href="b.xhtml#target">Next</a><table><tr><td>Retained table</td></tr></table>`),
    'b.xhtml': strToU8('<p id="target">Second chapter</p>') }));
  let bytes = book('Stable reading');
  const source = { path: 'text.epub', identity: 'text', world: 'test', scope: 'test', stat: async () => ({ kind: 'file', version: hash(bytes), size: bytes.length }), open: async function* () { yield bytes; } };
  const service = new DocumentService({}, { workspace, officeWorker: { request: async () => { throw Error('Unexpected Office worker request'); }, dispose: async () => {} } });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  const args = { source, format: 'epub', workspace }, root = await service.readResource(args), registry = service.resources.registry;
  const uri = route => root.resourceUri.replace(/reading\.txt$/, route), state = await registry.load(root.source.mount), directory = await registry.directory(state.mount);
  return { service, registry, args, root, uri, state, directory, change: () => { bytes = book('Changed source'); } };
}

test('root, chapter and metadata reads use selected payloads while exports retain the full table state', async t => {
  const { service, registry, args, root, uri, directory, change } = await setup(t);
  const registration = JSON.parse(await readFile(join(directory, 'registry.json'))), loadPayload = ResourcePayloads.prototype.load;
  const load = registry.load.bind(registry), locked = registry.locked.bind(registry); let fullLoads = 0;
  registry.load = async () => { throw Error('Reading loaded every chapter'); };
  registry.locked = async () => { throw Error('Reading attempted to rewrite partial state'); };
  ResourcePayloads.prototype.load = async function (name, key) { assert.notEqual(name, registration.payload); return loadPayload.call(this, name, key); };
  try {
    const continued = await service.readResource({ ...args, resourceUri: root.resourceUri }); assert.deepEqual(continued, root);
    assert.deepEqual(await service.readResource(args), root);
    assert.equal((await service.readNavigation(args)).lines.length, root.totalLines);
    const chapter = await service.readResource({ ...args, resourceUri: uri('sections/2/reading.txt') }); assert.equal(chapter.lines[0].text, 'Second chapter');
    const evidence = await service.readResource({ ...args, resourceUri: uri('meta/sections/2/report.json') }); assert.ok(evidence.lines.some(line => line.text.includes('b.xhtml')));
    for (const route of ['reading.txt', 'sections/2/reading.txt', 'meta/sections/2/report.json']) assert.equal((await service.resolveResource({ uri: uri(route) })).format, 'epub');
    change(); assert.deepEqual((await service.readResource({ ...args, resourceUri: root.resourceUri })).lines, root.lines);
  } finally { registry.load = async (...args) => { fullLoads++; return load(...args); }; registry.locked = locked; ResourcePayloads.prototype.load = loadPayload; }
  const updated = await service.readResource(args); fullLoads = 0;
  const exported = await service.exportResource({ ...args, resourceUri: updated.resourceUri, exportFormat: 'markdown' });
  const markdown = exported.mainFiles.find(file => file.name === exported.main).data.toString();
  assert.ok(fullLoads > 0);
  assert.match(markdown, /<table>[\s\S]*?<td[^>]*>Retained table<\/td>[\s\S]*?<\/table>[\s\S]*Second chapter/u);
  assert.equal(markdown.split('Retained table').length - 1, 1);
});

test('selected root text requires its frozen resource digest even when all storage hashes are recomputed', async t => {
  const { registry, state, directory } = await setup(t), registration = JSON.parse(await readFile(join(directory, 'registry.json')));
  const index = JSON.parse(await readFile(join(directory, registration.ebookImages))), originalPointer = index.texts['reading.txt'];
  assert.deepEqual((await new ResourcePayloads(directory, registry.maxBytes).load(originalPointer.payload, originalPointer.key)), state.resources['reading.txt']);
  const changed = { ...state.resources['reading.txt'], lines: ['Forged reading'] };
  index.texts['reading.txt'] = { payload: await new ResourcePayloads(directory, registry.maxBytes).save(changed) };
  const bytes = Buffer.from(JSON.stringify(index)), name = `${hash(bytes)}.ebook-image-bindings.json`;
  await writeFile(join(directory, name), bytes); await writeFile(join(directory, 'registry.json'), JSON.stringify({ ...registration, ebookImages: name }));
  await assert.rejects(registry.loadText(state.alias, 'reading.txt'), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
});

test('repeated native-path ebook reads and exports do not republish an identical alias or registry', async t => {
  const { service, registry, args, root, directory, state } = await setup(t);
  const registryBefore = await readFile(join(directory, 'registry.json')), aliasPath = join(registry.root, `alias-${hash(state.alias)}.json`), aliasBefore = await readFile(aliasPath);
  registry.locked = async () => { throw Error('An unchanged alias rewrote the complete book state'); };
  const again = await service.readResource(args); assert.deepEqual(again, root);
  const exported = await service.exportResource({ ...args, exportFormat: 'text' });
  assert.match(exported.mainFiles.find(file => file.name === exported.main).data.toString(), /Stable reading/);
  assert.deepEqual(await readFile(join(directory, 'registry.json')), registryBefore);
  assert.deepEqual(await readFile(aliasPath), aliasBefore);
  registry.aliasLocked = async () => { throw Error('An unchanged alias took the workspace alias lock'); };
  for (const code of ['DOCUMENT_SOURCE_CHANGED', 'ENOENT']) {
    let validated = 0;
    await assert.rejects(registry.assignAlias(state, async () => { validated++; throw Object.assign(Error('Changed source'), { code }); }), { code });
    assert.equal(validated, 1, 'Source disappearance is not mistaken for an absent alias file');
  }
  let validated = 0;
  assert.equal(await registry.assignAlias(state, async () => { validated++; }), state);
  assert.equal(validated, 1);
  assert.deepEqual(await readFile(aliasPath), aliasBefore);
});

test('a hash-valid earlier reading recipe expires explicitly before the new text-index shape is required', async t => {
  const { service, args, root, directory } = await setup(t), registration = JSON.parse(await readFile(join(directory, 'registry.json')));
  const index = JSON.parse(await readFile(join(directory, registration.ebookImages)));
  delete index.texts; index.header.recipe.version = 'ebook-reading-v4';
  const bytes = Buffer.from(JSON.stringify(index)), name = `${hash(bytes)}.ebook-image-bindings.json`;
  await writeFile(join(directory, name), bytes); await writeFile(join(directory, 'registry.json'), JSON.stringify({ ...registration, ebookImages: name }));
  assert.equal((await service.resolveResource({ uri: root.resourceUri })).sourcePath, args.source.path);
  await assert.rejects(service.readResource({ ...args, resourceUri: root.resourceUri }), { code: 'DOCUMENT_RESOURCE_RECIPE_CHANGED' });
});

test('ebook reading replaces unmapped PUA with [unknown symbol] markers and preserves literal CJK compatibility characters and Kangxi radicals', async t => {
  const workspace = await mkdtemp(join(tmpdir(), 'ebook-pua-cjk-'));
  const bytes = Buffer.from(zipSync({
    mimetype: strToU8('application/epub+zip'),
    'META-INF/container.xml': strToU8('<container><rootfiles><rootfile full-path="book.opf"/></rootfiles></container>'),
    'book.opf': strToU8('<package><manifest><item id="a" href="a.xhtml" media-type="application/xhtml+xml"/></manifest><spine><itemref idref="a"/></spine></package>'),
    'a.xhtml': strToU8('<p>缺字摘⾃ ⾃ 塚</p>'),
  }));
  const source = { path: 'pua.epub', identity: 'pua', world: 'test', scope: 'test', stat: async () => ({ kind: 'file', version: hash(bytes), size: bytes.length }), open: async function* () { yield bytes; } };
  const service = new DocumentService({}, { workspace, officeWorker: { request: async () => { throw Error('Unexpected Office worker request'); }, dispose: async () => {} } });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  const root = await service.readResource({ source, format: 'epub', workspace });
  assert.ok(root.lines.some(line => line.text.includes('缺字[unknown symbol]摘⾃ ⾃ 塚')));
  assert.ok(root.alerts.some(alert => alert.code === 'SYMBOL_PUA_UNMAPPED'));
});

