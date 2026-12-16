import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import sharp from 'sharp';
import { zipSync, strToU8 } from 'fflate';
import { ResourceRegistry, hash } from '../dist/resource-registry.js';
import { ResourcePayloads } from '../dist/resource-payloads.js';
import { DocumentService } from '../dist/document-service.js';
import { EBOOK_TEXT_BINDING_VERSION } from '../dist/ebook/ebook-image-cache.js';
import { DEFAULT_RECOVERY_MODE, RECOVERY_POLICY_VERSION } from '../dist/recovery-policy.js';

const route = 'figures/1/image.png';
async function png(color = '#123456') { return sharp({ create: { width: 3, height: 2, channels: 3, background: color } }).png().toBuffer(); }
async function registryFixture(t) {
  const workspace = await mkdtemp(join(tmpdir(), 'ebook-image-cache-')); t.after(() => rm(workspace, { recursive: true, force: true }));
  const registry = new ResourceRegistry(workspace, 16 << 20), image = await png(), sourceBytes = Buffer.from('immutable ebook source');
  const source = { sourcePath: 'book.epub', sourceIdentity: 'book', sourceHash: hash(sourceBytes), scope: 'test', world: 'image-cache' };
  let state = await registry.findOrCreate(hash('image-cache'), source, 'epub', {
    version: EBOOK_TEXT_BINDING_VERSION, recoveryMode: DEFAULT_RECOVERY_MODE, recoveryPolicyVersion: RECOVERY_POLICY_VERSION,
    selection: null, lineWidth: 4096, renderDpi: 0, officeInputPolicy: 'source-content-1', grid: {}, backend: 'test-fingerprint', intent: 'text',
  }, sourceBytes);
  state = await registry.assignAlias(state, async () => {});
  const original = await registry.putBytes(state, image, 'png');
  state = await registry.locked(state.mount, current => {
    registry.publish(current, route, { type: 'image', selection: 'embedded image', evidenceKind: 'embedded-asset', metadata: { width: 3, height: 2 }, ebookSource: { artifact: original, sha256: hash(image), dependencies: [] } });
    current.journal.lines = Array.from({ length: 10000 }, (_, i) => `Large unrelated reading ${i}`);
    return current;
  });
  return { registry, state, image, workspace, sourceBytes, directory: await registry.directory(state.mount) };
}

test('ebook image binding reads hash-pinned header and selected recipe without loading the reading payload', async t => {
  const { registry, state, directory } = await registryFixture(t), load = ResourcePayloads.prototype.load;
  const root = JSON.parse(await readFile(join(directory, 'registry.json'))).payload;
  ResourcePayloads.prototype.load = async function (name, key) {
    assert.notEqual(name, root, 'An image must not load the whole book payload');
    return load.call(this, name, key);
  };
  try {
    const selected = await registry.loadImage(state.alias, route);
    assert.deepEqual(Object.keys(selected.resources), [route]);
    assert.deepEqual(selected.resources[route], state.resources[route]); assert.deepEqual(selected.source, state.source);
  } finally { ResourcePayloads.prototype.load = load; }
  const registration = JSON.parse(await readFile(join(directory, 'registry.json'))), original = await readFile(join(directory, registration.ebookImages));
  await writeFile(join(directory, registration.ebookImages), original.toString().replace('ebook-image-bindings-v1', 'ebook-image-bindings-v2'));
  await assert.rejects(registry.loadImage(state.alias, route), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
});

test('ebook image materialization is atomic and leaves its published recipe and registry pointer immutable', async t => {
  const { registry, state, directory, image } = await registryFixture(t), recipe = state.resources[route], before = await readFile(join(directory, 'registry.json'));
  await Promise.all([1, 2].map(() => registry.publishEbookImage(state, recipe, 'test-fingerprint', image, async () => {})));
  const saved = await registry.loadEbookImage(state, recipe, 'test-fingerprint'); assert.deepEqual(saved.image, image);
  assert.deepEqual(await readFile(join(directory, 'registry.json')), before);
  assert.deepEqual((await registry.loadImage(state.alias, route)).resources[route], recipe);
  assert.equal(recipe.artifact, undefined); assert.equal(recipe.imageHash, undefined);
  await assert.rejects(registry.publishEbookImage(state, recipe, 'test-fingerprint', await png('red'), async () => {}), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  assert.deepEqual((await registry.loadEbookImage(state, recipe, 'test-fingerprint')).image, image);
  const corrupt = Buffer.from(image); corrupt[corrupt.length - 1] ^= 1; await writeFile(join(directory, saved.artifact), corrupt);
  await assert.rejects(registry.loadEbookImage(state, recipe, 'test-fingerprint'), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
});

test('public preview rechecks the stored original before serving the saved PNG', async t => {
  const { registry, state, image, workspace, sourceBytes, directory } = await registryFixture(t), recipe = state.resources[route];
  await registry.publishEbookImage(state, recipe, state.recipe.backend, image, async () => {});
  const source = { path: state.source.sourcePath, identity: state.source.sourceIdentity, world: state.source.world, scope: state.source.scope,
    stat: async () => ({ kind: 'file', version: hash(sourceBytes), size: sourceBytes.length }), open: async function* () { yield sourceBytes; } };
  const service = new DocumentService({}, { workspace, officeWorker: { request: async () => { throw Error('Unexpected Office worker request'); }, dispose: async () => {} } });
  t.after(() => service.close());
  const args = { source, format: 'epub', workspace, resourceUri: registry.uri(state.mount, route) };
  service.resources.backendIdentity = async () => { throw Error('Saved PNG unexpectedly required the original backend'); };
  assert.deepEqual((await service.renderResource(args)).image, image);
  await rm(join(directory, recipe.ebookSource.artifact));
  await assert.rejects(service.renderResource(args), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
});

test('cancelled and changed-source image jobs cannot publish a materialization pointer', async t => {
  const { registry, state, directory, image } = await registryFixture(t), recipe = state.resources[route], controller = new AbortController();
  let checks = 0;
  await assert.rejects(registry.publishEbookImage(state, recipe, 'cancelled', image, async () => { if (++checks === 2) controller.abort(); }, 1 << 20, controller.signal), { code: 'FS_ABORTED' });
  assert.equal((await readdir(directory)).filter(name => /^ebook-image-[a-f0-9]{64}\.json$/.test(name)).length, 0);
  checks = 0;
  await assert.rejects(registry.publishEbookImage(state, recipe, 'changed', image, async () => { if (++checks === 2) throw Object.assign(new Error('source changed'), { code: 'DOCUMENT_RESOURCE_SOURCE_CHANGED' }); }), { code: 'DOCUMENT_RESOURCE_SOURCE_CHANGED' });
  assert.equal((await readdir(directory)).filter(name => /^ebook-image-[a-f0-9]{64}\.json$/.test(name)).length, 0);
});

function book(image, text = 'Reading body', secondImage, extra = '') {
  return Buffer.from(zipSync({ mimetype: strToU8('application/epub+zip'), 'META-INF/container.xml': strToU8('<container><rootfiles><rootfile full-path="book.opf"/></rootfiles></container>'), 'book.opf': strToU8('<package><metadata><title>Image cache fixture</title></metadata><manifest><item id="body" href="body.xhtml" media-type="application/xhtml+xml"/></manifest><spine><itemref idref="body"/></spine></package>'), 'body.xhtml': strToU8(`<html><body><p>${text}</p><img src="image.png"/>${secondImage ? '<img src="second.png"/>' : ''}${extra}</body></html>`), 'image.png': [image, { level: 6 }], ...(secondImage ? { 'second.png': [secondImage, { level: 0 }] } : {}) }));
}

test('ebook attachment reads reproduce source JPEG bytes after restart while PNG export converts the same reference', async t => {
  const workspace = await mkdtemp(join(tmpdir(), 'ebook-original-attachment-'));
  const jpeg = await sharp({ create: { width: 3, height: 5, channels: 3, background: '#123456' } }).jpeg().withMetadata({ orientation: 6 }).toBuffer();
  const bytes = book(jpeg), source = {
    path: 'book.epub', identity: 'ebook-original-attachment', scope: 'test', world: 'test',
    stat: async () => ({ kind: 'file', version: hash(bytes), size: bytes.length }), open: async function* () { yield bytes; },
  };
  const worker = { request: async () => { throw Error('Unexpected Office worker request'); }, dispose: async () => {} };
  let service = new DocumentService({}, { workspace, officeWorker: worker });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  const args = { source, format: 'epub', workspace }, root = await service.readResource(args);
  const resourceUri = root.references.find(reference => reference.kind === 'image' && reference.status === 'available')?.uri;
  assert.ok(resourceUri);
  await service.close();
  service = new DocumentService({}, { workspace, officeWorker: worker });
  let conversions = 0;
  const normalize = service.renderEbookAsset.bind(service);
  service.renderEbookAsset = (...params) => { conversions++; return normalize(...params); };
  const resource = { ...args, resourceUri };
  const first = await service.renderResource({ ...resource, imageOutput: 'attachment' });
  assert.equal(first.mimeType, 'image/jpeg');
  assert.deepEqual([first.width, first.height], [5, 3]);
  assert.deepEqual(first.image, jpeg);
  assert.equal(conversions, 0);
  const output = await service.exportResource({ ...resource, exportFormat: 'png' });
  const file = output.mainFiles.find(file => file.name === 'image.png');
  assert.deepEqual(file.data.subarray(0, 8), Buffer.from('89504e470d0a1a0a', 'hex'));
  assert.deepEqual([file.width, file.height], [5, 3]);
  assert.equal(conversions, 1);
  const second = await service.renderResource({ ...resource, imageOutput: 'attachment' });
  assert.equal(second.mimeType, 'image/jpeg');
  assert.deepEqual(second.image, jpeg);
  assert.equal(conversions, 1);
  const pngOnly = await service.renderResource({ ...resource, imageOutput: 'attachment', imageLimits: { mediaTypes: ['image/png'] } });
  assert.equal(pngOnly.mimeType, 'image/png');
  assert.deepEqual(pngOnly.image, file.data);
  assert.equal(conversions, 1);
  const registry = service.resources.registry, binding = await registry.loadImage(root.source.mount, route);
  const snapshot = join(await registry.directory(binding.mount), 'source.bin'), corrupt = await readFile(snapshot);
  corrupt[binding.resources[route].ebookSource.range.offset] ^= 1;
  await writeFile(snapshot, corrupt);
  await assert.rejects(service.renderResource({ ...resource, imageOutput: 'attachment' }), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
});

test('public image reads reuse normalized bytes and recheck source/original evidence without any whole-state load or save', async t => {
  const workspace = await mkdtemp(join(tmpdir(), 'ebook-public-image-cache-')); const image = await png(); let bytes = book(image, 'Reading body', await png('red'));
  const source = { path: 'book.epub', identity: 'public-image-cache', scope: 'test', world: 'test', stat: async () => ({ kind: 'file', version: hash(bytes), size: bytes.length }), open: async function* () { yield bytes; } };
  const service = new DocumentService({}, { workspace, officeWorker: { request: async () => { throw Error('Unexpected Office worker request'); }, dispose: async () => {} } });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  const args = { source, format: 'epub', workspace }, root = await service.readResource(args), uri = root.resourceUri.replace(/reading\.txt$/, route), registry = service.resources.registry;
  const originalRender = service.renderEbookAsset.bind(service); let renders = 0;
  service.renderEbookAsset = async (...args) => { renders++; return originalRender(...args); };
  const load = registry.load.bind(registry), locked = registry.locked.bind(registry), read = registry.bytes.bind(registry);
  registry.load = async () => { throw Error('Image bound through full registry'); }; registry.locked = async () => { throw Error('Image rewrote full registry'); };
  registry.bytes = async (state, name, ...options) => { assert.notEqual(name, 'source.bin'); return read(state, name, ...options); };
  const first = await service.renderResource({ ...args, resourceUri: uri }), second = await service.renderResource({ ...args, resourceUri: uri });
  assert.deepEqual(first.image, second.image); assert.equal(renders, 1);
  assert.equal((await service.resolveResource({ uri })).format, 'epub');
  const health = service.resources.backendIdentity.bind(service.resources);
  service.resources.backendIdentity = async () => 'upgraded-implementation';
  assert.deepEqual((await service.renderResource({ ...args, resourceUri: uri })).image, first.image);
  await assert.rejects(service.renderResource({ ...args, resourceUri: uri.replace('/figures/1/', '/figures/2/') }), { code: 'DOCUMENT_RESOURCE_RECIPE_CHANGED' });
  assert.equal(renders, 1); service.resources.backendIdentity = health;
  const binding = await registry.loadImage(root.source.mount, route), directory = await registry.directory(binding.mount);
  const inputs = binding.resources[route].ebookSource;
  assert.equal(inputs.range.method, 8); assert.equal(inputs.sha256, hash(image)); assert.equal(inputs.artifact, undefined);
  const secondRoute = route.replace('/1/', '/2/');
  assert.equal((await registry.loadImage(root.source.mount, secondRoute)).resources[secondRoute].ebookSource.range.method, 0);
  assert.deepEqual((await readdir(directory)).filter(name => name.endsWith('.bin')), ['source.bin']);
  for (const sourceOverride of [{ ...source, identity: 'other-document' }, { ...source, world: 'other-world' }]) {
    await assert.rejects(service.renderResource({ ...args, source: sourceOverride, resourceUri: uri }), { code: 'DOCUMENT_RESOURCE_ACCESS_DENIED' });
  }
  const archivedPayload = await readFile(join(directory, 'source.bin'));
  const tampered = Buffer.from(archivedPayload);
  tampered[inputs.range.offset] ^= 1; await writeFile(join(directory, 'source.bin'), tampered);
  await assert.rejects(service.renderResource({ ...args, resourceUri: uri }), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  await writeFile(join(directory, 'source.bin'), archivedPayload);
  registry.load = load; registry.locked = locked; registry.bytes = read;
  bytes = book(image, 'Changed source body');
  const aliasImage = registry.uri(binding.mount, route);
  await assert.rejects(service.renderResource({ ...args, resourceUri: aliasImage, expectedResourceMount: binding.mount }), { code: 'DOCUMENT_RESOURCE_SOURCE_CHANGED' });
  const archived = await service.renderResource({ ...args, resourceUri: uri, expectedResourceMount: binding.mount });
  assert.equal(archived.resourceUri, uri);
  assert.deepEqual(archived.image, first.image);
  const archivedLazy = await service.renderResource({ ...args, resourceUri: `${root.root}/${secondRoute}` });
  assert.equal(archivedLazy.source.version, root.source.version);
  const refreshed = await service.renderResource({ ...args, resourceUri: aliasImage });
  assert.deepEqual(refreshed.image, first.image);
  assert.equal(refreshed.source.version, root.source.version + 1);
  assert.notEqual((await registry.loadImage(root.source.mount, route)).mount, binding.mount);
  await assert.rejects(service.renderResource({ ...args, resourceUri: aliasImage, expectedResourceMount: binding.mount }), { code: 'DOCUMENT_RESOURCE_SOURCE_CHANGED' });
});

test('inline SVG and data-URI images preserve exact original evidence with native dependencies and offline export', async t => {
  const workspace = await mkdtemp(join(tmpdir(), 'ebook-inline-image-cache-'));
  const image = await png(), inline = await png('red');
  const svg = '<svg xmlns="http://www.w3.org/2000/svg" width="3" height="2"><image href="image.png" width="3" height="2"></image></svg>';
  const bytes = book(image, 'Reading body', undefined, `<img src="data:image/png;base64,${inline.toString('base64')}">${svg}`);
  const source = { path: 'inline.epub', identity: 'inline-image-cache', world: 'test', scope: 'test', stat: async () => ({ kind: 'file', version: hash(bytes), size: bytes.length }), open: async function* () { yield bytes; } };
  const service = new DocumentService({}, { workspace, officeWorker: { request: async () => { throw Error('Unexpected Office worker request'); }, dispose: async () => {} } });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  const args = { source, format: 'epub', workspace }, root = await service.readResource(args), registry = service.resources.registry;
  const inlineRoute = route.replace('/1/', '/2/'), svgRoute = route.replace('/1/', '/3/');
  const inlineState = await registry.loadImage(root.source.mount, inlineRoute), svgState = await registry.loadImage(root.source.mount, svgRoute);
  const inlineInput = inlineState.resources[inlineRoute].ebookSource, svgInput = svgState.resources[svgRoute].ebookSource;
  assert.equal(inlineInput.artifact, `${hash(inline)}.bin`); assert.equal(inlineInput.range, undefined);
  const svgBytes = await registry.bytes(svgState, svgInput.artifact);
  assert.deepEqual(svgBytes, Buffer.from(svg)); assert.equal(svgInput.sha256, hash(svgBytes));
  assert.equal(svgInput.dependencies[0].artifact, undefined); assert.equal(svgInput.dependencies[0].range.kind, 'epub');
  assert.equal(svgInput.dependencies[0].sha256, hash(image));
  const directory = await registry.directory(svgState.mount);
  assert.deepEqual((await readdir(directory)).filter(name => name.endsWith('.bin')).sort(), [inlineInput.artifact, svgInput.artifact, 'source.bin'].sort());
  const uri = `${root.root}/${svgRoute}`;
  const preview = await service.renderResource({ ...args, resourceUri: uri, imageOutput: 'attachment' });
  assert.deepEqual(await sharp(preview.image).removeAlpha().raw().toBuffer(), await sharp(image).raw().toBuffer());
  assert.deepEqual((await service.renderResource({ ...args, resourceUri: uri })).image, preview.image);
  const html = await service.exportResource({ ...args, exportFormat: 'html' });
  for (const original of [image, inline]) assert.deepEqual(html.assetFiles.find(file => file.name === `${hash(original)}.png`).data, original);
  const evidence = await service.exportResource({ ...args, exportFormat: 'json' });
  assert.equal(JSON.parse(evidence.mainFiles.find(file => file.name === evidence.main).data).metadata.sourceSha256, hash(bytes));
  assert.deepEqual(await readFile(join(directory, 'source.bin')), bytes);
  const tampered = Buffer.from(bytes); tampered[svgInput.dependencies[0].range.offset] ^= 1;
  await writeFile(join(directory, 'source.bin'), tampered);
  await assert.rejects(service.renderResource({ ...args, resourceUri: uri }), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
});

test('a source changed during public image normalization is rejected before a result pointer is published', async t => {
  const workspace = await mkdtemp(join(tmpdir(), 'ebook-image-source-race-')), image = await png(); let bytes = book(image);
  const source = { path: 'race.epub', identity: 'source-race', world: 'test', scope: 'test', stat: async () => ({ kind: 'file', version: hash(bytes), size: bytes.length }), open: async function* () { yield bytes; } };
  const service = new DocumentService({}, { workspace, officeWorker: { request: async () => { throw Error('Unexpected Office worker request'); }, dispose: async () => {} } }); t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  const args = { source, format: 'epub', workspace }, root = await service.readResource(args), uri = root.resourceUri.replace(/reading\.txt$/, route), render = service.renderEbookAsset.bind(service);
  service.renderEbookAsset = async (...args) => { const result = await render(...args); bytes = book(image, 'Changed while normalizing'); return result; };
  await assert.rejects(service.renderResource({ ...args, resourceUri: uri }), { code: 'DOCUMENT_RESOURCE_SOURCE_CHANGED' });
  const binding = await service.resources.registry.loadImage(root.source.mount, route), directory = await service.resources.registry.directory(binding.mount);
  assert.equal((await readdir(directory)).filter(name => /^ebook-image-[a-f0-9]{64}\.json$/.test(name)).length, 0);
});

test('repeated ebook images bundle figure metadata into one evidence store and report unique visual asset counts', async t => {
  const workspace = await mkdtemp(join(tmpdir(), 'ebook-image-dedup-'));
  const first = await png([10, 20, 30, 255]), second = await png([200, 100, 50, 255]);
  const extra = Array.from({ length: 8 }, () => '<img src="image.png">').join('')
    + `<img src="data:image/png;base64,${second.toString('base64')}">`;
  const bytes = book(first, 'Repeated icon body', undefined, extra);
  const source = { path: 'dedup.epub', identity: 'ebook-dedup', world: 'test', scope: 'test', stat: async () => ({ kind: 'file', version: hash(bytes), size: bytes.length }), open: async function* () { yield bytes; } };
  const service = new DocumentService({}, { workspace, officeWorker: { request: async () => { throw Error('Unexpected Office worker request'); }, dispose: async () => {} } });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  const args = { source, format: 'epub', workspace };
  const root = await service.readResource(args);
  assert.equal(root.facts.visualOnlyObjectCount, 10);
  assert.equal(root.facts.uniqueVisualObjectCount, 2);
  const meta1 = await service.readResource({ ...args, resourceUri: `${root.root}/meta/figures/1/record.json` });
  const meta10 = await service.readResource({ ...args, resourceUri: `${root.root}/meta/figures/10/record.json` });
  assert.equal(JSON.parse(meta1.lines.map(line => line.text).join('\n')).index, 1);
  assert.equal(JSON.parse(meta10.lines.map(line => line.text).join('\n')).index, 10);
  const exported = await service.exportResource({ ...args, resourceUri: `${root.root}/meta/figures/10/record.json`, exportFormat: 'json' });
  assert.equal(JSON.parse(Buffer.from(exported.mainFiles[0].data).toString('utf8')).index, 10);
});
