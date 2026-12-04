import assert from 'node:assert/strict';
import { mkdtemp, open, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import sharp from 'sharp';
import { DocumentService } from '../dist/document-service.js';
import { docx, R } from './word-docx-fixture.js';

test('a large DOCX window authenticates only its packed blocks and keeps its cursor after graph discovery', async t => {
  const workspace = await mkdtemp(join(tmpdir(), 'word-body-window-'));
  const service = new DocumentService({ maxLineChars: 2000, maxViewBytes: 65536 }, { workspace });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  const expected = Array.from({ length: 1500 }, (_, i) => `词条 ${i + 1} ${'辞'.repeat(245)}`);
  const bytes = docx(expected.map(line => '<x:p><x:r><x:t>' + line + '</x:t></x:r></x:p>').join(''));
  const source = { path: 'large.docx', identity: 'large-test', version: '1',
    stat: async () => ({ version: '1', kind: 'file', size: bytes.length }), open: async function* () { yield bytes; } };
  const args = { source, format: 'docx', limit: 3 };
  const { resources } = service;
  const bound = await resources.bind({ ...args, intent: 'text' });
  const root = await resources.read(args);
  assert.deepEqual(root.lines.map(line => line.text), expected.slice(0, 3));
  const state = await resources.registry.load(bound.state.mount);
  assert.equal(state.word.graphArtifact, undefined);
  await assert.rejects(resources.readNavigation(args), { code: 'DOCUMENT_TOO_LARGE' });
  const manifest = JSON.parse((await resources.registry.bytes(state, state.word.bodyIndex)).toString());
  assert.equal(new Set(manifest.index.chunks.map(chunk => chunk.range.file)).size, 1);
  assert.ok(manifest.index.chunks.length > 3);
  const graphState = await resources.word.ensureGraph(bound);
  assert.ok(graphState.word.graphArtifact);
  assert.equal(graphState.word.metadataQuality.graphArtifact, graphState.word.graphArtifact);
  const leaf = { ...args, resourceUri: resources.registry.uri(state.mount, 'reading.txt'), cursor: root.cursor };
  const directory = await resources.registry.directory(state.mount);
  const last = manifest.index.chunks.at(-1).range;
  const handle = await open(join(directory, last.file), 'r+');
  try {
    const original = Buffer.alloc(1);
    await handle.read(original, 0, 1, last.offset);
    await handle.write(Buffer.from([original[0] ^ 1]), 0, 1, last.offset);
  } finally { await handle.close(); }
  const next = await resources.read({ ...leaf, offset: 4 });
  assert.equal(next.cursor, root.cursor);
  assert.deepEqual(next.lines.map(line => line.text), expected.slice(3, 6));
  await assert.rejects(resources.read({ ...leaf, offset: expected.length }), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });

  const other = { ...args, source: { ...source, path: 'metadata-first.docx', identity: 'metadata-first' } };
  const registered = await resources.bind({ ...other, intent: 'text' });
  await resources.read({ ...other, resourceUri: resources.registry.uri(registered.state.mount, 'meta.json') });
  const metadata = await resources.registry.load(registered.state.mount);
  assert.equal(metadata.word.metadataQuality.graphArtifact, metadata.word.graphArtifact);
  assert.equal(metadata.word.projections['reading.txt'], undefined);
  const deep = await resources.read({ ...other, offset: 1499 });
  assert.deepEqual(deep.lines.map(line => line.text), expected.slice(1498));
  assert.ok((await resources.registry.load(registered.state.mount)).word.bodyIndex);
});

test('an advertised DOCX body preview uses the stored package plan before full graph discovery', async t => {
  const workspace = await mkdtemp(join(tmpdir(), 'word-body-preview-'));
  const service = new DocumentService({ maxLineChars: 2000 }, { workspace });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  const png = await sharp({ create: { width: 10, height: 8, channels: 3, background: 'red' } }).png().toBuffer();
  const picture = `<w:p><w:r><w:drawing><a:blipFill><a:blip r:embed="media"/></a:blipFill></w:drawing></w:r></w:p>`;
  const paragraphs = Array.from({ length: 4500 }, (_, index) =>
    `<w:p><w:r><w:t>词条 ${index + 1} ${'辞'.repeat(100)}</w:t></w:r></w:p>`);
  const bytes = docx(picture + paragraphs.join('') + picture, {
    extra: { 'word/media/picture.png': png }, rels: [['media', R + 'image', 'media/picture.png']],
  });
  const source = { path: 'pictures.docx', identity: 'large-pictures', version: '1',
    stat: async () => ({ version: '1', kind: 'file', size: bytes.length }), open: async function* () { yield bytes; } };
  const args = { source, format: 'docx' }, { resources } = service;
  const bound = await resources.bind({ ...args, intent: 'text' });
  const first = await resources.read({ ...args, limit: 1 });
  const second = await resources.read({ ...args, offset: 4502, limit: 1 });
  const routes = [first, second].map(view => view.references.find(ref => ref.kind === 'image')?.uri);
  assert.deepEqual(routes, [1, 2].map(index => resources.registry.uri(bound.state.mount, `body/pictures/${index}/preview.png`)));
  for (const resourceUri of routes) {
    const result = await service.renderResource({ ...args, resourceUri, imageOutput: 'attachment' });
    assert.equal(result.mimeType, 'image/png');
    assert.deepEqual([result.width, result.height], [10, 8]);
    assert.deepEqual(result.image, png);
    assert.equal((await resources.registry.load(bound.state.mount)).word.graphArtifact, undefined);
  }
  const missing = resources.registry.uri(bound.state.mount, 'body/pictures/3/preview.png');
  await assert.rejects(service.renderResource({ ...args, resourceUri: missing }), { code: 'DOCUMENT_UNSUPPORTED_REPRESENTATION' });
  assert.ok((await resources.registry.load(bound.state.mount)).word.graphArtifact);
});
