import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { promises as fs } from 'node:fs';
import { syncBuiltinESMExports } from 'node:module';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DEFAULTS } from '../dist/document-service.js';
import { loadPictureArtifacts, PICTURE_ASSET_HEADER_BYTES, PICTURE_ASSETS, preparedPictures } from '../dist/image/picture-resources.js';

const manifestName = 'picture-resources.json';
const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC', 'base64');
const embedded = (pictureIndex, artifact = 'picture-00000.png') => ({ pictureIndex, artifact, mimeType: 'image/png', evidenceKind: 'embedded-asset', width: 1, height: 1 });
const packed = (...pictures) => Buffer.concat(pictures.flatMap(bytes => {
  const header = Buffer.alloc(PICTURE_ASSET_HEADER_BYTES);
  header.writeUInt32LE(bytes.length);
  return [header, bytes];
}));

async function fixture(t, entries) {
  const dir = await mkdtemp(join(tmpdir(), 'docio-pictures-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const manifest = Buffer.from(JSON.stringify(entries));
  await writeFile(join(dir, manifestName), manifest);
  return { dir, manifest, signal: new AbortController().signal };
}

test('picture admission charges shared PNGs once and records per-occurrence failures', async t => {
  const { dir, manifest, signal } = await fixture(t, [embedded(0), embedded(1),
    embedded(2, 'picture-00002.png'), { pictureIndex: 3, reason: 'embedded-image-unavailable' }]);
  await writeFile(join(dir, PICTURE_ASSETS), packed(png, png));
  const { files, warnings } = await loadPictureArtifacts(dir, manifestName, 4, manifest.length + png.length, DEFAULTS, signal);
  assert.deepEqual(Object.keys(files).sort(), [manifestName, 'picture-00000.png'].sort());
  const [first, repeated, budget, absent] = preparedPictures(files);
  assert.deepEqual(first.image, png);
  assert.equal(repeated.image, first.image);
  assert.equal(budget.reason, 'picture-artifact-budget-exceeded');
  assert.equal(absent.reason, 'embedded-image-unavailable');
  assert.match(warnings[0], /Discarded 1 of 4.*picture-artifact-budget-exceeded=1/);
});

test('optional PNG failures preserve the other admitted evidence', async t => {
  const { dir, signal } = await fixture(t, [embedded(0), embedded(1, 'picture-00001.png'),
    embedded(2, 'picture-00002.png'), { ...embedded(3), height: 2 }]);
  const broken = Buffer.from(png);
  broken[broken.length - 1] ^= 1;
  await writeFile(join(dir, PICTURE_ASSETS), packed(png, broken));
  const { files } = await loadPictureArtifacts(dir, manifestName, 4, 8192, DEFAULTS, signal);
  const [first, corrupt, missing, wrongSize] = preparedPictures(files);
  assert.deepEqual(first.image, png);
  assert.equal(missing.reason, 'picture-artifact-unavailable');
  assert.equal(corrupt.reason, 'picture-artifact-invalid');
  assert.equal(wrongSize.reason, 'picture-artifact-invalid');
});

test('shared artifact admission validates each occurrence digest and preserved source identity', async t => {
  const imageSha256 = createHash('sha256').update(png).digest('hex'), wrongHash = '0'.repeat(64);
  const source = { imageKind: 'source', imageSha256, sourceSha256: imageSha256, sourceBytes: png.length, sourceMediaType: 'image/png' };
  const { dir, manifest, signal } = await fixture(t, [
    { ...embedded(0), sourceImage: { ...source, imageSha256: wrongHash } },
    { ...embedded(1), sourceImage: { ...source, sourceSha256: wrongHash } },
    { ...embedded(2), sourceImage: source },
    { ...embedded(3), sourceImage: { imageKind: 'static-png', imageSha256, sourceSha256: wrongHash } },
  ]);
  await writeFile(join(dir, PICTURE_ASSETS), packed(png));
  const { files, warnings } = await loadPictureArtifacts(dir, manifestName, 4, manifest.length + png.length, DEFAULTS, signal);
  const [wrongArtifact, wrongSource, original, converted] = preparedPictures(files);
  assert.equal(wrongArtifact.reason, 'picture-artifact-invalid');
  assert.equal(wrongSource.reason, 'picture-artifact-invalid');
  assert.deepEqual(original.image, png);
  assert.equal(converted.image, original.image);
  assert.match(warnings[0], /Discarded 2 of 4.*picture-artifact-invalid=2/);
});

test('invalid or incomplete picture identity and unsafe artifact names are protocol errors', async t => {
  for (const [entries, length] of [[[embedded(0), embedded(0)], 2], [[embedded(0, '../example.png')], 1],
    [[embedded(0, 'picture-00000.jpg')], 1], [[embedded(0)], 2]]) {
    const { dir, signal } = await fixture(t, entries);
    await assert.rejects(loadPictureArtifacts(dir, manifestName, length, 8192, DEFAULTS, signal), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  }
  const { dir, signal } = await fixture(t, []);
  await assert.rejects(loadPictureArtifacts(dir, undefined, 1, 8192, DEFAULTS, signal), { code: 'DOCUMENT_WORKER_PROTOCOL' });
});

test('truncated picture length prefixes and unreferenced packed assets are protocol errors', async t => {
  for (const payload of [packed(png).subarray(0, 3), packed(png).subarray(0, -1), packed(png, png)]) {
    const { dir, signal } = await fixture(t, [embedded(0)]);
    await writeFile(join(dir, PICTURE_ASSETS), payload);
    await assert.rejects(loadPictureArtifacts(dir, manifestName, 1, 8192, DEFAULTS, signal), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  }
});

test('picture validation yields to cancellation after a pack has been read', async t => {
  const count = 64;
  const entries = Array.from({ length: count }, (_, index) => embedded(index, `picture-${String(index).padStart(5, '0')}.png`));
  const { dir } = await fixture(t, entries);
  await writeFile(join(dir, PICTURE_ASSETS), packed(...Array(count).fill(png)));
  const controller = new AbortController();
  const read = fs.readFile;
  const mock = t.mock.method(fs, 'readFile', async (file, ...args) => {
    const data = await read(file, ...args);
    if (typeof file === 'string' && file.endsWith(PICTURE_ASSETS)) setImmediate(() => controller.abort());
    return data;
  });
  syncBuiltinESMExports();
  t.after(() => { mock.mock.restore(); syncBuiltinESMExports(); });
  await assert.rejects(loadPictureArtifacts(dir, manifestName, count, 64 * 1024, DEFAULTS, controller.signal), { code: 'FS_ABORTED' });
});
