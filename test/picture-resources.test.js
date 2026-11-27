import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DEFAULTS } from '../dist/document-service.js';
import { loadPictureArtifacts, preparedPictures } from '../dist/picture-resources.js';

const manifestName = 'picture-resources.json';
const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC', 'base64');
const embedded = (pictureIndex, artifact = 'picture-00000.png') => ({ pictureIndex, artifact, evidenceKind: 'embedded-asset', width: 1, height: 1 });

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
  await writeFile(join(dir, 'picture-00000.png'), png);
  await writeFile(join(dir, 'picture-00002.png'), png);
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
  await writeFile(join(dir, 'picture-00000.png'), png);
  const broken = Buffer.from(png);
  broken[broken.length - 1] ^= 1;
  await writeFile(join(dir, 'picture-00002.png'), broken);
  const { files } = await loadPictureArtifacts(dir, manifestName, 4, 8192, DEFAULTS, signal);
  const [first, missing, corrupt, wrongSize] = preparedPictures(files);
  assert.deepEqual(first.image, png);
  assert.equal(missing.reason, 'picture-artifact-unavailable');
  assert.equal(corrupt.reason, 'picture-artifact-invalid');
  assert.equal(wrongSize.reason, 'picture-artifact-invalid');
});

test('invalid or incomplete picture identity and unsafe artifact names are protocol errors', async t => {
  for (const [entries, length] of [[[embedded(0), embedded(0)], 2], [[embedded(0, '../example.png')], 1], [[embedded(0)], 2]]) {
    const { dir, signal } = await fixture(t, entries);
    await assert.rejects(loadPictureArtifacts(dir, manifestName, length, 8192, DEFAULTS, signal), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  }
  const { dir, signal } = await fixture(t, []);
  await assert.rejects(loadPictureArtifacts(dir, undefined, 1, 8192, DEFAULTS, signal), { code: 'DOCUMENT_WORKER_PROTOCOL' });
});
