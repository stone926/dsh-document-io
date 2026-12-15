import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { zipSync } from 'fflate';
import { EbookArchive } from '../dist/ebook/ebook-archive.js';
import { extractEbookPackage } from '../dist/ebook/ebook-package.js';
import { loadEbookAssets } from '../dist/ebook/ebook-assets.js';
import { DEFAULTS } from '../dist/document-service.js';

async function invalidMedia(t) {
  const directory = await mkdtemp(join(tmpdir(), 'ebook-media-admission-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const original = Buffer.from('A damaged or unsupported media container, retained as source evidence.');
  const bytes = Buffer.from(zipSync({
    'book.opf': Buffer.from('<package><manifest><item href="damaged.mp4" media-type="video/mp4"/></manifest></package>'),
    'damaged.mp4': original,
  }));
  const manifest = { schema: 'ebook-images-v1', assets: [], issues: [], files: [], bytes: 0 };
  await extractEbookPackage(new EbookArchive(bytes, DEFAULTS), directory, manifest, DEFAULTS, { packagePath: 'book.opf' });
  const admit = value => loadEbookAssets(Buffer.from(JSON.stringify(value)), name => readFile(join(directory, name)), DEFAULTS);
  return { original, manifest, admit };
}

test('unavailable media evidence can enter the artifact cache without preventing the book reading', async t => {
  const { original, manifest, admit } = await invalidMedia(t);
  assert.equal(manifest.issues.some(issue => issue.code === 'EBOOK_MEDIA_TYPE_UNAVAILABLE'), true);
  assert.equal(manifest.resources.length, 0, 'Unrecognized media has no playable mapping');
  const artifacts = await admit(manifest);
  assert.deepEqual(artifacts[manifest.files[0].path], original, 'Original bytes remain available as source evidence');
});

test('unrecognized retained media cannot be promoted to a playable resource by a forged mapping', async t => {
  const { manifest, admit } = await invalidMedia(t), file = manifest.files[0];
  const forged = structuredClone(manifest);
  forged.resources.push({ href: 'damaged.mp4', path: file.path, originalPath: file.path, mimeType: 'video/mp4', sourceSha256: file.sha256, sourceBytes: file.bytes });
  await assert.rejects(admit(forged), { code: 'DOCUMENT_WORKER_PROTOCOL' });
});
