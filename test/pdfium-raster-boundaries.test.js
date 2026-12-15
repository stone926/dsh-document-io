import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import sharp from 'sharp';
import { inspectNativePdf, nativePdfRasterHealth, renderNativePdfPage } from '../dist/pdf/pdfium-raster.js';
import { pdfDocumentBytes } from './pdf-native-fixture.js';

async function snapshot(t, bytes) {
  const directory = await mkdtemp(join(tmpdir(), 'docio-raster-boundaries-'));
  const source = join(directory, 'source.pdf');
  await writeFile(source, bytes);
  t.after(() => rm(directory, { recursive: true, force: true }));
  return { source, output: name => join(directory, name) };
}

test('PDF inspection and selected-page rendering enforce their individual page guards', async t => {
  const bytes = pdfDocumentBytes([['page one'], ['page two']]);
  const { source, output } = await snapshot(t, bytes);
  const cfg = { maxDocumentPages: 1 };
  await assert.rejects(inspectNativePdf(source, cfg, 0), { code: 'DOCUMENT_INVALID_ARGUMENT', stage: 'inspect' });
  await assert.rejects(inspectNativePdf(source, cfg), { code: 'DOCUMENT_TOO_LARGE' });
  assert.deepEqual(await inspectNativePdf(source, cfg, false), { format: 'pdf', pageCount: 2, locationKind: 'physical-page', warnings: [] });
  await assert.rejects(renderNativePdfPage(source, output('omitted'), cfg), { code: 'DOCUMENT_PAGE_REQUIRED' });
  await assert.rejects(renderNativePdfPage(source, output('outside'), cfg, 3), { code: 'DOCUMENT_PAGE_OUT_OF_RANGE' });
  await assert.rejects(renderNativePdfPage(source, output('mismatch'), cfg, 2, undefined, undefined, 1), {
    code: 'DOCUMENT_PAGE_MAPPING_UNAVAILABLE', stage: 'export-pdf', reason: 'page-mapping-unavailable',
  });
  const selected = await renderNativePdfPage(source, output('selected'), cfg, 2, undefined, undefined, 2);
  assert.equal(selected.page, 2);
  assert.equal(selected.pageCount, 2);
  assert.equal(selected.sourceSha256, createHash('sha256').update(bytes).digest('hex'));
});

test('PDF raster crop mapping clamps upright coordinates and rejects rotated or offset mappings', async t => {
  const rect = { commands: '0.2 0.4 0.8 rg 0 0 180 120 re f' };
  const plain = await snapshot(t, pdfDocumentBytes([[rect]], { mediaBox: [0, 0, 180, 120] }));
  const crop = { l: -4, t: 30, r: 96, b: 90, coordOrigin: 'TOPLEFT' };
  const result = await renderNativePdfPage(plain.source, plain.output('crop'), {}, 1, crop);
  assert.deepEqual(result.crop, { l: 0, t: 90, r: 96, b: 30, coordOrigin: 'BOTTOMLEFT', unit: 'pdf-point' });
  assert.deepEqual([result.width, result.height], [192, 120]);
  await assert.rejects(renderNativePdfPage(plain.source, plain.output('invalid'), {}, 1, { ...crop, r: Infinity }), {
    code: 'DOCUMENT_INVALID_ARGUMENT',
  });
  for (const geometry of [{ rotation: 180 }, { cropBox: [10, 10, 170, 110] }]) {
    const fixture = await snapshot(t, pdfDocumentBytes([[rect]], { mediaBox: [0, 0, 180, 120], ...geometry }));
    await assert.rejects(renderNativePdfPage(fixture.source, fixture.output('unsupported'), {}, 1, crop), {
      code: 'DOCUMENT_PAGE_MAPPING_UNAVAILABLE',
    });
  }
});

test('PDF PNG encoding publishes resized dimensions and never publishes an over-budget image', async t => {
  const { source, output } = await snapshot(t, pdfDocumentBytes([['page']]));
  const cfg = { maxImageBytes: 800, maxImageDimension: 512, maxImagePixels: 500_000 };
  const health = await nativePdfRasterHealth(cfg);
  const dest = output('resized');
  await assert.rejects(renderNativePdfPage(source, dest, cfg, 1, undefined, 'old-fingerprint'), { code: 'DOCUMENT_BACKEND_CHANGED' });
  const result = await renderNativePdfPage(source, dest, cfg, 1, undefined, health.renderFingerprint);
  const png = await readFile(join(dest, result.artifacts.image));
  const metadata = await sharp(png).metadata();
  assert.equal(result.renderFingerprint, health.renderFingerprint);
  assert.equal(metadata.format, 'png');
  assert.deepEqual([metadata.width, metadata.height], [result.width, result.height]);
  assert.ok(Math.max(result.width, result.height) < cfg.maxImageDimension);
  assert.ok(png.length <= cfg.maxImageBytes);
  const impossible = output('impossible');
  await assert.rejects(renderNativePdfPage(source, impossible, { ...cfg, maxImageBytes: 20 }, 1), { code: 'DOCUMENT_TOO_LARGE' });
  await assert.rejects(readFile(join(impossible, 'page.png')), { code: 'ENOENT' });
});
