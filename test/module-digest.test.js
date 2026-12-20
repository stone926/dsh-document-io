import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import test from 'node:test';
import { hashDistModules } from '../dist/module-digest.js';

async function fixture(t, files) {
  const root = await mkdtemp(join(tmpdir(), 'docio-digest-'));
  t.after(() => rm(root, { recursive: true, force: true }));
  for (const file of files) {
    const path = join(root, file);
    await mkdir(dirname(path), { recursive: true });
    await writeFile(path, 'contents of ' + file);
  }
  return async backend => {
    const hash = createHash('sha256');
    await hashDistModules(hash, backend, root);
    return hash.digest('hex');
  };
}

function expected(...files) {
  const hash = createHash('sha256');
  for (const file of files.sort()) hash.update(file + '\0').update('contents of ' + file);
  return hash.digest('hex');
}

test('bundled fingerprints include the worker entries shared by Word and Office', async t => {
  const digest = await fixture(t, ['xlsx-worker.js', 'word-worker.js', 'office-worker.js', 'ebook-worker.js', 'pdf-worker.js', 'index.js']);
  assert.equal(await digest('word'), expected('word-worker.js', 'office-worker.js', 'xlsx-worker.js'));
  assert.equal(await digest('office'), expected('office-worker.js', 'word-worker.js'));
  assert.equal(await digest('xlsx'), expected('xlsx-worker.js'));
  assert.equal(await digest('ebook'), expected('ebook-worker.js'));
  assert.equal(await digest('pdfText'), expected('pdf-worker.js'));
  assert.equal(await digest('pdfRaster'), expected('pdf-worker.js'));
});

test('development fingerprints distinguish parser, renderer and unrelated host modules', async t => {
  const digest = await fixture(t, [
    'image/original-image.js', 'office/chart-series.js', 'xlsx/biff-drawings.js',
    'package-identity.js', 'xlsx/xlsx-cell.js', 'xlsx/workbook-view.js', 'pptx/pptx-slide-reader.js',
    'office/ooxml-charts.js', 'word/word-xml.js', 'ebook-worker.js', 'ebook/ebook-parser.js',
    'ebook/ebook-export.js', 'pdf/pdf-native-source.js', 'pdf/pdfium-raster.js', 'pdf/pdfium-engine-font.js',
    'pdf/pdf-resources.js', 'font/font-cmap.js', 'image/sharp-runtime.js', 'image/sharp-runtime.js.map',
  ]);
  const images = ['package-identity.js', 'image/sharp-runtime.js', 'image/original-image.js'];
  const office = ['office/chart-series.js', 'office/ooxml-charts.js', 'word/word-xml.js', 'font/font-cmap.js', ...images];
  assert.equal(await digest('word'), expected(...office, 'xlsx/xlsx-cell.js', 'xlsx/biff-drawings.js'));
  assert.equal(await digest('office'), expected(...office, 'pptx/pptx-slide-reader.js', 'xlsx/xlsx-cell.js'));
  assert.equal(await digest('xlsx'), expected('office/chart-series.js', 'office/ooxml-charts.js', 'xlsx/xlsx-cell.js', 'xlsx/biff-drawings.js', 'image/original-image.js', 'font/font-cmap.js'));
  assert.equal(await digest('ebook'), expected('ebook-worker.js', 'ebook/ebook-parser.js', 'font/font-cmap.js', ...images));
  const pdf = ['pdf/pdfium-engine-font.js', 'font/font-cmap.js'];
  assert.equal(await digest('pdfText'), expected(...pdf, 'pdf/pdf-native-source.js'));
  assert.equal(await digest('pdfRaster'), expected(...pdf, 'pdf/pdfium-raster.js', 'image/sharp-runtime.js'));
});

test('ebook health cannot fingerprint a missing worker as an available backend', async t => {
  const digest = await fixture(t, ['ebook/ebook-parser.js']);
  await assert.rejects(digest('ebook'), { code: 'ENOENT' });
});

test('native reader fingerprints cover shared routes and the shape, grid and equation implementations they use', async t => {
  const routes = ['resource-uri.js', 'xlsx/workbook-routes.js'];
  const grid = ['grid.js', 'xlsx/worksheet-annotations.js', 'table-records.js'];
  const word = ['office/office-wmf-glyph.js', 'office/office-numbering.js', 'office/office-metafile-equation.js', 'office/ink.js', 'office/office-field-readings.js'];
  const presentation = ['office/office-emf-reading.js', 'office/office-emf-fractions.js', 'office/office-scripts.js', 'office/office-row-colors.js', 'office/office-emf-equation.js', 'pptx/ppt-binary-numbering.js', 'pptx/pptx-positioned-math.js'];
  const unrelated = ['host/request.js', 'client.js', 'presentation/header.js'];
  const digest = await fixture(t, [...routes, ...grid, ...word, ...presentation, ...unrelated, 'ebook-worker.js']);
  assert.equal(await digest('office'), expected(...routes, ...grid, ...word, ...presentation));
  assert.equal(await digest('word'), expected(...routes, ...grid, ...word));
  assert.equal(await digest('xlsx'), expected(...routes, ...grid));
  assert.equal(await digest('ebook'), expected('ebook-worker.js', ...routes));
  assert.equal(await digest('pdfRaster'), expected());
});
