import { strict as assert } from 'node:assert';
import test from 'node:test';
import { readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import sharp from 'sharp';
import { PDFDocument } from '@cantoo/pdf-lib';
import { loadPdfDeclarationLibrary } from '../dist/pdf/pdf-native-declaration-package.js';
import { positionedImages } from '../dist/pdf/pdf-native-image-labels.js';
import { figureIndex } from '../dist/pdf/pdf-figure-resources.js';
import { imageOpacity } from '../dist/pdf/pdf-native-raster-mask.js';
import { hostHarness } from './host-document-fixture.js';

const glyph = (text, x, y) => ({ text, fontSize: 11, bbox: [x, y, x + 9, y + 10] });
const icon = y => ({ pixelWidth: 64, pixelHeight: 64, bbox: [40, y, 56, y + 16] });
const page = { width: 220, height: 240, imageObjects: [icon(120), icon(80)] };

test('figure locators retain the bitmap ordinal, order adjacent icons and require one visible run', () => {
  const glyphs = [glyph('甲', 60, 83), glyph('乙', 60, 123), glyph('丙', 70, 123), glyph('1', 135, 123)];
  const images = positionedImages(page, glyphs, new Map());
  const index = figureIndex({ page: 3, images, visual: page }, path => 'docio://test/' + path);
  assert.deepEqual(index.lines.slice(1), [
    'pages/3/figures/2 · left · beside "甲" · 64×64 px',
    'pages/3/figures/1 · left · beside "乙丙" · 64×64 px',
  ]);
  assert.match(index.references[0].uri, /\/2\/image\.png$/);
  for (const bad of [[...glyphs, glyph('A', 27, 83)], [{ ...glyphs[0], textRenderMode: 3 }],
    [glyph('a', 132, 83)], [glyph('a', 51, 83)], [glyph('?', 60, 83)]]) {
    assert.equal(positionedImages(page, bad, new Map())[1].beside, undefined);
  }
});

test('source bitmap opacity requires an unambiguous component grid and respects packed row padding', async () => {
  const c = loadPdfDeclarationLibrary().PDFContext.create();
  const mask = c.stream(Uint8Array.from([0xaf, 0x40]),
    { Subtype: 'Image', Width: 3, Height: 2, ColorSpace: 'DeviceGray', BitsPerComponent: 1 });
  const raw = new Uint8Array(18);
  const image = () => c.stream(raw, { Subtype: 'Image', Width: 3, Height: 2, SMask: mask });
  const images = new Set([image()]);
  assert.deepEqual(Array.from(imageOpacity(images, raw, 3, 2)), [255, 0, 255, 0, 255, 0]);
  assert.equal(imageOpacity(images, raw, 2, 3), undefined);
  assert.equal(imageOpacity(images, Buffer.alloc(18, 1), 3, 2), undefined);
  images.add(image());
  assert.equal(imageOpacity(images, raw, 3, 2), undefined);
});

test('PDF read_image composites a masked icon for contrast and PNG export keeps every opacity sample', async t => {
  const width = 32, height = 32;
  const data = Buffer.alloc(width * height * 4);
  for (let i = 0; i < width * height; i++) data[4 * i + 3] = Math.min(255, i % width * 10);
  const png = await sharp(data, { raw: { width, height, channels: 4 } }).png().toBuffer();
  const pdf = await PDFDocument.create();
  pdf.addPage([240, 240]).drawImage(await pdf.embedPng(png), { x: 100, y: 160, width: 16, height: 16 });
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'opacity.pdf'), await pdf.save());
  const body = await h.call('read', { file_path: 'opacity.pdf', pages: '1' });
  const file_path = body.value.root + '/pages/1/figures/1';
  const image = await h.call('read_image', { file_path });
  assert.match(image.content[0].text, /embedded image on white background/);
  const asset = await h.call('export', { file_path, format: 'png' });
  const output = await sharp(await readFile(asset.value.file.path)).raw().toBuffer();
  assert.deepEqual(output, data);
});
