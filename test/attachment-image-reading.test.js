import assert from 'node:assert/strict';
import { readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import test from 'node:test';
import sharp from 'sharp';
import { encodeAttachmentImage } from '../dist/image/attachment-image-encoder.js';
import { mayNeedBackground } from '../dist/image/original-image.js';
import { docx, R } from './word-docx-fixture.js';
import { hostHarness } from './host-document-fixture.js';

const limits = { maxImagePixels: 4096, maxImageBytes: 65536 };

function sample(ink, right = ink) {
  // The hidden RGB is deliberately the same as the visible ink.
  const pixels = Buffer.alloc(8 * 8 * 4);
  for (let i = 0; i < 64; i++) {
    pixels.fill(i < 32 ? ink : right, i * 4, i * 4 + 3);
    pixels[i * 4 + 3] = i % 8 < 4 ? 255 : 0;
  }
  return sharp(pixels, { raw: { width: 8, height: 8, channels: 4 } });
}

test('model images use the visible foreground when choosing contrast and preserve unmodified originals for export', async () => {
  for (const [ink, other, expected] of [[8, 8, 'white'], [250, 250, 'dark'], [0, 255, 'gray']]) {
    const png = await sample(ink, other).png().toBuffer();
    const before = Buffer.from(png);
    const result = await encodeAttachmentImage(png, 'image/png', limits, true);
    assert.equal(result.background, expected);
    const { data, info } = await sharp(result.image).raw().toBuffer({ resolveWithObject: true });
    assert.equal(info.channels, 3);
    assert.equal(data[0], ink);
    assert.ok(Math.abs(data[0] - data[info.channels * 5]) >= 100);
    const original = await encodeAttachmentImage(png, 'image/png', limits);
    assert.equal((await sharp(original.image).metadata()).hasAlpha, true);
    assert.deepEqual(png, before);
  }
});

test('a large fill cannot hide a contrasting border or a thin stroke on a transparent page', async () => {
  for (const [fill, ink, expected] of [[255, 0, 'white'], [0, 255, 'dark']]) {
    const png = await sharp(Buffer.from(`<svg xmlns="http://www.w3.org/2000/svg" width="64" height="64">
      <g stroke="rgb(${ink},${ink},${ink})" stroke-width="1">
        <rect x="4.5" y="4.5" width="55" height="50" fill="rgb(${fill},${fill},${fill})"/>
        <path d="M5 60.5H59"/>
      </g></svg>`)).png().toBuffer();
    const result = await encodeAttachmentImage(png, 'image/png', limits, true);
    assert.equal(result.background, expected);
  }
});

test('a short black connection surrounded by white shapes stays distinct on transparent backgrounds', async () => {
  const png = await sharp(Buffer.from(`<svg xmlns="http://www.w3.org/2000/svg" width="64" height="64">
    <rect x="4" y="4" width="55" height="50" fill="white"/><path d="M5 60.5H16" stroke="black"/></svg>`)).png().toBuffer();
  assert.equal((await encodeAttachmentImage(png, 'image/png', limits, true)).background, 'gray');
});

test('alpha candidates include grayscale, indexed PNG, GIF and both forms of WebP, and exclude animated or opaque bitstreams', async () => {
  const rgba = await sample(0).png().toBuffer();
  const indexed = await sample(0).png({ palette: true }).toBuffer();
  const gray = await sample(0).toColourspace('b-w').png().toBuffer();
  const gif = await sample(0).gif().toBuffer();
  const webp = await sample(0).webp().toBuffer();
  const lossless = await sample(0).webp({ lossless: true }).toBuffer();
  for (const [image, type] of [[rgba, 'png'], [indexed, 'png'], [gray, 'png'], [gif, 'gif'], [webp, 'webp'], [lossless, 'webp']]) {
    assert.equal(mayNeedBackground(image, 'image/' + type), true, type);
    const flat = await encodeAttachmentImage(image, 'image/png', limits, true);
    assert.equal(flat.background, 'white', type);
  }
  const opaque = await sample(0).removeAlpha().png().toBuffer();
  assert.equal(mayNeedBackground(opaque, 'image/png'), false);
  const animated = await sharp({ create: { width: 8, height: 16, pageHeight: 8, channels: 4, background: '#ff000000' } })
    .composite([{ input: rgba, top: 0, left: 0 }]).gif({ keepDuplicateFrames: true }).toBuffer();
  assert.equal((await sharp(animated).metadata()).pages, 2);
  assert.equal(mayNeedBackground(animated, 'image/gif'), false);
  const solid = await sample(84).removeAlpha().png().toBuffer();
  assert.deepEqual((await encodeAttachmentImage(solid, 'image/png', limits, true)).image, solid);
});

test('the host reports the chosen background and delivers a visible mark while storage retains alpha', async t => {
  const h = await hostHarness(t);
  const bytes = await sample(255).png().toBuffer();
  const picture = '<w:p><w:r><w:drawing><a:blipFill><a:blip r:embed="media"/></a:blipFill></w:drawing></w:r></w:p>';
  await writeFile(join(h.directory, 'transparent.docx'), docx(picture, {
    rels: [['media', R + 'image', 'media/picture.png']], extra: { 'word/media/picture.png': bytes },
  }));
  const text = await h.call('read', { query: 'transparent.docx' });
  assert.match(text.content[0].text, /\[image figures\/1\]/);
  const file_path = 'docio://transparent.docx/versions/1/figures/1';
  const result = await h.call('read_image', { query: file_path });
  assert.equal(result.isError, false, JSON.stringify(result.error));
  assert.match(result.content[0].text, /saved preview on dark background/);
  const stored = await h.attachments.readImage(result.content[1].attachment);
  const raw = await sharp(stored.data).removeAlpha().raw().toBuffer();
  assert.ok(raw[0] > 230 && raw[15] < 65);
  const original = await h.call('export', { query: file_path, format: 'png' });
  assert.equal(original.isError, false, JSON.stringify(original.error));
  const exported = await readFile(original.value.file.path);
  const pixels = await sharp(exported).raw().toBuffer({ resolveWithObject: true });
  assert.equal(pixels.info.channels, 4);
  assert.equal(pixels.data[3], 255);
  assert.equal(pixels.data[23], 0);
});
