import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtemp, readFile, readdir, rm } from 'node:fs/promises';
import Module from 'node:module';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { crc32 } from 'node:zlib';
import test from 'node:test';
import { zipSync } from 'fflate';
import sharp from 'sharp';
import { DEFAULTS } from '../dist/document-service.js';
import { loadPictureArtifacts, PICTURE_ASSETS, preparedPictures } from '../dist/image/picture-resources.js';
import { PptxPictures } from '../dist/pptx/pptx-pictures.js';
import { A, P, R } from '../dist/pptx/pptx-xml.js';
import { XmlNode } from '../dist/word/word-xml.js';
import { XlsxZip } from '../dist/xlsx/xlsx-zip.js';

const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const slide = 'custom/slides/source.xml';
const sourceImage = (kind, id, crop, fillRect) => {
  const scope = new Map([['a', A], ['p', P], ['xrel', R]]);
  const pic = new XmlNode(P, 'pic', 'p:pic', [], [], scope, undefined, 0);
  const fill = new XmlNode(P, 'blipFill', 'p:blipFill', [], [], scope, pic, 0);
  pic.children = [fill];
  fill.children = [new XmlNode(A, 'blip', 'a:blip', [`xrel:${kind}`, id], [], scope, fill, 0)];
  if (crop) fill.children.push(new XmlNode(A, 'srcRect', 'a:srcRect', Object.entries(crop).flat(), [], scope, fill, 1));
  if (fillRect) {
    const stretch = new XmlNode(A, 'stretch', 'a:stretch', [], [], scope, fill, fill.children.length);
    stretch.children = [new XmlNode(A, 'fillRect', 'a:fillRect', Object.entries(fillRect).flat(), [], scope, stretch, 0)];
    fill.children.push(stretch);
  }
  return pic;
};

async function inventory(t, parts, overrides = {}) {
  const output = await mkdtemp(join(tmpdir(), 'docio-pptx-pictures-'));
  const config = { ...DEFAULTS, ...overrides }, archive = await XlsxZip.open(Buffer.from(zipSync(parts)), config);
  const relationships = new Map(Object.keys(parts).map(id => [id, { id, type: `${R}/image`, target: id, part: id, external: false }]));
  relationships.set('outside', { id: 'outside', type: `${R}/image`, target: 'https://invalid.example/saved.png', external: true });
  const pictures = new PptxPictures(archive, config);
  t.after(async () => { pictures.dispose(); await rm(output, { recursive: true, force: true }); });
  let index = 0;
  const add = (id, crop, kind = 'embed', fillRect) => {
    pictures.add(sourceImage(kind, id, crop, fillRect), relationships, slide, { sourceObject: `${slide}#shape-${++index}`, prov: [{ page_no: 1 }] });
  };
  return { output, pictures, relationships, config, add };
}

test('picture inventory preserves PNG, oriented JPEG and animated GIF and WebP without loading Sharp', async t => {
  const source = () => sharp({ create: { width: 5, height: 3, channels: 3, background: 'red' } });
  const frames = () => sharp(Buffer.from([255, 0, 0, 0, 0, 255]), { raw: { width: 1, height: 2, channels: 3, pageHeight: 1 } });
  const [png, jpeg, gif, webp] = await Promise.all([source().png().toBuffer(),
    source().jpeg().withMetadata({ orientation: 6 }).toBuffer(),
    frames().gif({ delay: [100, 200] }).toBuffer(), frames().webp({ lossless: true, delay: [100, 200] }).toBuffer()]);
  const parts = { 'source.png': png, 'oriented.bin': jpeg, 'source.gif': gif, 'source.webp': webp };
  const { output, pictures, add, relationships, config } = await inventory(t, parts);
  const load = Module._load;
  const sharpRequests = [];
  t.mock.method(Module, '_load', function (name, ...args) {
    if (name === 'sharp') {
      sharpRequests.push(name);
      throw new Error('Sharp unavailable for original image test');
    }
    return Reflect.apply(load, this, [name, ...args]);
  });
  for (const name of Object.keys(parts)) {
    assert.equal(await pictures.available(name, relationships), true);
    add(name);
  }
  const manifest = await pictures.write(output, 1024 ** 2);
  const { files, warnings } = await loadPictureArtifacts(output, manifest, 4, 1024 ** 2, config, new AbortController().signal);
  const assets = preparedPictures(files);
  assert.deepEqual(warnings, []);
  assert.deepEqual(sharpRequests, []);
  assert.deepEqual((await readdir(output)).sort(), [PICTURE_ASSETS, manifest]);
  assert.deepEqual(assets.map(asset => asset.image), [png, jpeg, gif, webp]);
  assert.deepEqual(assets.map(asset => [asset.mimeType, asset.width, asset.height, asset.sourceImage.frameCount]), [
    ['image/png', 5, 3, undefined], ['image/jpeg', 3, 5, undefined], ['image/gif', 1, 1, 2], ['image/webp', 1, 1, 2],
  ]);
  assert.deepEqual(assets.map(asset => asset.sourceImage.imageSha256), [png, jpeg, gif, webp].map(digest));
});

test('picture inventory verifies package sources, deduplicates the unchanged PNG and preserves per-appearance evidence', async t => {
  const png = await sharp({ create: { width: 4, height: 3, channels: 4, background: { r: 10, g: 70, b: 30, alpha: 0.5 } } }).png().toBuffer();
  const corrupt = png.subarray(0, png.length - 30);
  const { output, pictures, relationships, config, add } = await inventory(t, { 'base.png': png, 'copy.png': png, 'damaged.png': corrupt });
  assert.equal(await pictures.available('base.png', relationships), true);
  assert.equal(await pictures.available('damaged.png', relationships), false);
  assert.equal(await pictures.available('outside', relationships), false);
  add('base.png'); add('copy.png'); add('base.png', { l: '25%' }); add('damaged.png'); add('outside', undefined, 'link');
  const manifest = await pictures.write(output, 1024 ** 2);
  assert.deepEqual((await readdir(output)).sort(), [PICTURE_ASSETS, manifest]);
  const { files, warnings } = await loadPictureArtifacts(output, manifest, 5, 1024 ** 2, config, new AbortController().signal);
  const [first, repeated, cropped, invalid, external] = preparedPictures(files);
  assert.deepEqual(first.image, png);
  assert.equal(first.image, repeated.image);
  assert.equal(first.sourceImage.sourceSha256, digest(png));
  assert.notEqual(first.sourceImage.object, repeated.sourceImage.object);
  assert.equal(repeated.sourceImage.part, 'copy.png');
  assert.deepEqual([cropped.width, cropped.height, cropped.sourceImage.crop], [3, 3, [25000, 0, 0, 0]]);
  assert.deepEqual([...(await sharp(cropped.image).raw().toBuffer()).subarray(0, 4)], [10, 70, 30, 128]);
  assert.equal(invalid.reason, 'embedded-image-invalid');
  assert.equal(external.reason, 'embedded-image-external');
  assert.equal(warnings.length, 0);
});

test('PPTX applies JPEG EXIF before cropping and records an unclipped transparent outset', async t => {
  const bytes = Buffer.alloc(4 * 3 * 3);
  for (let index = 0; index < 12; index++) bytes[index * 3 + (index % 4 < 2 ? 0 : 2)] = 250;
  const jpeg = await sharp(bytes, { raw: { width: 4, height: 3, channels: 3 } }).jpeg({ chromaSubsampling: '4:4:4' })
    .withMetadata({ orientation: 6 }).toBuffer();
  const { output, pictures, add, config } = await inventory(t, { 'tagged.jpg': jpeg });
  add('tagged.jpg', { l: '-50000', t: '50000' });
  const manifest = await pictures.write(output, 1024 ** 2);
  const { files } = await loadPictureArtifacts(output, manifest, 1, 1024 ** 2, config, new AbortController().signal);
  const [item] = preparedPictures(files);
  assert.deepEqual([item.width, item.height, item.sourceImage.exifOrientation], [5, 2, 6]);
  const { data, info } = await sharp(item.image).raw().toBuffer({ resolveWithObject: true });
  assert.equal(info.channels, 4);
  assert.deepEqual([...data.subarray(0, 8)], Array(8).fill(0));
  assert.ok(data[8] < 8 && data[9] < 8 && data[10] > 240 && data[11] === 255);
});

test('PPTX inverts stretch fill geometry without restoring pixels excluded by the source crop', async t => {
  const pixel = (x, y) => [10 * x, 20 * y + 1, 115, 255];
  const rows = selection => [0, 1].flatMap(y => selection.flatMap(x => x === null ? [0, 0, 0, 0] : pixel(x, y)));
  const source = await sharp(Buffer.from(rows([0, 1, 2, 3, 4, 5, 6, 7])), { raw: { width: 8, height: 2, channels: 4 } }).png().toBuffer();
  const { output, pictures, add, config } = await inventory(t, { 'asymmetric.png': source });
  add('asymmetric.png', undefined, 'embed', { l: '-100000' });
  add('asymmetric.png', { l: '25%', r: '25%' }, 'embed', { l: '50%' });
  add('asymmetric.png', { r: '25%' }, 'embed', { l: '-100%' });
  add('asymmetric.png', undefined, 'embed', { l: '0' });
  add('asymmetric.png', undefined, 'embed', { l: '100000' });
  const manifest = await pictures.write(output, 1024 ** 2);
  const { files, warnings } = await loadPictureArtifacts(output, manifest, 5, 1024 ** 2, config, new AbortController().signal);
  const [outset, inset, combined, unchanged, invalid] = preparedPictures(files);
  assert.deepEqual(warnings, []);
  for (const [asset, selected] of [[outset, [4, 5, 6, 7]], [inset, [null, null, null, null, 2, 3, 4, 5]], [combined, [3, 4, 5]]]) {
    assert.deepEqual([asset.width, asset.height, asset.mimeType], [selected.length, 2, 'image/png']);
    assert.deepEqual([...(await sharp(asset.image).ensureAlpha().raw().toBuffer())], rows(selected));
    assert.equal(asset.sourceImage.imageKind, 'static-png');
  }
  assert.deepEqual(inset.sourceImage.crop, [25000, 0, 25000, 0]);
  assert.deepEqual(inset.sourceImage.fillRect, [50000, 0, 0, 0]);
  assert.deepEqual(unchanged.image, source);
  assert.equal(unchanged.sourceImage.imageKind, 'source');
  assert.equal(invalid.reason, 'embedded-image-fill-invalid');
});

test('PPTX preserves APNG source bytes and uses its default image for static crops', async t => {
  const frame = background => sharp({ create: { width: 2, height: 1, channels: 3, background } }).png().toBuffer();
  const [red, blue] = await Promise.all([frame('red'), frame('blue')]);
  const chunk = (name, bytes) => {
    const result = Buffer.alloc(12 + bytes.length);
    result.writeUInt32BE(bytes.length);
    result.write(name, 4);
    bytes.copy(result, 8);
    result.writeUInt32BE(crc32(result.subarray(4, -4)), result.length - 4);
    return result;
  };
  const control = seq => {
    const fields = Buffer.alloc(26);
    fields.writeUInt32BE(seq);
    fields.writeUInt32BE(2, 4);
    fields.writeUInt32BE(1, 8);
    fields.writeUInt16BE(1, 20);
    fields.writeUInt16BE(60, 22);
    return chunk('fcTL', fields);
  };
  const chunks = png => {
    const output = [];
    for (let at = 8; at + 12 <= png.length;) {
      const size = png.readUInt32BE(at), end = at + 12 + size;
      if (png.toString('latin1', at + 4, at + 8) === 'IDAT') output.push(png.subarray(at + 8, end - 4));
      at = end;
    }
    return output;
  };
  const frames = Buffer.alloc(8);
  frames.writeUInt32BE(2);
  const defaultData = chunks(red).map(data => chunk('IDAT', data));
  const frameData = (png, first) => chunks(png).map((data, i) => chunk('fdAT', Buffer.concat([Buffer.from([0, 0, 0, first + i]), data])));
  const animated = Buffer.concat([red.subarray(0, 33), chunk('acTL', frames), control(0), ...defaultData,
    control(1), ...frameData(blue, 2), red.subarray(-12)]);
  const poster = Buffer.concat([red.subarray(0, 33), chunk('acTL', frames), ...defaultData,
    control(0), ...frameData(blue, 1), control(2), ...frameData(red, 3), red.subarray(-12)]);
  const { output, pictures, add, config } = await inventory(t, { 'animated.png': animated, 'poster.png': poster });
  add('animated.png'); add('poster.png'); add('animated.png', { l: '50%' }); add('poster.png', { l: '50%' });
  const manifest = await pictures.write(output, 1024 ** 2);
  const { files } = await loadPictureArtifacts(output, manifest, 4, 1024 ** 2, config, new AbortController().signal);
  const [item, separate, cropped, croppedPoster] = preparedPictures(files);
  assert.equal(item.sourceImage.frameCount, 2);
  assert.equal(separate.sourceImage.frameCount, 2);
  assert.deepEqual(item.image, animated);
  assert.deepEqual(separate.image, poster);
  assert.deepEqual([cropped.sourceImage.frameCount, cropped.sourceImage.renderedFrame], [2, 1]);
  assert.equal(cropped.sourceImage.sourceSha256, digest(animated));
  assert.deepEqual([croppedPoster.sourceImage.frameCount, croppedPoster.sourceImage.renderedImage, croppedPoster.sourceImage.renderedFrame], [2, 'default', undefined]);
  assert.equal(croppedPoster.image, cropped.image);
  const png = cropped.image;
  assert.equal(png.includes(Buffer.from('acTL')), false);
  assert.deepEqual([...(await sharp(png).raw().toBuffer())], [255, 0, 0]);
});

test('picture output and source budgets preserve complete per-figure status rows', async t => {
  const png = await sharp({ create: { width: 80, height: 20, channels: 3, background: 'red' } }).png().toBuffer();
  const { output, pictures, add } = await inventory(t, { 'red.png': png }, { maxImageBytes: 512 });
  add('red.png'); add('red.png', { l: '100%' });
  const manifest = await pictures.write(output, 300);
  const rows = JSON.parse(await readFile(join(output, manifest)));
  assert.deepEqual(rows.map(item => [item.pictureIndex, item.reason]), [[0, 'embedded-image-total-byte-budget'], [1, 'embedded-image-crop-invalid']]);
  assert.deepEqual(await readdir(output), ['picture-resources.json']);
  const limited = await inventory(t, { 'red.png': png }, { maxImageBytes: 16 });
  limited.add('red.png');
  const limitedManifest = await limited.pictures.write(limited.output, 400);
  const [entry] = JSON.parse(await readFile(join(limited.output, limitedManifest)));
  assert.equal(entry.reason, 'embedded-image-byte-budget');
});

test('the packed picture prefix leaves the logical image and manifest budget intact', async t => {
  const png = await sharp({ create: { width: 8, height: 6, channels: 3, background: 'red' } }).png().toBuffer();
  const full = await inventory(t, { 'red.png': png });
  full.add('red.png');
  const manifest = await full.pictures.write(full.output, 1024 ** 2);
  const [row] = JSON.parse(await readFile(join(full.output, manifest)));
  const { pictureIndex, artifact, evidenceKind, mimeType, width, height, sourceImage } = row;
  const logicalBytes = Buffer.byteLength(JSON.stringify([{ pictureIndex, evidenceKind, artifact, mimeType, width, height, sourceImage }]));
  const budget = logicalBytes + png.length;
  const limited = await inventory(t, { 'red.png': png }, { maxArtifactBytes: budget });
  limited.add('red.png');
  await limited.pictures.write(limited.output, budget);
  const { files, warnings } = await loadPictureArtifacts(limited.output, manifest, 1, budget, limited.config, new AbortController().signal);
  assert.deepEqual(warnings, []);
  assert.deepEqual(preparedPictures(files)[0].image, png);
});

test('an alternate table preview before a normal picture keeps the payload, source order and any aliases aligned', async t => {
  const first = await sharp({ create: { width: 40, height: 13, channels: 3, background: 'red' } }).png().toBuffer();
  const second = await sharp({ create: { width: 11, height: 15, channels: 3, background: 'blue' } }).png().toBuffer();
  const { output, pictures, relationships, config, add } = await inventory(t, { 'grid.png': first, 'main.png': second });
  const preview = name => pictures.addRelationship(name, relationships, slide,
    { sourceObject: slide + '#table', prov: [{ page_no: 1 }] }, undefined, true);
  preview('grid.png');
  add('main.png');
  preview('main.png');
  const manifest = await pictures.write(output, 1024 ** 2);
  const { files, warnings } = await loadPictureArtifacts(output, manifest, 3, 1024 ** 2, config, new AbortController().signal);
  assert.deepEqual(warnings, []);
  const assets = preparedPictures(files);
  assert.deepEqual(assets.map(a => a.pictureIndex), [0, 1, 2]);
  assert.deepEqual(assets.map(a => a.image), [first, second, second]);
});
