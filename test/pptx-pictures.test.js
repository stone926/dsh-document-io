import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtemp, readFile, readdir, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { crc32 } from 'node:zlib';
import test from 'node:test';
import { zipSync } from 'fflate';
import sharp from 'sharp';
import { DEFAULTS } from '../dist/document-service.js';
import { loadPictureArtifacts, preparedPictures } from '../dist/picture-resources.js';
import { PptxPictures } from '../dist/pptx-pictures.js';
import { A, P, R } from '../dist/pptx-xml.js';
import { XmlNode } from '../dist/word-xml.js';
import { XlsxZip } from '../dist/xlsx-zip.js';

const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const slide = 'custom/slides/source.xml';
const sourceImage = (kind, id, crop) => {
  const scope = new Map([['a', A], ['p', P], ['xrel', R]]);
  const pic = new XmlNode(P, 'pic', 'p:pic', [], [], scope, undefined, 0);
  const fill = new XmlNode(P, 'blipFill', 'p:blipFill', [], [], scope, pic, 0);
  pic.children = [fill];
  fill.children = [new XmlNode(A, 'blip', 'a:blip', [`xrel:${kind}`, id], [], scope, fill, 0)];
  if (crop) fill.children.push(new XmlNode(A, 'srcRect', 'a:srcRect', Object.entries(crop).flat(), [], scope, fill, 1));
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
  const add = (id, crop, kind = 'embed') => {
    pictures.add(sourceImage(kind, id, crop), relationships, slide, { sourceObject: `${slide}#shape-${++index}`, prov: [{ page_no: 1 }] });
  };
  return { output, pictures, relationships, config, add };
}

test('picture inventory verifies package sources, deduplicates the unchanged PNG and preserves per-appearance evidence', async t => {
  const png = await sharp({ create: { width: 4, height: 3, channels: 4, background: { r: 10, g: 70, b: 30, alpha: 0.5 } } }).png().toBuffer();
  const corrupt = png.subarray(0, png.length - 30);
  const { output, pictures, relationships, config, add } = await inventory(t, { 'base.png': png, 'copy.png': png, 'damaged.png': corrupt });
  assert.equal(await pictures.available('base.png', relationships), true);
  assert.equal(await pictures.available('damaged.png', relationships), false);
  assert.equal(await pictures.available('outside', relationships), false);
  add('base.png'); add('copy.png'); add('base.png', { l: '25%' }); add('damaged.png'); add('outside', undefined, 'link');
  const manifest = await pictures.write(output, 1024 ** 2);
  assert.deepEqual((await readdir(output)).sort(), ['picture-00000.png', 'picture-00002.png', 'picture-resources.json']);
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
  const { output, pictures, add } = await inventory(t, { 'tagged.jpg': jpeg });
  add('tagged.jpg', { l: '-50000', t: '50000' });
  const manifest = await pictures.write(output, 1024 ** 2);
  const [item] = JSON.parse(await readFile(join(output, manifest)));
  assert.deepEqual([item.width, item.height, item.sourceImage.exifOrientation], [5, 2, 6]);
  const { data, info } = await sharp(await readFile(join(output, item.artifact))).raw().toBuffer({ resolveWithObject: true });
  assert.equal(info.channels, 4);
  assert.deepEqual([...data.subarray(0, 8)], Array(8).fill(0));
  assert.ok(data[8] < 8 && data[9] < 8 && data[10] > 240 && data[11] === 255);
});

test('PPTX emits a static first frame from APNG and records the declared animation', async t => {
  const frame = background => sharp({ create: { width: 1, height: 1, channels: 3, background } }).png().toBuffer();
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
    fields.writeUInt32BE(1, 4);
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
  const { output, pictures, add } = await inventory(t, { 'animated.png': animated, 'poster.png': poster });
  add('animated.png'); add('poster.png');
  const manifest = await pictures.write(output, 1024 ** 2);
  const [item, separate] = JSON.parse(await readFile(join(output, manifest)));
  assert.deepEqual([item.sourceImage.frameCount, item.sourceImage.renderedFrame], [2, 1]);
  assert.equal(item.sourceImage.sourceSha256, digest(animated));
  assert.deepEqual([separate.sourceImage.frameCount, separate.sourceImage.renderedImage, separate.sourceImage.renderedFrame], [2, 'default', undefined]);
  assert.equal(separate.artifact, item.artifact);
  const png = await readFile(join(output, item.artifact));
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
