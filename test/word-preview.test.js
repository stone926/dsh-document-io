import test from 'node:test';
import assert from 'node:assert/strict';
import sharp from 'sharp';
import { isPngOf, rasterWordPreview } from '../dist/word/word-preview.js';


const limits = { maxImagePixels: 1_000_000, maxImageBytes: 1024 * 1024 };
const solid = (width, height, channels = 3, background = { r: 10, g: 200, b: 30, alpha: 0.5 }) => sharp({ create: { width, height, channels, background } });
const header = async png => { const { format, width, height, space, channels, hasAlpha } = await sharp(png).metadata(); return { format, width, height, space, channels, hasAlpha }; };
const pixel = async png => [...(await sharp(png).ensureAlpha().raw().toBuffer()).subarray(0, 4)];

test('a PNG header states its dimensions and other bytes state none', async () => {
  const png = await solid(5, 3).png().toBuffer();
  assert.equal(isPngOf(png, 5, 3), true);
  assert.equal(isPngOf(png, 3, 5), false);
  assert.equal(isPngOf(png.subarray(0, 23), 5, 3), false);
  assert.equal(isPngOf(await solid(5, 3).jpeg().toBuffer(), 5, 3), false);
  assert.equal(isPngOf(Buffer.alloc(0), 0, 0), false);
});

for (const [name, encode, lossless] of [
  ['PNG', image => image.png(), true], ['JPEG', image => image.jpeg({ quality: 100, chromaSubsampling: '4:4:4' }), false],
  ['WebP', image => image.webp({ lossless: true }), true], ['GIF', image => image.gif(), true], ['TIFF', image => image.tiff({ compression: 'lzw' }), true],
]) {
  test(`a saved ${name} image becomes PNG pixels of its own dimensions`, async () => {
    const source = await encode(solid(7, 4)).toBuffer(), preview = await rasterWordPreview(source, { width: 7, height: 4, ...limits });
    assert.equal(isPngOf(preview, 7, 4), true);
    assert.deepEqual({ format: 'png', width: 7, height: 4, space: 'srgb' }, (({ format, width, height, space }) => ({ format, width, height, space }))(await header(preview)));
    const [r, g, b] = await pixel(preview);
    for (const [actual, expected] of [[r, 10], [g, 200], [b, 30]]) assert.ok(Math.abs(actual - expected) <= (lossless ? 0 : 3), `${name} ${actual} ~ ${expected}`);
  });
}

test('transparency, grey, sixteen-bit and CMYK images keep their pixels in sRGB', async () => {
  const transparent = await rasterWordPreview(await solid(4, 4, 4).png({ palette: true }).toBuffer(), { width: 4, height: 4, ...limits });
  assert.equal((await header(transparent)).hasAlpha, true);
  assert.deepEqual(await pixel(transparent), [10, 200, 30, 128]);
  const grey = await rasterWordPreview(await solid(4, 4).greyscale().png().toBuffer(), { width: 4, height: 4, ...limits });
  const [r, g, b] = await pixel(grey);
  assert.ok(r === g && g === b && r > 100 && r < 200, `grey ${r}`);
  const deep = await solid(4, 4, 3, { r: 128, g: 128, b: 128 }).toColourspace('rgb16').png().toBuffer();
  assert.equal((await sharp(deep).metadata()).depth, 'ushort');
  const eightBit = await rasterWordPreview(deep, { width: 4, height: 4, ...limits });
  assert.equal((await sharp(eightBit).metadata()).depth, 'uchar');
  assert.deepEqual((await pixel(eightBit)).slice(0, 3), [128, 128, 128]);
  const cmyk = await solid(4, 4, 3, { r: 255, g: 0, b: 0 }).toColourspace('cmyk').jpeg({ quality: 100 }).toBuffer();
  assert.equal((await sharp(cmyk).metadata()).space, 'cmyk');
  const converted = await rasterWordPreview(cmyk, { width: 4, height: 4, ...limits });
  assert.equal((await header(converted)).space, 'srgb');
  const [red, green, blue] = await pixel(converted);
  assert.ok(red > 200 && green < 80 && blue < 80, `cmyk red ${[red, green, blue]}`);
});

test('pixels apply source orientation and only the first frame of an animation is read', async () => {
  const tagged = await solid(6, 2).jpeg().withMetadata({ orientation: 6 }).toBuffer();
  assert.equal((await sharp(tagged).metadata()).orientation, 6);
  assert.equal(isPngOf(await rasterWordPreview(tagged, { width: 2, height: 6, ...limits }), 2, 6), true);
  await assert.rejects(rasterWordPreview(tagged, { width: 6, height: 2, ...limits }), { code: 'DOCUMENT_RENDER_FAILED' });
  const frames = Buffer.concat([await solid(3, 3, 3, { r: 255, g: 0, b: 0 }).raw().toBuffer(), await solid(3, 3, 3, { r: 0, g: 0, b: 255 }).raw().toBuffer()]);
  const animated = await sharp(frames, { raw: { width: 3, height: 6, channels: 3, pageHeight: 3 } }).gif({ loop: 0, delay: [100, 100] }).toBuffer();
  assert.equal((await sharp(animated).metadata()).pages, 2);
  const first = await rasterWordPreview(animated, { width: 3, height: 3, ...limits });
  assert.equal(isPngOf(first, 3, 3), true);
  assert.deepEqual((await pixel(first)).slice(0, 3), [255, 0, 0]);
});

test('an image that cannot be decoded safely, or is not what the graph states, has no preview', async () => {
  const png = await solid(8, 8).png({ compressionLevel: 0 }).toBuffer(), failure = { code: 'DOCUMENT_RENDER_FAILED', reason: 'word-image-undecodable' };
  await assert.rejects(rasterWordPreview(Buffer.from('not an image'), { width: 8, height: 8, ...limits }), failure);
  await assert.rejects(rasterWordPreview(Buffer.alloc(0), { width: 8, height: 8, ...limits }), failure);
  await assert.rejects(rasterWordPreview(png.subarray(0, png.length - 40), { width: 8, height: 8, ...limits }), failure);
  await assert.rejects(rasterWordPreview(png, { width: 8, height: 9, ...limits }), failure);
  await assert.rejects(rasterWordPreview(png, { width: 8, height: 8, ...limits, maxImagePixels: 63 }), failure);
  await assert.rejects(rasterWordPreview(png, { width: 8, height: 8, ...limits, maxImageBytes: 32 }), { code: 'DOCUMENT_TOO_LARGE' });
  assert.equal(isPngOf(await rasterWordPreview(png, { width: 8, height: 8, ...limits, maxImagePixels: 64 }), 8, 8), true);
});

test('the preview carries the pixels of the image and none of its metadata', async () => {
  const source = await solid(5, 5).jpeg().withMetadata({ exif: { IFD0: { Copyright: 'private owner', Software: 'private tool' } } }).toBuffer();
  assert.ok(source.includes('private owner'));
  const preview = await rasterWordPreview(source, { width: 5, height: 5, ...limits });
  assert.equal(preview.includes('private owner'), false);
  assert.equal((await sharp(preview).metadata()).exif, undefined);
});
