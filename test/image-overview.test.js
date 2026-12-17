import assert from 'node:assert/strict';
import test from 'node:test';
import sharp from 'sharp';
import { composeOverview } from '../dist/image/overview.js';

test('bounded overview preserves panel order and artwork, with captions treated as plain text', async () => {
  const panels = await Promise.all(['red', 'blue'].map(async (background, index) => ({
    caption: index ? 'X & Y <test>!C1:D3' : 'A1:B2',
    image: await sharp({ create: { width: 240, height: 140, channels: 3, background } }).png().toBuffer(),
  })));
  const request = { panels, maxImageDimension: 260, maxImagePixels: 40_000, maxImageBytes: 200_000 };
  const { image, width, height } = await composeOverview(request, 'image/png');
  assert.ok(width <= request.maxImageDimension && height <= request.maxImageDimension);
  assert.ok(width * height <= request.maxImagePixels);
  const data = await sharp(image).removeAlpha().raw().toBuffer();
  const at = (x, y) => {
    const i = 3 * (Math.floor(y * height) * width + Math.floor(x * width));
    return [...data.subarray(i, i + 3)];
  };
  const stacked = height > width;
  assert.deepEqual(stacked ? at(0.5, 0.33) : at(0.25, 0.67), [255, 0, 0]);
  assert.deepEqual(stacked ? at(0.5, 0.83) : at(0.75, 0.67), [0, 0, 255]);
  await assert.rejects(composeOverview({ ...request, maxImageBytes: image.length - 1 }, 'image/png'),
    { code: 'DOCUMENT_TOO_LARGE' });
});
