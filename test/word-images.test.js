import assert from 'node:assert/strict';
import test from 'node:test';
import { createHash } from 'node:crypto';
import { registerHooks } from 'node:module';
import sharp from 'sharp';
import { planWordImage } from '../dist/word-images.js';
import { windowsMetafileBackend } from '../dist/office-gdiplus.js';
import { rasterWordPreview } from '../dist/word-preview.js';
import { bitmap24, blueEmf, redWmf, standardWmf as std } from './office-image-fixtures.js';
import { buildLimits } from './word-docx-fixture.js';

const expectedMetafileBackend = windowsMetafileBackend ? 'windows-gdiplus' : 'metafile-svg';

const extent = [0x020c, 150, 300], draw = [0x041b, 150, 300, 0, 0], eof = [0];
const plan = (data, config = {}, canRender = true) => planWordImage(data, buildLimits(config), canRender);
const digest = data => createHash('sha256').update(data).digest('hex');

test('Word plans admitted original rasters without loading the PNG conversion backend', async () => {
  const raster = sharp({ create: { width: 21, height: 11, channels: 3, background: 'white' } });
  const source = await Promise.all(['png', 'jpeg', 'gif', 'webp'].map(format => raster.clone().toFormat(format).toBuffer()));
  let loads = 0;
  const hook = registerHooks({ resolve(specifier, context, next) {
    if (specifier === 'sharp' && context.parentURL?.endsWith('/sharp-runtime.js')) {
      loads++;
      throw new Error('Sharp is unavailable');
    }
    return next(specifier, context);
  } });
  try {
    for (const bytes of source) assert.ok((await plan(bytes)).original);
    assert.equal(loads, 0);
    await assert.rejects(rasterWordPreview(source[1], { width: 21, height: 11, maxImageBytes: 1024, maxImagePixels: 231 }),
      { code: 'DOCUMENT_BACKEND_UNAVAILABLE' });
    assert.equal(loads, 1);
  } finally { hook.deregister(); }
});

test('标准 WMF 的逻辑尺寸、原点和 padding 来源独立于输出分辨率', async () => {
  const bytes = std([[0x020b, 1, 2], extent, draw, eof], 4, 8), result = await plan(bytes);
  assert.deepEqual([result.status, result.backend, result.width, result.height], ['ready', expectedMetafileBackend, 1024, 512]);
  const proof = result.provenance;
  assert.equal(proof.sourceSha256, digest(bytes)); assert.equal(proof.sourceBytes, bytes.length);
  assert.equal(proof.sourceDpi, undefined); assert.deepEqual(proof.rasterization.logicalBounds, [2, 1, 302, 151]);
  assert.equal(proof.rasterization.ignoredTrailingZeroPaddingBytes, 12);
  const bounded = await plan(bytes, { maxImageDimension: 40 });
  assert.deepEqual([bounded.width, bounded.height, bounded.provenance.rasterization.budgetLimited], [40, 20, true]);
  assert.equal((await plan(bytes, {}, false)).details.failureReason, 'metafile-renderer-unavailable');
});
for (const [name, records, pad = [0, 0]] of [
  ['缺少边界', [draw, eof]], ['重复边界', [extent, extent, eof]], ['绘制后更改原点', [extent, draw, [0x020b, 5, 5], eof]],
  ['变更 viewport', [extent, [0x020d, 1, 1], eof]], ['非规范 EOF', [extent, [0x0100]]],
  ['未闭合', [extent, draw]], ['非正边长', [[0x020c, -5, 1], eof]], ['合计 padding 超预算', [extent, draw, eof], [512 * 1024, 512 * 1024 + 2]],
]) test(`标准 WMF 规划拒绝${name}`, async () => {
  const result = await plan(std(records, ...pad));
  assert.equal(result.status, 'unavailable'); assert.equal(result.details.failureReason, 'standard-wmf-frame-or-records-unverified');
});

for (const format of ['png', 'jpeg', 'gif', 'webp', 'tiff']) test(`${format} 预览计划绑定保存图片的完整摘要和首帧尺寸`, async () => {
  const bytes = await sharp({ create: { width: 21, height: 11, channels: 3, background: 'white' } })[format]().toBuffer();
  const result = await plan(bytes, {}, false);
  assert.deepEqual([result.status, result.backend, result.width, result.height], ['ready', 'sharp', 21, 11]);
  assert.equal(result.provenance.sourceSha256, digest(bytes));
  assert.equal((await plan(bytes, { maxImagePixels: 230 })).status, 'too-large');
  assert.equal((await plan(bytes, { maxImageDimension: 20 })).status, 'too-large');
});

test('BMP 两种行序生成相同像素并检查像素区边界', async () => {
  for (const topDown of [true, false]) {
    const bytes = bitmap24(topDown), result = await plan(bytes, {}, false);
    assert.deepEqual([result.backend, result.width, result.height], ['bmp', 3, 2]);
    assert.ok(Math.abs(result.provenance.sourceDpi[0] - 96) < 0.1);
    const png = await rasterWordPreview(bytes, { ...result, maxImageBytes: 1024, maxImagePixels: 6 });
    const pixels = await sharp(png).ensureAlpha().raw().toBuffer();
    assert.deepEqual([...pixels.subarray(0, 12)], [255, 0, 0, 255, 0, 255, 0, 255, 0, 0, 255, 255]);
    assert.equal((await plan(bytes.subarray(0, bytes.length - 1))).status, 'unavailable');
  }
  assert.equal((await plan(Buffer.from('<svg/>'))).status, 'unavailable');
});

test('EMF 记录数量、边界及设备 escape 在调用原生渲染前核对', async () => {
  const bytes = blueEmf();
  const ready = await plan(bytes);
  assert.equal(ready.backend, expectedMetafileBackend);
  const disabled = await plan(bytes, {}, false);
  assert.equal(disabled.details.failureReason, 'metafile-renderer-unavailable');
  assert.equal(disabled.details.sourceSha256, digest(bytes));
  for (const corrupt of [data => data.writeUInt32LE(3, 52), data => data.writeUInt32LE(106, 108), data => data.writeUInt32LE(3, 112)]) {
    const modified = Buffer.from(bytes);
    corrupt(modified);
    assert.equal((await plan(modified)).status, 'unavailable');
  }
});

test('Windows WMF 和 EMF 原生播放产生有内容的像素及透明背景', { skip: process.platform !== 'win32' }, async () => {
  for (const [bytes, color] of [[redWmf(), [255, 0, 0, 255]], [blueEmf(), [0, 0, 255, 255]]]) {
    const result = await plan(bytes, { maxImageDimension: 96 }), maxImagePixels = 96 ** 2;
    const png = await rasterWordPreview(bytes, { ...result, maxImageBytes: 1024 ** 2, maxImagePixels, maxImageDimension: 96 });
    const { data, info: { width, height } } = await sharp(png).ensureAlpha().raw().toBuffer({ resolveWithObject: true });
    const center = ((height >> 1) * width + (width >> 1)) * 4;
    assert.deepEqual([...data.subarray(center, center + 4)], color);
    assert.equal(data[3], 0);
  }
});
