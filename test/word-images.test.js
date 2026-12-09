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

test('标准 WMF 的嵌套设备上下文恢复保留已验证的逻辑窗口', async () => {
  const save = [0x001e];
  for (const target of [-2, 1]) {
    const result = await plan(std([extent, save, save, draw, [0x0127, target], draw, eof]));
    assert.equal(result.status, 'ready');
    assert.deepEqual(result.provenance.rasterization.logicalBounds, [0, 0, 300, 150]);
  }
});

for (const [name, records, pad = [0, 0]] of [
  ['缺少边界', [draw, eof]], ['重复边界', [extent, extent, eof]], ['绘制后更改原点', [extent, draw, [0x020b, 5, 5], eof]],
  ['变更 viewport', [extent, [0x020d, 1, 1], eof]], ['非规范 EOF', [extent, [0x0100]]],
  ['建立窗口前保存状态', [[0x001e], extent, [0x0127, -1], eof]],
  ['保存默认原点后更改原点', [extent, [0x001e], [0x020b, 1, 2], [0x0127, -1], eof]],
  ['保存状态后改写映射', [extent, [0x001e], [0x0103, 8], [0x0127, -1], eof]],
  ['非规范保存与恢复记录', [extent, [0x011e], [0x0127, -1], eof]],
  ['带额外参数的恢复记录', [extent, [0x001e], [0x0127, -1, 0], eof]],
  ['越过保存栈的相对状态', [extent, [0x001e], [0x0127, -2], eof]],
  ['越过保存栈的绝对状态', [extent, [0x001e], [0x0127, 2], eof]],
  ['引用已释放的保存状态', [extent, [0x001e], [0x0127, -1], [0x0127, -1], eof]],
  ['未闭合', [extent, draw]], ['非正边长', [[0x020c, -5, 1], eof]], ['合计 padding 超预算', [extent, draw, eof], [512 * 1024, 512 * 1024 + 2]],
]) test(`标准 WMF 规划拒绝${name}`, async () => {
  const result = await plan(std(records, ...pad));
  assert.equal(result.status, 'unavailable'); assert.equal(result.details.failureReason, 'standard-wmf-frame-or-records-unverified');
});

test('WMF SVG 裁剪取交集并随设备上下文恢复', async () => {
  const save = [0x001e], restore = [0x0127, -1];
  const fill = (h, w, y, x) => [0x061d, 0x0021, 0x00f0, h, w, y, x];
  const bytes = std([extent, [0x02fc, 0, 255, 0, 0], [0x012d, 0],
    save, [0x0416, 150, 60, 0, 0], save, [0x0416, 150, 90, 0, 30], fill(40, 150, 0, 0),
    restore, fill(40, 150, 40, 0), restore, fill(40, 150, 80, 0), eof]);
  const maxImageDimension = 300, maxImagePixels = 300 * 150;
  const result = await plan(bytes, { maxImageDimension, maxImagePixels }, 'metafile-svg');
  const png = await rasterWordPreview(bytes, { ...result, maxImageBytes: 1024 ** 2, maxImagePixels, maxImageDimension });
  const pixels = await sharp(png).ensureAlpha().raw().toBuffer();
  const pixel = (x, y) => [...pixels.subarray((y * 300 + x) * 4, (y * 300 + x) * 4 + 4)];
  const clear = [0, 0, 0, 0], red = [255, 0, 0, 255];
  assert.deepEqual([pixel(10, 20), pixel(40, 20), pixel(70, 20)], [clear, red, clear]);
  assert.deepEqual([pixel(10, 60), pixel(40, 60), pixel(70, 60)], [red, red, clear]);
  assert.deepEqual([pixel(10, 100), pixel(40, 100), pixel(70, 100)], [red, red, red]);
});

test('WMF SVG 用源 1bpp DIB 调色板和位行平铺 PATCOPY', async () => {
  const dib = Buffer.alloc(56);
  dib.writeUInt32LE(40); dib.writeInt32LE(2, 4); dib.writeInt32LE(2, 8);
  dib.writeUInt16LE(1, 12); dib.writeUInt16LE(1, 14);
  dib.writeUInt32LE(0x00ff0000, 40); dib.writeUInt32LE(0x000000ff, 44);
  dib[48] = 0x80; dib[52] = 0x40;
  const words = Array.from({ length: dib.length / 2 }, (_, index) => dib.readInt16LE(index * 2));
  const bytes = std([extent, [0x0142, 5, 0, ...words], [0x012d, 0], [0x061d, 0x0021, 0x00f0, 30, 30, 0, 0], eof]);
  const maxImageDimension = 300, maxImagePixels = 300 * 150;
  const result = await plan(bytes, { maxImageDimension, maxImagePixels }, 'metafile-svg');
  const png = await rasterWordPreview(bytes, { ...result, maxImageBytes: 1024 ** 2, maxImagePixels, maxImageDimension });
  const pixels = await sharp(png).ensureAlpha().raw().toBuffer();
  const pixel = (x, y) => [...pixels.subarray((y * 300 + x) * 4, (y * 300 + x) * 4 + 4)];
  const red = [255, 0, 0, 255], blue = [0, 0, 255, 255];
  assert.deepEqual([pixel(10, 10), pixel(11, 10), pixel(12, 10), pixel(10, 11), pixel(11, 11)], [red, blue, red, blue, red]);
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

test('WMF allows bounded PostScript passthrough escapes and preamble isotropic/anisotropic mapping modes', async () => {
  const psIgnore = [0x0626, 0x0026, 2, 1];
  const psData = [0x0626, 0x0025, 4, 0x4525, 0x5350];
  for (const mode of [7, 8]) {
    const bytes = std([[0x0103, mode], [0x020b, 10, 20], extent, psIgnore, psData, draw, eof]);
    const result = await plan(bytes);
    assert.equal(result.status, 'ready');
    assert.deepEqual(result.provenance.rasterization.logicalBounds, [20, 10, 320, 160]);
  }
  assert.equal((await plan(std([[0x0103, 1], extent, draw, eof]))).status, 'unavailable');
  assert.equal((await plan(std([[0x0103, 8], [0x0103, 8], extent, draw, eof]))).status, 'unavailable');
  assert.equal((await plan(std([extent, [0x0626, 0x0099, 2, 1], draw, eof]))).status, 'unavailable');
});

test('EMF validates embedded WMF comments in EMR_COMMENT_WINDOWS_METAFILE records', async () => {
  const base = blueEmf();
  const embeddedWmf = std([extent, draw, eof]);
  const wmfPad = (4 - (embeddedWmf.length % 4)) % 4;
  const dataSize = 24 + embeddedWmf.length;
  const recSize = 12 + dataSize + wmfPad;
  const comment = Buffer.alloc(recSize);
  comment.writeUInt32LE(70, 0);
  comment.writeUInt32LE(recSize, 4);
  comment.writeUInt32LE(dataSize, 8);
  comment.writeUInt32LE(0x43494447, 12);
  comment.writeUInt32LE(0x80000001, 16);
  comment.writeUInt16LE(0x0300, 20);
  comment.writeUInt32LE(embeddedWmf.length, 32);
  embeddedWmf.copy(comment, 36);
  const headerSize = base.readUInt32LE(4);
  const withValid = Buffer.concat([base.subarray(0, headerSize), comment, base.subarray(headerSize)]);
  withValid.writeUInt32LE(withValid.length, 48);
  withValid.writeUInt32LE(base.readUInt32LE(52) + 1, 52);
  assert.equal((await plan(withValid)).status, 'ready');
  const withCorrupt = Buffer.from(withValid);
  withCorrupt.writeUInt16LE(0x9999, headerSize + 36);
  assert.equal((await plan(withCorrupt)).status, 'unavailable');
});

