import assert from 'node:assert/strict';
import test from 'node:test';
import { createHash } from 'node:crypto';
import sharp from 'sharp';
import { planWordImage } from '../dist/word-images.js';
import { buildLimits } from './word-docx-fixture.js';

function std(records, inside = 0, outside = 0) {
  const parts = records.map(([type, ...args]) => {
    const record = Buffer.alloc(6 + args.length * 2);
    record.writeUInt32LE(record.length / 2); record.writeUInt16LE(type, 4);
    args.forEach((value, i) => record.writeInt16LE(value, 6 + i * 2));
    return record;
  });
  const header = Buffer.alloc(18);
  header.writeUInt16LE(1); header.writeUInt16LE(9, 2); header.writeUInt16LE(0x300, 4);
  header.writeUInt32LE(9 + (parts.reduce((n, p) => n + p.length, 0) + inside) / 2, 6);
  header.writeUInt32LE(Math.max(...parts.map(p => p.length / 2)), 12);
  return Buffer.concat([header, ...parts, Buffer.alloc(inside + outside)]);
}
const extent = [0x020c, 150, 300], draw = [0x041b, 150, 300, 0, 0], eof = [0];
const plan = (data, config = {}, canRender = true) => planWordImage(data, buildLimits(config), canRender);
const digest = data => createHash('sha256').update(data).digest('hex');

test('标准 WMF 的逻辑尺寸、原点和 padding 来源独立于输出分辨率', async () => {
  const bytes = std([[0x020b, 1, 2], extent, draw, eof], 4, 8), result = await plan(bytes);
  assert.deepEqual([result.status, result.backend, result.width, result.height], ['ready', 'pillow', 1024, 512]);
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

test('BMP 的顶向下像素网格按正高度交给 Pillow', async () => {
  const bytes = Buffer.alloc(62); bytes.write('BM'); bytes.writeUInt32LE(40, 14); bytes.writeInt32LE(3, 18); bytes.writeInt32LE(-2, 22);
  bytes.writeInt32LE(3780, 38); bytes.writeInt32LE(3780, 42);
  const result = await plan(bytes);
  assert.deepEqual([result.backend, result.width, result.height], ['pillow', 3, 2]);
  assert.ok(Math.abs(result.provenance.sourceDpi[0] - 96) < 0.1);
  assert.equal((await plan(Buffer.from('<svg/>'))).status, 'unavailable');
});
