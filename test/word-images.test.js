import assert from 'node:assert/strict';
import test from 'node:test';
import { createHash } from 'node:crypto';
import { registerHooks } from 'node:module';
import sharp from 'sharp';
import { planWordImage } from '../dist/word/word-images.js';
import { windowsMetafileBackend } from '../dist/office/office-gdiplus.js';
import { placeableWmf, validateEmf } from '../dist/office/office-metafile.js';
import { rasterWordPreview } from '../dist/word/word-preview.js';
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

const comment = [0x0626, 0x000f, 2, 17];
const nextOrigin = [0x020b, 10, 20], nextExtent = [0x020c, 300, 600];

test('标准 WMF 在注释之后采用绘制前生效的正窗口', async () => {
  const origin = [0x020b, 8, 9];
  for (const [changes, bounds] of [
    [[nextOrigin, nextExtent], [20, 10, 620, 310]],
    [[nextExtent, nextOrigin], [20, 10, 620, 310]],
    [[nextExtent], [9, 8, 609, 308]],
  ]) {
    const result = await plan(std([origin, extent, comment, ...changes, draw, eof]));
    assert.equal(result.status, 'ready');
    assert.deepEqual(result.provenance.rasterization.logicalBounds, bounds);
    assert.equal(result.provenance.rasterization.windowPhases, 1);
  }
});

test('标准 WMF 的多阶段窗口在两个后端投射到同一画布', async () => {
  const bytes = std([nextOrigin, extent, [0x02fc, 0, 255, 0, 0], [0x012d, 0],
    [0x041b, 55, 110, 25, 50], [0x020b, 0, 0], nextExtent, [0x041b, 270, 540, 180, 360], eof]);
  const maxImageDimension = 300, maxImagePixels = 300 * 150;
  for (const backend of windowsMetafileBackend ? ['metafile-svg', 'windows-gdiplus'] : ['metafile-svg']) {
    const result = await plan(bytes, { maxImageDimension, maxImagePixels }, backend);
    assert.equal(result.status, 'ready');
    assert.deepEqual(result.provenance.rasterization.logicalBounds, [0, 0, 600, 300]);
    assert.equal(result.provenance.rasterization.windowPhases, 2);
    const png = await rasterWordPreview(bytes, { ...result, maxImageBytes: 1024 ** 2, maxImagePixels, maxImageDimension });
    const { data, info } = await sharp(png).ensureAlpha().raw().toBuffer({ resolveWithObject: true });
    const pixel = (x, y) => [...data.subarray((y * info.width + x) * 4, (y * info.width + x) * 4 + 4)];
    const red = [255, 0, 0, 255], clear = [0, 0, 0, 0];
    assert.deepEqual([pixel(40, 20), pixel(80, 40), pixel(200, 100), pixel(260, 130)], [red, red, red, red]);
    assert.deepEqual([pixel(18, 10), pixel(95, 50), pixel(165, 80), pixel(280, 140)], [clear, clear, clear, clear]);
  }
});

test('分阶段绘制时 WMF 逻辑线宽随窗口比例映射', async () => {
  const bytes = std([nextOrigin, extent, [0x02fa, 0, 10, 0, 255, 0], [0x012d, 0],
    [0x0214, 50, 60], [0x0213, 50, 160],
    [0x020b, 0, 0], nextExtent, [0x0214, 180, 360], [0x0213, 180, 490], eof]);
  const maxImageDimension = 300, maxImagePixels = 300 * 150;
  for (const backend of windowsMetafileBackend ? ['metafile-svg', 'windows-gdiplus'] : ['metafile-svg']) {
    const result = await plan(bytes, { maxImageDimension, maxImagePixels }, backend);
    const png = await rasterWordPreview(bytes, { ...result, maxImageBytes: 1024 ** 2, maxImagePixels, maxImageDimension });
    const { data, info } = await sharp(png).ensureAlpha().raw().toBuffer({ resolveWithObject: true });
    const strokePixels = x => Array.from({ length: info.height }, (_, y) => data[(y * info.width + x) * 4 + 3])
      .filter(alpha => alpha > 127).length;
    assert.deepEqual([strokePixels(80), strokePixels(220)], [10, 5]);
  }
});

test('Placeable WMF 的 SVG 隐式视口处理独立的逻辑原点和范围', async () => {
  const maxImageDimension = 300, maxImagePixels = 300 * 150;
  for (const [mapping, ink, clear] of [
    [[], [70, 40], [50, 25]],
    [[[0x020b, 0, 0]], [90, 50], [70, 35]],
    [[nextExtent], [48, 25], [34, 18]],
    [[nextOrigin, nextExtent], [38, 20], [24, 12]],
  ]) {
    const logical = std([...mapping, [0x02fc, 0, 255, 0, 0], [0x012d, 0], [0x041b, 120, 240, 40, 80], eof]);
    const bytes = placeableWmf(logical, [20, 10, 320, 160]);
    for (const backend of windowsMetafileBackend ? ['metafile-svg', 'windows-gdiplus'] : ['metafile-svg']) {
      const result = await plan(bytes, { maxImageDimension, maxImagePixels }, backend);
      const png = await rasterWordPreview(bytes, { ...result, maxImageBytes: 1024 ** 2, maxImagePixels, maxImageDimension });
      const { data, info } = await sharp(png).ensureAlpha().raw().toBuffer({ resolveWithObject: true });
      const pixel = (x, y) => {
        const at = (Math.floor(y * info.height / 150) * info.width + Math.floor(x * info.width / 300)) * 4;
        return [...data.subarray(at, at + 4)];
      };
      assert.deepEqual(pixel(...ink), [255, 0, 0, 255], `${backend} ${JSON.stringify(mapping)}`);
      assert.ok(pixel(...clear)[3] < 128, `${backend} ${JSON.stringify(mapping)}`);
    }
  }
});

for (const [name, records, pad = [0, 0]] of [
  ['缺少边界', [draw, eof]], ['重复边界', [extent, extent, eof]], ['绘制后更改原点', [extent, draw, [0x020b, 5, 5], eof]],
  ['用坐标后只更改窗口范围', [extent, [0x0214, 2, 5], comment, nextExtent, draw, eof]],
  ['借 PostScript escape 更改前导范围', [extent, [0x0626, 0x0025, 2, 17], nextExtent, draw, eof]],
  ['在配对窗口生效前绘制', [extent, draw, nextOrigin, draw, nextExtent, draw, eof]],
  ['窗口切换后无播放记录', [extent, draw, nextOrigin, nextExtent, eof]],
  ['绘制窗口比例不一致', [extent, draw, nextOrigin, [0x020c, 299, 600], draw, eof]],
  ['绘制窗口切换跨保存状态', [extent, draw, [0x001e], nextOrigin, nextExtent, draw, [0x0127, -1], eof]],
  ['各向同性模式中切换绘制窗口', [[0x0103, 7], extent, draw, nextOrigin, nextExtent, draw, eof]],
  ['各向同性模式中切换前导窗口', [[0x0103, 7], extent, comment, nextExtent, draw, eof]],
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

test('a zero redundant EMF EOF length is repaired for rendering after unambiguous record validation', async () => {
  const bytes = blueEmf();
  bytes.writeUInt32LE(0, bytes.length - 4);
  const sha = digest(bytes);
  const fail = message => { throw new Error(message); };
  assert.throws(() => validateEmf(bytes, fail), /end record/);
  for (const backend of new Set(['metafile-svg', expectedMetafileBackend])) {
    const ready = await plan(bytes, { maxImageDimension: 120 }, backend);
    assert.equal(ready.status, 'ready');
    assert.deepEqual(ready.provenance.previewRepair, { field: 'EMR_EOF.SizeLast', offset: bytes.length - 4, original: 0, value: 20 });
    assert.equal(ready.provenance.sourceSha256, sha);
    const png = await rasterWordPreview(bytes, { ...ready, maxImageDimension: 120, maxImagePixels: 14400, maxImageBytes: 1024 ** 2 });
    const pixel = await sharp(png).extract({ left: 60, top: 36, width: 1, height: 1 }).ensureAlpha().raw().toBuffer();
    assert.deepEqual([...pixel], [0, 0, 255, 255]);
    assert.equal(digest(bytes), sha);
  }
  for (const [position, value] of [[-4, 21], [-8, 7], [-12, 2], [-16, 16], [-20, 19], [52, 3], [108, 105]]) {
    const bad = Buffer.from(bytes);
    bad.writeUInt32LE(value, position < 0 ? bad.length + position : position);
    assert.equal((await plan(bad)).status, 'unavailable');
  }
});

test('trailing EMR_DELETEOBJECT cleanup records past declared nRecords are repaired for preview rendering', async () => {
  const base = blueEmf();
  const declaredCount = base.readUInt32LE(52);
  const eof = base.subarray(base.length - 20);
  const delObj = Buffer.alloc(12);
  delObj.writeUInt32LE(40, 0); // EMR_DELETEOBJECT
  delObj.writeUInt32LE(12, 4);
  delObj.writeUInt32LE(1, 8);
  const bytes = Buffer.concat([base.subarray(0, base.length - 20), delObj, eof]);
  bytes.writeUInt32LE(bytes.length, 48); // nBytes updated, nRecords left at declaredCount (missing 1 cleanup record)
  const sha = digest(bytes);
  const fail = message => { throw new Error(message); };
  assert.throws(() => validateEmf(bytes, fail), /end record/);
  for (const backend of new Set(['metafile-svg', expectedMetafileBackend])) {
    const ready = await plan(bytes, { maxImageDimension: 120 }, backend);
    assert.equal(ready.status, 'ready');
    assert.deepEqual(ready.provenance.previewRepair, { field: 'EMR_HEADER.nRecords', offset: 52, original: declaredCount, value: declaredCount + 1 });
    assert.equal(ready.provenance.sourceSha256, sha);
    const png = await rasterWordPreview(bytes, { ...ready, maxImageDimension: 120, maxImagePixels: 14400, maxImageBytes: 1024 ** 2 });
    const pixel = await sharp(png).extract({ left: 60, top: 36, width: 1, height: 1 }).ensureAlpha().raw().toBuffer();
    assert.deepEqual([...pixel], [0, 0, 255, 255]);
  }
});

test('Placeable WMF containing WMFC embedded EMF and EMF containing EMR_COMMENT_MULTIFORMATS validate and render cleanly', async () => {
  const emf = blueEmf();

  // 1. Placeable WMF with MS-WMF 2.3.6.25 WMFC embedded EMF chunks
  let xor = 0xffff;
  for (let at = 0; at < emf.length; at += 2) xor ^= emf.readUInt16LE(at);
  const split = (emf.length >> 1) & ~1;
  const parts = [emf.subarray(0, split), emf.subarray(split)];
  const commentRecords = parts.map((chunk, i) => {
    const hdr = Buffer.alloc(34);
    hdr.write('WMFC', 0, 'latin1');
    hdr.writeUInt32LE(1, 4);
    hdr.writeUInt32LE(0x10000, 8);
    hdr.writeUInt16LE(i === 0 ? xor : 0, 12);
    hdr.writeUInt32LE(0, 14);
    hdr.writeUInt32LE(parts.length, 18);
    hdr.writeUInt32LE(chunk.length, 22);
    hdr.writeUInt32LE(i === 0 ? parts[1].length : 0, 26);
    hdr.writeUInt32LE(emf.length, 30);
    const payload = Buffer.concat([hdr, chunk]);
    const rec = Buffer.alloc(10 + payload.length);
    rec.writeUInt32LE(rec.length / 2, 0);
    rec.writeUInt16LE(0x0626, 4);
    rec.writeUInt16LE(0x000f, 6);
    rec.writeUInt16LE(payload.length, 8);
    payload.copy(rec, 10);
    return rec;
  });
  const eofRec = Buffer.from([3, 0, 0, 0, 0, 0]);
  const wmfHeader = Buffer.alloc(18);
  wmfHeader.writeUInt16LE(1, 0);
  wmfHeader.writeUInt16LE(9, 2);
  wmfHeader.writeUInt16LE(0x300, 4);
  const wmfBody = Buffer.concat([wmfHeader, ...commentRecords, eofRec]);
  wmfBody.writeUInt32LE(wmfBody.length / 2, 6);
  wmfBody.writeUInt32LE(Math.max(...commentRecords.map(r => r.length / 2)), 12);
  const wrapped = placeableWmf(wmfBody, [0, 0, 200, 120]);
  for (const backend of new Set(['metafile-svg', expectedMetafileBackend])) {
    const ready = await plan(wrapped, { maxImageDimension: 120 }, backend);
    assert.equal(ready.status, 'ready');
    assert.equal(ready.provenance.sourceContainer, 'placeable-wmf-embedded-emf');
    assert.equal(ready.provenance.embeddedEmf.records, 2);
    const png = await rasterWordPreview(wrapped, { ...ready, maxImageDimension: 120, maxImagePixels: 14400, maxImageBytes: 1024 ** 2 });
    const pixel = await sharp(png).extract({ left: 60, top: 36, width: 1, height: 1 }).ensureAlpha().raw().toBuffer();
    assert.deepEqual([...pixel], [0, 0, 255, 255]);
  }
  // Corrupting the WMFC checksum rejects the embedded EMF
  const badWmf = Buffer.from(wrapped);
  badWmf[22 + 18 + 22] ^= 1;
  assert.equal((await plan(badWmf)).status, 'unavailable');

  // 2. EMF containing MS-EMF 2.3.3.4.2 EMR_COMMENT_MULTIFORMATS (0x40000004)
  const pdfStub = Buffer.from('%PDF-1.4\n%%EOF\n', 'latin1');
  const dataLen = 44 + pdfStub.length;
  const paddedDataLen = (dataLen + 3) & ~3;
  const mfRec = Buffer.alloc(12 + paddedDataLen);
  mfRec.writeUInt32LE(70, 0);              // EMR_COMMENT
  mfRec.writeUInt32LE(mfRec.length, 4);
  mfRec.writeUInt32LE(dataLen, 8);         // DataSize
  mfRec.writeUInt32LE(0x43494447, 12);     // "GDIC"
  mfRec.writeUInt32LE(0x40000004, 16);     // EMR_COMMENT_MULTIFORMATS
  mfRec.writeUInt32LE(1, 36);              // CountFormats = 1
  mfRec.write(' PDF', 40, 'latin1');       // Signature
  mfRec.writeUInt32LE(1, 44);              // Version
  mfRec.writeUInt32LE(pdfStub.length, 48); // SizeData
  mfRec.writeUInt32LE(44, 52);             // offData
  pdfStub.copy(mfRec, 56);
  const headerSize = emf.readUInt32LE(4);
  const emfWithMf = Buffer.concat([emf.subarray(0, headerSize), mfRec, emf.subarray(headerSize)]);
  emfWithMf.writeUInt32LE(emfWithMf.length, 48);
  emfWithMf.writeUInt32LE(emf.readUInt32LE(52) + 1, 52);
  assert.equal(validateEmf(emfWithMf, message => { throw new Error(message); }), emfWithMf.length);
  const mfReady = await plan(emfWithMf, { maxImageDimension: 120 });
  assert.equal(mfReady.status, 'ready');
  // Out-of-bounds EmrFormat offData/sizeData is rejected
  const badMf = Buffer.from(emfWithMf);
  badMf.writeUInt32LE(9999, headerSize + 48);
  assert.equal((await plan(badMf)).status, 'unavailable');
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

