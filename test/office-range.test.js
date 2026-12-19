import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtemp, writeFile, rm, readdir, readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { fileURLToPath } from 'node:url';
import { Context } from '@deepseek-ai/cordis';
import { OfficeKitError } from '@deepseek-ai/dsh-office-kit';
import { OfficeHost } from '../dist/office/office-host.js';
import { DocumentError } from '../dist/errors.js';
import { prepareWorksheetRaster, renderCheckedWorksheet } from '../dist/xlsx/worksheet-range-input.js';
import { OfficeRangeRenderer } from '../dist/office/office-range-renderer.js';
import { Config, resolveAdapterCaps } from '../dist/config.js';
import { DocumentService } from '../dist/document-service.js';
import { generateRangeFixtures } from '../scripts/generate-office-range.mjs';
import { rangePixelCounts } from './image-pixels.js';
import { hideLegacyFixtureSheet } from './legacy-xls-fixture.js';
import { nativeOfficeTest } from './native-office-scratch.js';

const hash = value => createHash('sha256').update(value).digest('hex');
async function temporary(t) {
  const directory = await mkdtemp(join(tmpdir(), 'dsh-range-test-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  return directory;
}
function png(width = 100, height = 50) {
  const data = Buffer.alloc(33);
  Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]).copy(data);
  data.writeUInt32BE(13, 8); data.write('IHDR', 12); data.writeUInt32BE(width, 16); data.writeUInt32BE(height, 20);
  return data;
}
async function fixture(t, change) {
  const directory = await temporary(t), file = join(directory, 'source.xlsx');
  const bytes = Buffer.from('test-only controlled input'); await writeFile(file, bytes);
  const snapshot = { directory, file, hash: hash(bytes), version: 'v1' };
  const provider = { calls: [], generation: 'provider-one',
    async renderImages(request, signal) {
      this.calls.push(request);
      assert.equal(request.maxImages, 1);
      assert.equal(request.source.version, snapshot.version);
      assert.ok(request.source.key.includes(snapshot.hash));
      assert.ok(!request.source.key.includes(snapshot.file));
      assert.ok(!('inputPath' in request || 'outputDir' in request || 'pages' in request));
      const input = await request.source.read(signal ?? new AbortController().signal, bytes.length);
      assert.equal(input.version, snapshot.version);
      assert.equal(hash(input.bytes), snapshot.hash);
      const result = { dpi: request.dpi, pageCount: 2, missingFonts: [], images: [
        { sheet: request.sheet, range: request.range, png: png(), width: 100, height: 50 },
      ] };
      return change ? change(result, request, signal) : result;
    } };
  const host = new OfficeHost(() => provider);
  return { snapshot, provider, host, renderer: new OfficeRangeRenderer({ host }) };
}

test('R refuses missing shared service and invalid selection before host work', async t => {
  const f = await fixture(t);
  await assert.rejects(new OfficeRangeRenderer().health(), { code: 'DOCUMENT_BACKEND_UNAVAILABLE' });
  await assert.rejects(f.renderer.render(f.snapshot, { sheet: '预算 表', range: 'A:A' }), { code: 'INVALID_ARGS' });
  await assert.rejects(f.renderer.render(f.snapshot, { range: 'A1:D6' }), { code: 'INVALID_ARGS' });
  await assert.rejects(f.renderer.render(f.snapshot, { sheet: '预算 表', range: 'A1:D6', dpi: 96.5 }), { code: 'INVALID_ARGS' });
  assert.equal(f.provider.calls.length, 0);
  delete f.provider.renderImages;
  await assert.rejects(f.renderer.health(), { code: 'DOCUMENT_BACKEND_UNAVAILABLE' });
});

test('R uses the provider generation lookup and invokes the mounted image capability', async t => {
  const f = await fixture(t);
  delete f.provider.generation;
  await assert.rejects(f.renderer.health(), { code: 'DOCUMENT_BACKEND_UNAVAILABLE' });
  const { signal } = new AbortController();
  f.provider.getGeneration = requestSignal => {
    assert.equal(requestSignal, signal);
    return 'remote-generation';
  };
  assert.equal((await f.renderer.health(signal)).generation, 'remote-generation');
  assert.equal(f.provider.calls.length, 0);
  const rendered = await f.renderer.render(f.snapshot, { sheet: '预算 表', range: 'A1:D6', signal });
  assert.equal(rendered.range, 'A1:D6');
  assert.equal(f.provider.calls.length, 1);
});

test('R reports provider engine unavailability and rejects output from a cancelled request', async t => {
  const selection = { sheet: '预算 表', range: 'A1:D6' };
  const unavailable = await fixture(t, () => { throw new OfficeKitError('unavailable', 'No engine installed'); });
  await assert.rejects(unavailable.renderer.render(unavailable.snapshot, selection),
    { code: 'DOCUMENT_BACKEND_UNAVAILABLE', stage: 'rasterize', reason: 'unavailable' });
  assert.equal(unavailable.provider.calls.length, 1);
  const providerCancellation = await fixture(t, () => { throw new DOMException('Office Kit stopped', 'AbortError'); });
  await assert.rejects(providerCancellation.renderer.render(providerCancellation.snapshot, selection), { code: 'FS_ABORTED' });
  const controller = new AbortController();
  const callerCancellation = await fixture(t, result => {
    controller.abort();
    return result;
  });
  await assert.rejects(callerCancellation.renderer.render(callerCancellation.snapshot, { ...selection, signal: controller.signal }),
    { code: 'FS_ABORTED' });
});

test('R keys image identity to the mounted provider generation and rejects a stale preflight generation', async t => {
  const f = await fixture(t);
  const health = await f.renderer.health();
  assert.equal(health.generation, 'provider-one');
  const selection = { sheet: '预算 表', range: 'A1:D6' };
  const before = await f.renderer.render(f.snapshot, { ...selection, expectedGeneration: health.generation });
  assert.equal((await f.renderer.render(f.snapshot, selection)).renderFingerprint, before.renderFingerprint);
  f.provider.generation = 'provider-two';
  await assert.rejects(f.renderer.render(f.snapshot, { ...selection, expectedGeneration: health.generation }), { code: 'DOCUMENT_BACKEND_CHANGED', retryable: true });
  assert.equal(f.provider.calls.length, 2);
  assert.notEqual((await f.renderer.render(f.snapshot, selection)).renderFingerprint, before.renderFingerprint);
  const changeDuringRender = await fixture(t, result => {
    changeDuringRender.provider.generation = 'replacement';
    return result;
  });
  await assert.rejects(changeDuringRender.renderer.render(changeDuringRender.snapshot, selection), { code: 'DOCUMENT_BACKEND_CHANGED' });
});

test('R validates deferred source/selection/PNG budgets and records raster dimensions and DPI', async t => {
  const f = await fixture(t);
  const image = await f.renderer.render(f.snapshot, { sheet: '预算 表', range: '$a$1:$d$6', imageLimits: { maxImagePixels: 5000, maxImageDimension: 100 } });
  assert.equal(image.sheet, '预算 表'); assert.equal(image.range, 'A1:D6'); assert.equal(image.pageKind, 'worksheet-range');
  assert.equal(image.coordinateSpace, 'worksheet-cell'); assert.equal(image.representation, 'saved-workbook-grid');
  assert.equal(image.renderer, 'dsh-office-kit-range');
  assert.deepEqual({ width: image.width, height: image.height, dpi: image.dpi }, { width: 100, height: 50, dpi: 144 });
  assert.equal(image.sourceSha256, f.snapshot.hash); assert.equal(image.image.length, 33);
  assert.equal(image.imageSha256, hash(image.image));
  assert.ok(!('page' in image || 'rectangle' in image)); assert.deepEqual(await readdir(f.snapshot.directory), ['source.xlsx']);
  assert.equal(f.provider.calls[0].maxPixels, 5000); assert.equal(f.provider.calls[0].maxDimension, 100);
  const another = await f.renderer.render(f.snapshot, { sheet: '预算 表', range: 'B6', dpi: 96 });
  assert.equal(f.provider.calls[1].range, 'B6:B6'); assert.equal(another.range, 'B6');
  assert.notEqual(image.renderFingerprint, another.renderFingerprint);
});

test('R refuses changed input, bad raster metadata, wrong sheet/range, and multi-image results without partial output', async t => {
  const changes = [
    result => ({ ...result, dpi: result.dpi + 1 }),
    result => ({ ...result, pageCount: 0 }),
    result => ({ ...result, images: [{ ...result.images[0], png: 'not PNG bytes' }] }),
    result => ({ ...result, images: [{ ...result.images[0], width: 99 }] }),
    result => ({ ...result, images: [{ ...result.images[0], sheet: 'Other sheet' }] }),
    result => ({ ...result, images: [{ ...result.images[0], range: 'A1:D7' }] }),
    result => ({ ...result, images: [{ ...result.images[0], page: 1 }] }),
    result => ({ ...result, images: [result.images[0], result.images[0]] }),
    result => ({ ...result, images: [] }),
  ];
  for (const change of changes) {
    const f = await fixture(t, change);
    await assert.rejects(f.renderer.render(f.snapshot, { sheet: '预算 表', range: 'A1:D6' }));
    assert.deepEqual(await readdir(f.snapshot.directory), ['source.xlsx']);
  }
  const unverified = await fixture(t);
  unverified.provider.renderImages = async ({ sheet, range, dpi }) => ({ dpi, pageCount: 2, missingFonts: [], images: [
    { sheet, range, png: png(), width: 100, height: 50 },
  ] });
  await assert.rejects(unverified.renderer.render(unverified.snapshot, { sheet: '预算 表', range: 'A1:D6' }), { code: 'DOCUMENT_INVALID_OUTPUT' });
  const changed = await fixture(t); await writeFile(changed.snapshot.file, 'x'.repeat('test-only controlled input'.length));
  await assert.rejects(changed.renderer.render(changed.snapshot, { sheet: '预算 表', range: 'A1:D6' }), { code: 'DOCUMENT_SOURCE_CHANGED' });
});

const real = process.env.DSH_DOCUMENT_RANGE_REAL === '1';
async function realProvider(t, root) {
  const { default: OfficeKit } = await import('@deepseek-ai/dsh-office-kit');
  const ctx = new Context();
  t.after(() => ctx.fiber.dispose());
  const provider = new OfficeKit(ctx, OfficeKit.Config({ outputDirectory: join(root, 'office-outputs'),
    timeoutMs: 120000, maxInputBytes: 16 * 1024 * 1024, maxOutputBytes: 32 * 1024 * 1024 }));
  await ctx.fiber.await();
  return provider;
}

test('R encoded attachment limits give a recoverable range budget error and missing fonts remain visible', async t => {
  const bounded = await fixture(t);
  await assert.rejects(bounded.renderer.render(bounded.snapshot, { sheet: '预算 表', range: 'A1:D6', imageLimits: { maxImageBytes: 32 } }),
    { code: 'DOCUMENT_TOO_LARGE', reason: 'range-too-large' });
  assert.deepEqual(await readdir(bounded.snapshot.directory), ['source.xlsx']);
  assert.equal(bounded.provider.calls[0].maxBytes, 32);
  const rejected = await fixture(t, () => { throw Object.assign(new Error('private provider diagnostics'), { code: 'output-too-large' }); });
  await assert.rejects(rejected.renderer.render(rejected.snapshot, { sheet: '预算 表', range: 'A1:D6' }),
    { code: 'DOCUMENT_TOO_LARGE', reason: 'range-too-large' });
  const fonts = await fixture(t, result => ({ ...result, missingFonts: ['Synthetic absent font'] }));
  const result = await fonts.renderer.render(fonts.snapshot, { sheet: '预算 表', range: 'A1:D6' });
  assert.ok(result.warnings.some(warning => warning.includes('missing fonts')));
});

nativeOfficeTest('real Host R preserves styled Chinese sheet selection, legitimate blank range, and rejects multi-tile area', { skip: !real && 'Set DSH_DOCUMENT_RANGE_REAL=1 with the pinned Host provider', timeout: 240000 }, async (t, root) => {
  await generateRangeFixtures(root);
  const provider = await realProvider(t, root);
  const renderer = new OfficeRangeRenderer({ host: new OfficeHost(() => provider), enabled: true });
  const snapshot = { directory: root, file: join(root, 'range-styled.xlsx'), hash: hash(await readFile(join(root, 'range-styled.xlsx'))) };
  const result = await renderer.render(snapshot, { sheet: '预算 表', range: 'A1:D6' });
  const pixels = await rangePixelCounts(result.image);
  assert.ok(pixels.opaque > pixels.pixels * 0.95); assert.ok(pixels.yellow > 1000); assert.ok(pixels.purple > 1000); assert.ok(pixels.black > 500); assert.equal(pixels.red, 0);
  const blank = await renderer.render(snapshot, { sheet: '预算 表', range: 'Z100:AA101' });
  assert.ok(blank.image.length > 33); assert.equal(blank.range, 'Z100:AA101');
  const legacyBytes = await readFile(fileURLToPath(new URL('./fixtures/office/SimpleWithFormula.xls', import.meta.url)));
  const legacy = { directory: root, file: join(root, 'legacy.xls'), hash: hash(legacyBytes) };
  await writeFile(legacy.file, legacyBytes);
  const oldGrid = await renderer.render(legacy, { format: 'xls', sheet: 'Sheet1', range: 'A1:A3' });
  const oldPixels = await rangePixelCounts(oldGrid.image);
  assert.ok(oldPixels.black > 100); assert.equal(oldGrid.sourceSha256, legacy.hash);
  const large = { directory: root, file: join(root, 'cancel-large.xlsx'), hash: hash(await readFile(join(root, 'cancel-large.xlsx'))) };
  await assert.rejects(renderer.render(large, { sheet: 'Cancellation synthetic', range: 'A1:D60000' }), error => error.details.reason === 'range-too-large');
  assert.ok(!(await readdir(root)).some(name => name.startsWith('range-') && name !== 'range-styled.xlsx'));
  assert.equal(hash(await readFile(snapshot.file)), snapshot.hash);
  assert.equal(hash(await readFile(legacy.file)), legacy.hash);
});

nativeOfficeTest('real shared range service renders the exact saved hidden worksheet, row and column with original provenance', { skip: !real && 'Set DSH_DOCUMENT_RANGE_REAL=1 with the pinned Host provider', timeout: 240000 }, async (t, root) => {
  const provider = await realProvider(t, root);
  const service = new DocumentService({}, { workspace: root, getOfficeProvider: () => provider });
  t.after(() => service.close());
  await generateRangeFixtures(root);
  async function source(file) {
    const bytes = await readFile(file), version = hash(bytes);
    return { path: file, identity: file, size: bytes.length, version,
      stat: async () => ({ kind: 'file', size: bytes.length, version }), open: async function* () { yield bytes; } };
  }
  const input = await source(join(root, 'range-styled.xlsx'));
  const requests = [['Hidden', 'B5', 'hidden', 'purple', 1, 0, false], ['Hidden', 'C6', 'hidden', 'purple', 0, 1, false],
    ['Very hidden', 'B5:C6', 'veryHidden', 'yellow', 1, 1, true]];
  for (const [sheet, range, visibility, color, rows, columns, zeroHeight] of requests) {
    const result = await service.render({ source: input, format: 'xlsx', selection: { sheet, range } });
    assert.equal(result.sheet, sheet);
    assert.equal(result.range, range);
    assert.equal(result.worksheetVisibility, visibility);
    assert.equal(result.sourceSha256, input.version);
    assert.equal(result.dpi, 144);
    assert.equal(result.coordinateSpace, 'worksheet-cell');
    const proof = result.worksheetRenderPreparation;
    assert.equal(proof.hiddenSheetRevealed, true);
    assert.equal(proof.revealedRowRecords, rows);
    assert.equal(proof.revealedColumnSpans, columns);
    assert.equal(proof.defaultRowsHidden, zeroHeight);
    assert.notEqual(proof.renderedSha256, proof.inputSha256);
    const pixel = await rangePixelCounts(result.image);
    assert.ok(pixel[color] > 100, 'expected selected cells after revealing saved dimensions');
    assert.equal(pixel.red, 0, 'a visible distractor sheet must never supply pixels');
  }
  await assert.rejects(service.render({ source: input, format: 'xlsx', selection: { sheet: 'hidden', range: 'B5' } }), { reason: 'sheet-not-found' });
  assert.equal(hash(await readFile(input.path)), input.version);

  const fixture = fileURLToPath(new URL('./fixtures/office/SimpleWithFormula.xls', import.meta.url));
  const legacyFile = join(root, 'hidden-legacy.xls');
  await hideLegacyFixtureSheet(fixture, legacyFile);
  const before = await source(fixture), hidden = await source(legacyFile);
  const selection = { sheet: 'Sheet1', range: 'A1:D6' };
  const visibleResult = await service.render({ source: before, format: 'xls', selection });
  const hiddenResult = await service.render({ source: hidden, format: 'xls', selection });
  assert.equal(visibleResult.worksheetRenderPreparation.renderedSha256, visibleResult.worksheetRenderPreparation.inputSha256);
  assert.equal(hiddenResult.worksheetVisibility, 'veryHidden');
  assert.equal(hiddenResult.worksheetRenderPreparation.hiddenSheetRevealed, true);
  assert.deepEqual(hiddenResult.image, visibleResult.image);
  assert.equal(hash(await readFile(legacyFile)), hidden.version);
});

test('legacy area rendering keeps the verified XLS container and requires agreement with the normalized inventory', async () => {
  const source = { file: 'source.xls', directory: '.', hash: 'raw' };
  const saved = { ...source, file: 'checked.xls', hash: 'checked' };
  const sheet = { name: 'sheet1', type: 'worksheet', state: 'visible', order: 1 };
  const normalized = { ...sheet };
  const service = {
    config: {}, prepareLegacySnapshot: async () => saved, preparationWarnings: () => [],
    inspectWorker: () => ({ request: async (_op, { source }) => {
      assert.equal(source, saved.file);
      return { format: 'xls', worksheet: sheet };
    } }),
    normalize: async () => ({ file: 'converted.xlsx', hash: 'normalized' }),
    workbookWorker: { request: async (_op, { source }) => {
      assert.equal(source, 'converted.xlsx');
      return { format: 'xlsx', worksheet: normalized, sourceSha256: 'normalized',
        worksheetRenderPreparation: { hiddenSheetRevealed: false, revealedRowRecords: 0, revealedColumnSpans: 0,
          defaultRowsHidden: false, defaultColumnsHidden: false, worksheetFilterRemoved: false } };
    } },
  };
  const render = () => prepareWorksheetRaster(service, {}, source, 'xls', { sheet: 'sheet1', range: 'A1:J4' });
  const input = await render();
  const { rasterSource, metadata } = input;
  assert.equal(rasterSource.file, 'converted.xlsx');
  const calls = [];
  const signal = new AbortController().signal;
  await assert.rejects(renderCheckedWorksheet(input, signal, async origin => {
    calls.push(origin.file);
    throw new DocumentError('DOCUMENT_INVALID_FORMAT', 'unrelated');
  }), { code: 'DOCUMENT_INVALID_FORMAT' });
  assert.deepEqual(calls, ['converted.xlsx']);
  const rerendered = await renderCheckedWorksheet(input, signal, async origin => {
    calls.push(origin.file);
    if (origin !== saved) throw new DocumentError('DOCUMENT_INVALID_FORMAT', 'missing',
      { diagnostic: 'worksheet-missing-or-not-visible' });
    return 'matched';
  });
  assert.equal(rerendered, 'matched');
  assert.deepEqual(calls, ['converted.xlsx', 'converted.xlsx', 'checked.xls']);
  assert.equal(metadata.worksheetRenderPreparation.fallback, 'verified-xls');
  assert.equal(metadata.worksheetRenderPreparation.sourceSha256, 'raw');
  assert.equal(metadata.worksheetRenderPreparation.inputSha256, 'normalized');
  assert.equal(metadata.worksheetRenderPreparation.renderedSha256, 'checked');
  for (const change of [{ name: 'sheet1_2' }, { order: 2 }, { state: 'hidden' }]) {
    Object.assign(normalized, sheet, change);
    await assert.rejects(render(), { code: 'DOCUMENT_PAGE_MAPPING_UNAVAILABLE' });
  }
});
