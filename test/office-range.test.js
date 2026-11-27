import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtemp, writeFile, rm, readdir, readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { fileURLToPath } from 'node:url';
import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import { Context } from '@deepseek-ai/cordis';
import { OfficeHost } from '../dist/office-host.js';
import { OfficeRangeRenderer, RANGE_RUNTIME_POLICY, checkRangeRuntime } from '../dist/office-adapter.js';
import { Config, resolveAdapterCaps } from '../dist/config.js';
import { workerEnvironment } from '../dist/worker-supervisor.js';
import { DocumentService } from '../dist/document-service.js';
import { nativeOfficeTest } from './native-office-scratch.js';

const execute = promisify(execFile);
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

test('R refuses disabled or missing shared service and invalid selection before host work', async t => {
  const f = await fixture(t);
  assert.equal(Config({}).enableWorksheetRangeImages, true);
  assert.equal(resolveAdapterCaps({}).enableWorksheetRangeImages, true);
  assert.equal(resolveAdapterCaps(Config({ enableWorksheetRangeImages: false })).enableWorksheetRangeImages, false);
  const disabled = new OfficeRangeRenderer({ host: f.host, enabled: false });
  await assert.rejects(disabled.render(f.snapshot, { sheet: '预算 表', range: 'A1:D6' }), error => error.details.reason === 'worksheet-render-unavailable');
  await assert.rejects(new OfficeRangeRenderer().health(), { code: 'DOCUMENT_BACKEND_UNAVAILABLE' });
  await assert.rejects(f.renderer.render(f.snapshot, { sheet: '预算 表', range: 'A:A' }), { code: 'INVALID_ARGS' });
  await assert.rejects(f.renderer.render(f.snapshot, { range: 'A1:D6' }), { code: 'INVALID_ARGS' });
  await assert.rejects(f.renderer.render(f.snapshot, { sheet: '预算 表', range: 'A1:D6', dpi: 96.5 }), { code: 'INVALID_ARGS' });
  assert.equal(f.provider.calls.length, 0);
  delete f.provider.renderImages;
  await assert.rejects(f.renderer.health(), { code: 'DOCUMENT_BACKEND_UNAVAILABLE' });
});

test('R supports Windows and Linux x64 from the stable Node minimum without a major ceiling', () => {
  assert.equal(RANGE_RUNTIME_POLICY.schemaVersion, 4);
  assert.deepEqual(RANGE_RUNTIME_POLICY.node, { minimum: { major: 24, minor: 15, patch: 0 } });
  for (const platform of ['win32', 'linux']) {
    for (const node of ['v24.15.0', 'v24.15.1', 'v24.21.0', 'v25.0.0', 'v26.12.1', 'v27.0.0']) {
      const compatibility = checkRangeRuntime({ node, platform, arch: 'x64' });
      assert.equal(compatibility.supported, true);
      assert.deepEqual(compatibility.actual, { node, platform, arch: 'x64' });
      assert.equal(compatibility.policy, RANGE_RUNTIME_POLICY);
    }
  }
});

test('R diagnoses unsupported or incomplete Host runtime identities', () => {
  const observed = { node: 'v24.15.0', platform: 'win32', arch: 'x64' };
  const changes = [
    ...['v22.19.0', 'v23.99.99', 'v24.0.99', 'v24.14.99', 'v24.21.0-rc.1', 'v26.12.1-rc.1', 'v24.21.0+custom',
      '24.21.0', 'v24.21', 'v024.21.0', 'v24.21.0junk', 'v24.21.0\n', 'v24.9007199254740992.0', undefined].map(node => ({ node })),
    { platform: 'darwin' }, { arch: 'arm64' }, { platform: undefined }, { arch: undefined },
  ];
  for (const change of changes) {
    const [key] = Object.keys(change);
    const compatibility = checkRangeRuntime({ ...observed, ...change });
    assert.equal(compatibility.supported, false);
    assert.deepEqual(compatibility.mismatches, [key]);
    assert.equal(compatibility.actual[key], change[key]);
  }
});

test('R keys image identity to the mounted provider generation and rejects a stale preflight generation', async t => {
  const f = await fixture(t);
  const health = await f.renderer.health();
  assert.equal(health.worksheetRangeImages, 'supported');
  assert.equal(health.compatibility.actual.node, process.version);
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

const real = process.env.DSH_DOCUMENT_RANGE_REAL === '1' && Boolean(process.env.DSH_DOCUMENT_PYTHON);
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

nativeOfficeTest('real Host R preserves styled Chinese sheet selection, legitimate blank range, and rejects multi-tile area', { skip: !real && 'Set DSH_DOCUMENT_RANGE_REAL=1 and the existing DSH_DOCUMENT_PYTHON', timeout: 240000 }, async (t, root) => {
  const generator = fileURLToPath(new URL('../scripts/generate-office-range.py', import.meta.url));
  const env = workerEnvironment(root);
  await execute(process.env.DSH_DOCUMENT_PYTHON, [generator, 'generate', root], { env, windowsHide: true, maxBuffer: 4096, timeout: 60000 });
  const provider = await realProvider(t, root);
  const renderer = new OfficeRangeRenderer({ host: new OfficeHost(() => provider), enabled: true });
  const snapshot = { directory: root, file: join(root, 'range-styled.xlsx'), hash: hash(await readFile(join(root, 'range-styled.xlsx'))) };
  const result = await renderer.render(snapshot, { sheet: '预算 表', range: 'A1:D6' });
  const imagePath = join(root, 'pixel-probe.png'); await writeFile(imagePath, result.image);
  const pixelOutput = await execute(process.env.DSH_DOCUMENT_PYTHON, [generator, 'pixels', imagePath], { env, windowsHide: true, maxBuffer: 4096, timeout: 10000 });
  const pixels = JSON.parse(pixelOutput.stdout);
  assert.ok(pixels.opaque > pixels.pixels * 0.95); assert.ok(pixels.yellow > 1000); assert.ok(pixels.purple > 1000); assert.ok(pixels.black > 500); assert.equal(pixels.red, 0);
  const blank = await renderer.render(snapshot, { sheet: '预算 表', range: 'Z100:AA101' });
  assert.ok(blank.image.length > 33); assert.equal(blank.range, 'Z100:AA101');
  const legacyBytes = await readFile(fileURLToPath(new URL('./fixtures/office/SimpleWithFormula.xls', import.meta.url)));
  const legacy = { directory: root, file: join(root, 'legacy.xls'), hash: hash(legacyBytes) };
  await writeFile(legacy.file, legacyBytes);
  const oldGrid = await renderer.render(legacy, { format: 'xls', sheet: 'Sheet1', range: 'A1:A3' });
  await writeFile(imagePath, oldGrid.image);
  const oldPixels = JSON.parse((await execute(process.env.DSH_DOCUMENT_PYTHON, [generator, 'pixels', imagePath], { env, windowsHide: true, maxBuffer: 4096, timeout: 10000 })).stdout);
  assert.ok(oldPixels.black > 100); assert.equal(oldGrid.sourceSha256, legacy.hash);
  const large = { directory: root, file: join(root, 'cancel-large.xlsx'), hash: hash(await readFile(join(root, 'cancel-large.xlsx'))) };
  await assert.rejects(renderer.render(large, { sheet: 'Cancellation synthetic', range: 'A1:D60000' }), error => error.details.reason === 'range-too-large');
  assert.ok(!(await readdir(root)).some(name => name.startsWith('range-') && name !== 'range-styled.xlsx'));
  assert.equal(hash(await readFile(snapshot.file)), snapshot.hash);
  assert.equal(hash(await readFile(legacy.file)), legacy.hash);
});

nativeOfficeTest('real shared range service renders the exact saved hidden worksheet, row and column with original provenance', { skip: !real && 'Requires the pinned Host provider and Python fixture builder', timeout: 240000 }, async (t, root) => {
  const generator = fileURLToPath(new URL('../scripts/generate-office-range.py', import.meta.url));
  const python = process.env.DSH_DOCUMENT_PYTHON, env = workerEnvironment(root);
  const command = args => execute(python, [generator, ...args], { env, windowsHide: true, maxBuffer: 4096, timeout: 60000 });
  const provider = await realProvider(t, root);
  const service = new DocumentService({ pythonPath: python, enableWorksheetRangeImages: true }, { workspace: root, getOfficeProvider: () => provider });
  t.after(() => service.close());
  await command(['generate', root]);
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
    const image = join(root, 'hidden.png');
    await writeFile(image, result.image);
    const pixel = JSON.parse((await command(['pixels', image])).stdout);
    assert.ok(pixel[color] > 100, 'expected selected cells after revealing saved dimensions');
    assert.equal(pixel.red, 0, 'a visible distractor sheet must never supply pixels');
  }
  await assert.rejects(service.render({ source: input, format: 'xlsx', selection: { sheet: 'hidden', range: 'B5' } }), { reason: 'sheet-not-found' });
  assert.equal(hash(await readFile(input.path)), input.version);

  const fixture = fileURLToPath(new URL('./fixtures/office/SimpleWithFormula.xls', import.meta.url));
  const legacyFile = join(root, 'hidden-legacy.xls');
  await command(['hide-legacy-sheet', fixture, legacyFile]);
  const before = await source(fixture), hidden = await source(legacyFile);
  const selection = { sheet: 'Sheet1', range: 'A1:D6' };
  const visibleResult = await service.render({ source: before, format: 'xls', selection });
  const hiddenResult = await service.render({ source: hidden, format: 'xls', selection });
  assert.equal(hiddenResult.worksheetVisibility, 'veryHidden');
  assert.equal(hiddenResult.worksheetRenderPreparation.hiddenSheetRevealed, true);
  assert.deepEqual(hiddenResult.image, visibleResult.image);
  assert.equal(hash(await readFile(legacyFile)), hidden.version);
});
