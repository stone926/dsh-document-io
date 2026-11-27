import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import sharp from 'sharp';
import { DocumentService } from '../dist/document-service.js';
import { pdfDocumentBytes, pdfRenderCalibration } from './pdf-native-fixture.js';

async function setup(t, bytes, config = {}, workspaceSuffix = '') {
  const root = await mkdtemp(join(tmpdir(), 'dsh-pdfium-reading-'));
  const workspace = join(root, workspaceSuffix);
  const service = new DocumentService({ ...config, pythonPath: join(workspace, 'unavailable-python') }, { workspace });
  const source = {
    identity: 'pdfium-public-reading', path: 'fixture.pdf', version: 'v1', scope: 'scope', world: 'world',
    stat: async () => ({ kind: 'file', version: 'v1', size: bytes.length }),
    open: async function* () { yield bytes; },
  };
  t.after(async () => { await service.close(); await rm(root, { recursive: true, force: true }); });
  return { service, args: { source, format: 'pdf', workspace } };
}

function artifact(bundle, name) {
  const file = bundle.files.find(file => file.name === name);
  assert.ok(file, name);
  return Buffer.from(file.data).toString('utf8');
}

async function rgbImage(bytes) {
  const { data, info } = await sharp(bytes).removeAlpha().raw().toBuffer({ resolveWithObject: true });
  assert.equal(info.channels, 3);
  return { width: info.width, height: info.height, pixel(x, y) {
    const offset = (y * info.width + x) * info.channels;
    return [...data.subarray(offset, offset + info.channels)];
  } };
}

test('PDFium publishes correct rotated page pixels without Python through image reads and PNG exports', async t => {
  const { bytes, size, samples } = pdfRenderCalibration();
  const { service, args } = await setup(t, bytes);
  const reading = await service.readResource({ ...args, page: 1 });
  const resourceUri = `${reading.root}pages/1/image.png`;
  const read = await service.renderResource({ ...args, resourceUri });
  const direct = await service.renderResource({ ...args, page: 1 });
  assert.equal(direct.label.index, 1);
  assert.equal(direct.label.total, 1);
  assert.deepEqual(direct.image, read.image);

  const exported = await service.exportResource({ ...args, exportFormat: 'png', pages: '1' });
  assert.deepEqual(exported.files[0].data, direct.image);
  const withAsset = await service.exportResource({ ...args, exportFormat: 'markdown', include_assets: true, pages: '1' });
  assert.deepEqual(withAsset.files.find(file => file.name === 'assets/page-0001.png')?.data, direct.image);

  const image = await rgbImage(read.image);
  assert.deepEqual([image.width, image.height], size);
  for (const { name, pixel, rgb } of samples) assert.deepEqual(image.pixel(...pixel), rgb, name);
});

test('PDFium reduces a large full page to its pixel budget and draws a small upright region at target DPI', async t => {
  const bytes = pdfDocumentBytes([[{ commands: [
    '1 0 0 rg 180 3020 50 40 re f',
    '0 0 1 rg 240 3020 50 40 re f',
  ].join('\n') }]], { mediaBox: [0, 0, 2400, 3200] });
  const { service, args } = await setup(t, bytes, { maxImagePixels: 1_000_000 });
  const full = await service.renderResource({ ...args, page: 1 });
  assert.ok(full.width < 4800 && full.height < 6400);
  assert.ok(full.width * full.height <= 1_000_000);
  assert.ok(Math.abs(full.width / full.height - 3 / 4) < 0.002);
  const crop = await service.render({ ...args, page: 1, crop: { coordOrigin: 'BOTTOMLEFT', l: 230, t: 3090, r: 730, b: 2740 } });
  const image = await rgbImage(crop.image);
  assert.deepEqual([image.width, image.height], [1000, 700]);
  assert.deepEqual(image.pixel(70, 100), [0, 0, 255]);
  assert.deepEqual(image.pixel(10, 100), [255, 255, 255]);
});

test('PDFium publishes complete text and page maps without Python in a deep workspace', async t => {
  const bytes = pdfDocumentBytes([['AB', '[page 99]'], [], ['last page']]);
  const segment = 'nested-project-'.repeat(5);
  const { service, args } = await setup(t, bytes, {}, join(segment, segment, segment, segment));
  const first = await service.readResource({ ...args, limit: 1 });
  assert.deepEqual(first.lines, [{ number: 1, text: '[page 1]' }]);
  assert.equal(first.totalLines, 7);
  assert.equal(first.facts.pagesWithoutText, 1);
  const rest = await service.readResource({ ...args, resourceUri: first.resourceUri, offset: 2, cursor: first.cursor });
  assert.deepEqual(rest.lines.map(line => line.text), [
    'AB', '\\[page 99]', '[page 2]', '[visual-only page; image read required]', '[page 3]', 'last page',
  ]);
  assert.deepEqual(rest.units.spans, [
    { unit: 1, startLine: 2, endLine: 3 }, { unit: 2, startLine: 4, endLine: 5 }, { unit: 3, startLine: 6, endLine: 7 },
  ]);
  const leaf = await service.readResource({ ...args, resourceUri: first.root + 'pages/3/reading.txt' });
  assert.deepEqual(leaf.lines, [{ number: 1, text: '[page 3]' }, { number: 2, text: 'last page' }]);

  const json = await service.exportResource({ ...args, exportFormat: 'json', pages: [1, 3] });
  const raw = JSON.parse(artifact(json, 'data.json'));
  assert.equal(raw.pageCount, 3);
  assert.deepEqual(raw.selection, { kind: 'pages', pages: [1, 3] });
  assert.deepEqual(raw.pages.map(({ page, text }) => ({ page, text })), [
    { page: 1, text: 'AB\r\n[page 99]' }, { page: 3, text: 'last page' },
  ]);
  const index = JSON.parse(artifact(json, 'page-index.json'));
  assert.deepEqual(index.pages.map(({ page, markerLine, sourceTextPointer }) => [page, markerLine, sourceTextPointer]), [
    [1, 1, '/pages/0/text'], [3, 4, '/pages/1/text'],
  ]);
  const map = JSON.parse(artifact(json, 'source-map.json'));
  assert.deepEqual(map.lines.map(({ page, origin, reason }) => [page, origin, reason]), [
    [1, 'generated', 'page-marker'], [1, 'source', undefined], [1, 'source', undefined],
    [3, 'generated', 'page-marker'], [3, 'source', undefined],
  ]);
  assert.ok(map.lines[2].rules.includes('reserved-page-marker'));
});

test('native Chinese text and unsupported private-use code points retain source evidence', async t => {
  const bytes = pdfDocumentBytes([['ABC']], { unicode: { '41': '中', '42': '文', '43': '\uf0b3' } });
  const { service, args } = await setup(t, bytes);
  const result = await service.readResource(args);
  assert.deepEqual(result.lines.map(line => line.text), ['[page 1]', '中文[U+F0B3]']);
  assert.ok(result.alerts.some(alert => alert.code === 'SYMBOL_PUA_UNMAPPED' && alert.count === 1 && alert.unit?.index === 1));
  const json = await service.exportResource({ ...args, exportFormat: 'json' });
  const raw = JSON.parse(artifact(json, 'data.json')).pages[0];
  assert.equal(raw.text, '中文\uf0b3');
  assert.equal(raw.diagnostics.pua.unresolvedPrivateUseCharacters, 1);
  const mapped = JSON.parse(artifact(json, 'source-map.json')).lines[1];
  assert.equal(mapped.mapping, 'physical-page-only');
  assert.equal(mapped.unmappedPuaMarkers[0].sourceOffsetUtf16, 2);
  assert.equal(mapped.unmappedPuaMarkers[0].sourceCodepoint, 'U+F0B3');
});

test('a declared Symbol font maps private-use text without changing the source artifact', async t => {
  const bytes = pdfDocumentBytes([['a']], { font: 'Symbol', unicode: { '61': '\uf061' } });
  const { service, args } = await setup(t, bytes);
  const result = await service.readResource(args);
  assert.deepEqual(result.lines.map(line => line.text), ['[page 1]', 'α']);
  assert.ok(result.alerts.some(alert => alert.code === 'SYMBOL_PUA_DECODED' && alert.unit?.index === 1));
  const json = await service.exportResource({ ...args, exportFormat: 'json' });
  const raw = JSON.parse(artifact(json, 'data.json')).pages[0];
  assert.equal(raw.text, '\uf061');
  assert.equal(raw.diagnostics.pua.decodedPrivateUseCharacters, 1);
  const mapped = JSON.parse(artifact(json, 'source-map.json')).lines[1];
  const [evidence] = mapped.puaMappings;
  assert.ok(mapped.rules.includes('font-pua-decode'));
  assert.equal(evidence.sourceCodepoint, 'U+F061');
  assert.equal(evidence.decoded, 'α');
  assert.equal(evidence.sourceFont, 'Symbol');
  assert.match(evidence.mapSha256, /^[a-f0-9]{64}$/);
});

test('interleaved CJK font runs recover one evidenced reading line while preserving native order in JSON', async t => {
  const reading = '国大学生外语能力大';
  const unicode = Object.fromEntries(Array.from(reading, (character, index) => [(0x41 + index).toString(16), character]));
  const commands = [
    'BT /F1 16 Tf 50 740 Td [(AB) -600 (DE) -600 (GHI)] TJ ET',
    'BT /F2 16 Tf 69.2 740 Td [(C) -1200 (F)] TJ ET',
  ].join('\n');
  const bytes = pdfDocumentBytes([[{ commands }]], { unicode, font: 'Courier', fallbackFont: 'Courier-Bold' });
  const { service, args } = await setup(t, bytes);
  const result = await service.readResource(args);
  assert.deepEqual(result.lines.map(line => line.text), ['[page 1]', reading]);
  const json = await service.exportResource({ ...args, exportFormat: 'json' });
  const raw = JSON.parse(artifact(json, 'data.json')).pages[0];
  assert.equal(raw.text, '国大 生外 能力大 学 语');
  const map = JSON.parse(artifact(json, 'source-map.json'));
  const line = map.lines[1];
  assert.equal(line.sourceLine, 1);
  assert.equal(line.bboxScope, 'source-native-line');
  assert.ok(line.rules.includes('horizontal-glyph-order'));
  assert.equal(line.inlineSourceRangesUtf16.map(([start, end]) => raw.text.slice(start, end)).join(''), reading);
});

test('page and artifact budgets bound real extraction before a reading window is served', async t => {
  const bytes = pdfDocumentBytes([['first'], ['second']]);
  const { service, args } = await setup(t, bytes, { maxDocumentPages: 1 });
  await assert.rejects(service.readResource({ ...args, limit: 1 }), { code: 'DOCUMENT_TOO_LARGE', stage: 'pdf-text' });
  const page = await service.readResource({ ...args, page: 2 });
  assert.deepEqual(page.lines.map(line => line.text), ['[page 2]', 'second']);
  assert.deepEqual(page.part, { kind: 'page', index: 2, total: 2 });
  await assert.rejects(service.readResource({ ...args, page: 3 }), { code: 'DOCUMENT_PAGE_OUT_OF_RANGE', stage: 'pdf-text' });

  const largeProjection = pdfDocumentBytes([Array.from({ length: 24 }, (_, index) => `Line ${index}: ${'admission budget '.repeat(4)}`)]);
  const { service: small, args: smallArgs } = await setup(t, largeProjection, { maxArtifactBytes: 4096 });
  await assert.rejects(small.readResource({ ...smallArgs, page: 1, limit: 1 }), { code: 'DOCUMENT_TOO_LARGE', stage: 'pdf-text' });
});

test('corrupt PDFs surface a source error through the normal text entry point', async t => {
  const { service, args } = await setup(t, Buffer.from('%PDF-1.4\n%%EOF\n'));
  await assert.rejects(service.readResource(args), { code: 'DOCUMENT_CORRUPT', stage: 'pdf-text' });
});
