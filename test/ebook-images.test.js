import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { createHash } from 'node:crypto';
import { registerHooks } from 'node:module';
import sharp from 'sharp';
import { zipSync } from 'fflate';
import { extractEbookImages, normalizeEbookImage, createMobiImageReader, assertSafeEbookSvg } from '../dist/ebook/ebook-images.js';
import { prepareEbookPictures } from '../dist/ebook/ebook-assets.js';
import { readEbookImageInputs } from '../dist/ebook/ebook-image-source.js';
import { mobiFixture, falsifyZipExpandedSize } from './ebook-fixtures.js';

const config = { maxImageBytes: 1 << 20, maxImagePixels: 100_000, maxArtifactBytes: 4 << 20, maxImageDimension: 1024 };
const reference = { key: 'ebook:/pictures/0', source: '../Images/glyph.png', href: 'OPS/Text/chapter.xhtml', section: 1, alt: '' };
const png = () => sharp({ create: { width: 3, height: 5, channels: 4, background: '#123456' } }).png().toBuffer();
test('zero-byte source images report empty content rather than a capacity failure', async t => {
  const { result } = await extract(t, zip(Buffer.alloc(0)));
  assert.equal(result.issues[0].code, 'EBOOK_IMAGE_EMPTY');
  await assert.rejects(normalizeEbookImage(Buffer.alloc(0), config), { code: 'EBOOK_IMAGE_EMPTY' });
});
async function directory(t) { const dir = await mkdtemp(join(tmpdir(), 'ebook-images-test-')); t.after(() => rm(dir, { recursive: true, force: true })); return dir; }
function zip(raw, source = 'OPS/Images/glyph.png') { return Buffer.from(zipSync({ [source]: raw })); }
async function extract(t, bytes, references = [reference], overrides = {}) {
  const assetDir = await directory(t);
  return { assetDir, result: await extractEbookImages({ bytes, format: 'epub', references, config, assetDir, ...overrides }) };
}
async function normalizedAsset(assetDir, asset, overrides = {}) {
  const dependencies = Object.fromEntries(await Promise.all((asset.dependencies ?? []).map(async dependency => [dependency.reference, await readFile(join(assetDir, dependency.originalPath))])));
  return (await normalizeEbookImage(await readFile(join(assetDir, asset.originalPath)), { ...config, ...overrides }, { dependencies })).bytes;
}

test('supported ebook rasters register original media types and dimensions when Sharp cannot load', async t => {
  const input = sharp({ create: { width: 3, height: 5, channels: 3, background: '#123456' } });
  const images = await Promise.all(['png', 'jpeg', 'webp', 'gif'].map(async format => [format, await input.clone().toFormat(format).toBuffer()]));
  let sharpLoads = 0;
  const hook = registerHooks({ resolve(specifier, context, next) {
    if (specifier === 'sharp' && context.parentURL?.endsWith('/sharp-runtime.js')) {
      sharpLoads++;
      throw new Error('Sharp is unavailable');
    }
    return next(specifier, context);
  } });
  try {
    for (const [format, bytes] of images) {
      const { result } = await extract(t, zip(bytes));
      assert.deepEqual(result.issues, []);
      assert.equal(result.assets[0].originalMediaType, `image/${format}`);
      assert.deepEqual([result.assets[0].width, result.assets[0].height], [3, 5]);
    }
    assert.equal(sharpLoads, 0);
    await assert.rejects(normalizeEbookImage(images[0][1], config), { code: 'DOCUMENT_BACKEND_UNAVAILABLE' });
    assert.equal(sharpLoads, 1);
  } finally { hook.deregister(); }
});

function mobiImages(raw, version = 6) {
  const fixture = mobiFixture({ version });
  const count = fixture.readUInt16BE(76), offsets = Array.from({ length: count }, (_, i) => fixture.readUInt32BE(78 + i * 8));
  const records = offsets.map((offset, i) => Buffer.from(fixture.subarray(offset, offsets[i + 1] ?? fixture.length)));
  records[0].writeUInt32BE(records.length, 108); records.push(...(Array.isArray(raw) ? raw : [raw]));
  const pdb = Buffer.alloc(78 + records.length * 8 + 2); fixture.copy(pdb, 0, 0, 78); pdb.writeUInt16BE(records.length, 76);
  let at = pdb.length;
  for (const [i, record] of records.entries()) { pdb.writeUInt32BE(at, 78 + i * 8); at += record.length; }
  return Buffer.concat([pdb, ...records]);
}

test('EPUB image extraction preserves original bytes and occurrence mapping without eagerly inflating PNG artifacts', async t => {
  const raw = await png();
  const { result, assetDir } = await extract(t, zip(raw), [reference, { ...reference, key: 'ebook:/pictures/1', section: 2, alt: 'source alternative' }]);
  assert.equal(result.assets.length, 2); assert.deepEqual(result.issues, []);
  const [first, second] = result.assets;
  assert.equal(first.sourceSha256, createHash('sha256').update(raw).digest('hex'));
  assert.deepEqual(await readFile(join(assetDir, first.originalPath)), raw);
  assert.equal(first.sourceMimeType, 'image/png'); assert.equal(first.originalMediaType, 'image/png');
  assert.equal(first.width, 3); assert.equal(first.height, 5);
  assert.equal(second.key, 'ebook:/pictures/1'); assert.equal(second.section, 2); assert.equal(second.alt, 'source alternative');
  assert.equal(first.pngPath, undefined); assert.equal(first.normalizationDeferred, true);
  assert.equal(second.originalPath, first.originalPath); assert.equal((await readdir(assetDir)).length, 1);
  assert.equal(result.bytes, first.originalBytes);
  const normalized = await sharp((await normalizeEbookImage(await readFile(join(assetDir, first.originalPath)), config)).bytes).raw().toBuffer({ resolveWithObject: true });
  assert.equal(normalized.info.width, 3); assert.equal(normalized.info.height, 5);
});

test('EPUB images enforce actual inflated sizes and CRC without exporting forged bytes', async t => {
  const raw = await png();
  const forged = falsifyZipExpandedSize(zip(raw), 'OPS/Images/glyph.png', raw.subarray(0, 8));
  const { result, assetDir } = await extract(t, forged);
  assert.equal(result.assets.length, 0); assert.equal(result.issues[0].code, 'DOCUMENT_CORRUPT');
  assert.deepEqual(await readdir(assetDir), []);
});

test('EPUB image references resolve verified Unicode aliases of legacy unflagged ZIP member names', async t => {
  const raw = await png(), bytes = zip(raw, 'OPS/Images/新约22.jpg');
  const central = bytes.readUInt32LE(bytes.length - 6), local = bytes.readUInt32LE(central + 42);
  bytes.writeUInt16LE(bytes.readUInt16LE(central + 8) & ~0x800, central + 8);
  bytes.writeUInt16LE(bytes.readUInt16LE(local + 6) & ~0x800, local + 6);
  const { result, assetDir } = await extract(t, bytes, [{ ...reference, source: '../Images/新约22.jpg' }]);
  assert.deepEqual(result.issues, []); assert.equal(result.assets.length, 1);
  assert.deepEqual(await readFile(join(assetDir, result.assets[0].originalPath)), raw);
});

test('EPUB image URL resolution trims surrounding HTML whitespace while preserving the original source reference', async t => {
  const raw = await png(), source = ' \t../Images/glyph.png\r\n';
  const { result, assetDir } = await extract(t, zip(raw), [{ ...reference, source }]);
  assert.deepEqual(result.issues, []); assert.equal(result.assets[0].source, source);
  assert.deepEqual(await readFile(join(assetDir, result.assets[0].originalPath)), raw);
});

test('image references cannot fetch external URLs or escape the EPUB archive', async t => {
  const sources = ['https://example.invalid/glyph.png', 'file:///private.png', '../../../private.png', '%2fprivate.png', '%5cprivate.png'];
  const { result } = await extract(t, zip(await png()), sources.map((source, i) => ({ ...reference, key: String(i), source })));
  assert.equal(result.assets.length, 0); assert.equal(result.issues.length, sources.length);
});

test('MOBI and AZW3 decimal/base32 resource references identify the original embedded image', async t => {
  const raw = await png();
  for (const [format, version, source] of [['mobi', 6, '00001'], ['azw3', 8, 'kindle:embed:0001?mime=image/png']]) {
    const assetDir = await directory(t), bytes = mobiImages(raw, version);
    const result = await extractEbookImages({ bytes, format, references: [{ ...reference, source }], assetDir, config });
    assert.equal(result.assets[0].sourceMimeType, 'image/png');
    const file = result.files[0], artifact = await readFile(join(assetDir, file.path));
    assert.deepEqual(artifact, raw);
    assert.deepEqual(file.sourceRange, { kind: 'mobi', offset: bytes.length - raw.length, length: raw.length });
    const unused = async () => assert.fail('Native record should never require a separate artifact');
    const [picture] = await prepareEbookPictures(result, { [file.path]: artifact }, unused);
    assert.equal(picture.ebookSource.mediaType, 'image/png');
    await writeFile(join(assetDir, 'source.bin'), bytes);
    const limits = { ...config, maxInputBytes: 1 << 20 };
    const actual = await readEbookImageInputs(assetDir, picture.ebookSource, format, limits);
    assert.deepEqual(actual.original, raw);
    await assert.rejects(readEbookImageInputs(assetDir, picture.ebookSource, format, { ...limits, maxImageBytes: 4 }), { code: 'DOCUMENT_TOO_LARGE' });
    const malformed = { ...picture.ebookSource, range: { ...file.sourceRange, offset: bytes.length } };
    await assert.rejects(readEbookImageInputs(assetDir, malformed, format, limits), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  }
});

test('Kindle base32 indices preserve images across alphabet and rollover boundaries and reject trailing invalid digits', async () => {
  const raws = await Promise.all(Array.from({ length: 204 }, (_, index) => sharp({ create: { width: 1, height: 1, channels: 3, background: { r: index, g: 0, b: 0 } } }).png().toBuffer()));
  const read = createMobiImageReader(mobiImages(raws, 8));
  for (const [id, index] of [['000A', 9], ['000V', 30], ['0010', 31], ['006B', 202]]) assert.deepEqual(read(`kindle:embed:${id}?mime=image/png`, 1024), raws[index]);
  for (const id of ['000W', '0010z', '-01', '1.0']) assert.throws(() => read(`kindle:embed:${id}`, 1024), { code: 'EBOOK_IMAGE_INVALID_REFERENCE' });
});

test('MOBI resource bridge never passes a FONT record to its inflater and validates returned bytes', async () => {
  let calls = 0;
  const font = mobiImages(Buffer.from('FONT malicious compressed bytes'));
  const read = createMobiImageReader(font, { resourceStart: 2, loadResource() { calls++; throw new Error('must not run'); } });
  assert.throws(() => read('1', 1024), { code: 'EBOOK_IMAGE_UNSUPPORTED' }); assert.equal(calls, 0);
  const image = mobiImages(await png());
  const mismatch = createMobiImageReader(image, { resourceStart: 2, loadResource() { return { raw: Buffer.from('mismatch') }; } });
  assert.throws(() => mismatch('1', 1024), { code: 'DOCUMENT_BACKEND_UNAVAILABLE' });
  assert.throws(() => createMobiImageReader(image, { resourceStart: 3, loadResource() {} }), { code: 'DOCUMENT_BACKEND_UNAVAILABLE' });
});

test('MOBI flow SVG safely resolves kindle:embed raster dependencies through bounded original resource records', async t => {
  const raw = await png(), bytes = mobiImages(raw, 8), assetDir = await directory(t);
  const inlineSvg = '<svg xmlns="http://www.w3.org/2000/svg" width="3" height="5"><image href="kindle:embed:0001?mime=image/png" width="3" height="5"/></svg>';
  const result = await extractEbookImages({ bytes, format: 'azw3', references: [{ ...reference, source: 'kindle:flow:0002?mime=image/svg+xml', href: 'kindle:section:1', inlineSvg }], assetDir, config });
  assert.deepEqual(result.issues, []); assert.equal(result.assets[0].dependencies[0].source, 'kindle:embed:0001?mime=image/png');
  assert.equal(result.files.find(file => file.path === result.assets[0].originalPath).sourceRange, undefined);
  assert.equal(result.files.find(file => file.path === result.assets[0].dependencies[0].originalPath).sourceRange.kind, 'mobi');
  assert.deepEqual(await readFile(join(assetDir, result.assets[0].dependencies[0].originalPath)), raw);
  assert.equal(result.assets[0].dependencies[0].reference, 'kindle:embed:0001?mime=image/png');
  const pixels = await sharp(await normalizedAsset(assetDir, result.assets[0])).raw().toBuffer();
  assert.equal(pixels[0], 0x12); assert.equal(pixels[1], 0x34); assert.equal(pixels[2], 0x56);
});

test('SVG blocks external links, entity-obfuscated links, CSS imports/escapes and executable content', () => {
  for (const inner of [
    '<image href="https://example.invalid/a.png"/>', '<image href="&#x66;ile:///private.png"/>',
    '<image xlink:href="//example.invalid/a.png"/>', '<rect style="fill:url(file:///private.svg)"/>',
    '<style>@import "https://example.invalid/a.css";</style>', '<style>rect{fill:u\\72l(file:///private.svg)}</style>',
    '<script>alert(1)</script>', '<foreignObject><p>active</p></foreignObject>', '<rect onload="alert(1)"/>', '<animate attributeName="href" to="file:///a"/>',
  ]) assert.throws(() => assertSafeEbookSvg(Buffer.from(`<svg xmlns="http://www.w3.org/2000/svg">${inner}</svg>`)), { code: 'EBOOK_IMAGE_UNSAFE_SVG' }, inner);
  assert.doesNotThrow(() => assertSafeEbookSvg(Buffer.from('<svg xmlns="http://www.w3.org/2000/svg"><defs><linearGradient id="g"/></defs><rect fill="url(\'#g\')"/></svg>')));
});

test('safe inline SVG defers PNG rendering without serializing SVG bytes into the manifest', async t => {
  const inlineSvg = '<svg xmlns="http://www.w3.org/2000/svg" width="6" height="8"><rect width="6" height="8" fill="black"/></svg>';
  const { result } = await extract(t, zip(await png()), [{ ...reference, source: '', inlineSvg }]);
  assert.deepEqual(result.issues, []); assert.equal(result.assets[0].width, 6); assert.equal(result.assets[0].height, 8);
  assert.equal(result.assets[0].sourceMimeType, 'image/svg+xml'); assert.equal('inlineSvg' in result.assets[0], false);
  assert.equal(result.assets[0].originalMediaType, undefined);
  assert.equal(result.assets[0].normalizationDeferred, true); assert.equal(result.assets[0].pngPath, undefined);
});

test('unsafe SVG remains an original-byte artifact without reaching PNG rendering', async t => {
  const raw = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="2" height="2"><image href="file:///private.png"/></svg>');
  const { result, assetDir } = await extract(t, zip(raw));
  assert.equal(result.assets.length, 1); assert.equal(result.assets[0].issue, 'EBOOK_IMAGE_EXTERNAL_REFERENCE'); assert.equal(result.assets[0].pngPath, undefined);
  assert.deepEqual(await readFile(join(assetDir, result.assets[0].originalPath)), raw);
});

test('EPUB cover SVG embeds bounded archive raster dependencies relative to the SVG member', async t => {
  const cover = await png(), svg = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="3" height="5"><image width="3" height="5" xlink:href="../Images/cover.jpg"/></svg>');
  const bytes = Buffer.from(zipSync({ 'OPS/Covers/titlepage.svg': svg, 'OPS/Images/cover.jpg': cover }));
  const { result, assetDir } = await extract(t, bytes, [{ ...reference, source: '../Covers/titlepage.svg' }]);
  assert.deepEqual(result.issues, []); assert.equal(result.assets.length, 1);
  const asset = result.assets[0];
  assert.deepEqual(await readFile(join(assetDir, asset.originalPath)), svg);
  assert.equal(asset.dependencies.length, 1); assert.equal(asset.dependencies[0].source, 'OPS/Images/cover.jpg');
  assert.equal(asset.dependencies[0].sourceSha256, createHash('sha256').update(cover).digest('hex'));
  assert.deepEqual(await readFile(join(assetDir, asset.dependencies[0].originalPath)), cover);
  assert.equal(asset.dependencies[0].reference, '../Images/cover.jpg');
  const pixels = await sharp(await normalizedAsset(assetDir, asset)).raw().toBuffer();
  assert.equal(pixels[0], 0x12); assert.equal(pixels[1], 0x34); assert.equal(pixels[2], 0x56);
});

test('inline SVG dependencies use the containing chapter path and recursive SVG dependencies are refused', async t => {
  const inlineSvg = '<svg xmlns="http://www.w3.org/2000/svg" width="3" height="5"><image width="3" height="5" href="../Images/glyph.png"/></svg>';
  const valid = await extract(t, zip(await png()), [{ ...reference, source: '', inlineSvg }]);
  assert.deepEqual(valid.result.issues, []); assert.equal(valid.result.assets[0].dependencies[0].source, 'OPS/Images/glyph.png');
  const recursive = await extract(t, zip(Buffer.from(inlineSvg)), [{ ...reference, source: '', inlineSvg }]);
  assert.equal(recursive.result.assets[0].pngPath, undefined); assert.equal(recursive.result.assets[0].issue, 'EBOOK_IMAGE_UNSUPPORTED');
});

test('identical member and data-URI SVGs preserve each directory’s relative image resolution', async t => {
  const svg = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="1" height="1"><image href="pixel.png" width="1" height="1"/></svg>');
  const red = await sharp({ create: { width: 1, height: 1, channels: 3, background: '#ff0000' } }).png().toBuffer();
  const blue = await sharp({ create: { width: 1, height: 1, channels: 3, background: '#0000ff' } }).png().toBuffer();
  const bytes = Buffer.from(zipSync({ 'OPS/A/cover.svg': svg, 'OPS/A/pixel.png': red, 'OPS/B/cover.svg': svg, 'OPS/B/pixel.png': blue }));
  const embedded = 'data:image/svg+xml;base64,' + svg.toString('base64');
  const { result, assetDir } = await extract(t, bytes, [{ ...reference, source: '../A/cover.svg' }, { ...reference, source: '../B/cover.svg', key: 'second' },
    { ...reference, href: 'OPS/A/chapter.xhtml', source: embedded, key: 'third' },
    { ...reference, href: 'OPS/B/chapter.xhtml', source: embedded, key: 'fourth' }]);
  assert.deepEqual(result.issues, []); assert.equal(result.assets[0].sourceSha256, result.assets[1].sourceSha256);
  assert.notEqual(result.assets[0].dependencies[0].originalPath, result.assets[1].dependencies[0].originalPath);
  for (const [index, asset] of result.assets.entries()) {
    const expected = index % 2 ? [0, 0, 255] : [255, 0, 0];
    const pixels = await sharp(await normalizedAsset(assetDir, asset)).removeAlpha().raw().toBuffer();
    assert.deepEqual([...pixels], expected);
  }
});

test('pixel and aggregate byte budgets produce explicit occurrence issues', async t => {
  const raw = await png();
  const pixels = await extract(t, zip(raw), [reference], { config: { ...config, maxImagePixels: 2 } });
  assert.equal(pixels.result.assets[0].pngPath, undefined); assert.ok(pixels.result.assets[0].issue);
  assert.equal(pixels.result.assets[0].normalizationDeferred, undefined);
  await assert.rejects(normalizeEbookImage(raw, { ...config, maxImagePixels: 2 }), { code: 'DOCUMENT_TOO_LARGE' });
  const bytes = await extract(t, zip(raw), [reference], { config: { ...config, maxArtifactBytes: raw.length - 1 } });
  assert.equal(bytes.result.assets.length, 0); assert.equal(bytes.result.issues[0].code, 'DOCUMENT_TOO_LARGE');
});

test('compressed raster pages and SVG wrappers retain original evidence when eager PNG copies would exhaust the artifact budget', async t => {
  const raw = await sharp({ create: { width: 300, height: 300, channels: 3, background: '#123456' } }).jpeg().toBuffer();
  const svg = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="300" height="300"><image href="glyph.png" width="300" height="300"/></svg>');
  const bytes = Buffer.from(zipSync({ 'OPS/Images/glyph.png': raw, 'OPS/Images/wrapper.svg': svg }));
  const budget = raw.length + svg.length;
  const { result, assetDir } = await extract(t, bytes, [reference, { ...reference, source: '../Images/wrapper.svg', key: 'wrapper' }], { config: { ...config, maxArtifactBytes: budget } });
  assert.deepEqual(result.issues, []); assert.equal(result.assets.length, 2); assert.equal(result.bytes, budget);
  assert.equal(result.files.length, 2); assert.ok(result.assets.every(asset => asset.normalizationDeferred && !asset.pngPath));
  for (const asset of result.assets) {
    const normalized = await normalizedAsset(assetDir, asset);
    assert.equal((await sharp(normalized).metadata()).format, 'png');
  }
});

test('SVG materialization normalizes dependency EXIF orientation and rejects unverified or over-budget dependencies', async t => {
  const pixels = Buffer.from(Array.from({ length: 15 }, (_, index) => index < 6 ? [255, 0, 0] : [0, 0, 255]).flat());
  const raw = await sharp(pixels, { raw: { width: 3, height: 5, channels: 3 } }).jpeg().withMetadata({ orientation: 6 }).toBuffer();
  const svg = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="5" height="3"><image href="pixel.jpg" width="5" height="3"/></svg>');
  const { result, assetDir } = await extract(t, Buffer.from(zipSync({ 'OPS/Images/wrapper.svg': svg, 'OPS/Images/pixel.jpg': raw })), [{ ...reference, source: '../Images/wrapper.svg' }]);
  assert.deepEqual(result.issues, []);
  const normalized = await normalizedAsset(assetDir, result.assets[0]);
  assert.equal((await sharp(normalized).metadata()).width, 5);
  assert.deepEqual(await sharp(normalized).removeAlpha().raw().toBuffer(), await sharp((await normalizeEbookImage(raw, config)).bytes).removeAlpha().raw().toBuffer());
  await assert.rejects(normalizeEbookImage(svg, config), { code: 'EBOOK_IMAGE_EXTERNAL_REFERENCE' });
  await assert.rejects(normalizeEbookImage(svg, { ...config, maxImagePixels: 14 }, { dependencies: { 'pixel.jpg': raw } }), { code: 'DOCUMENT_TOO_LARGE' });
});

test('SVG image snapshots preserve children of navigation links and resolve percentage viewports from the source viewBox', async t => {
  const inlineSvg = '<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="100%" height="100%" viewBox="0 0 3835 2048"><defs><clipPath id="clip"><rect width="3835" height="2048"/></clipPath></defs><a xlink:href="../chapter.xhtml" target="_top"><rect width="3835" height="2048" fill="#123456" clip-path="url(#clip)"/></a></svg>';
  const imageConfig = { ...config, maxImagePixels: 16 << 20, maxImageDimension: 8192 };
  const { result, assetDir } = await extract(t, zip(await png()), [{ ...reference, source: '', inlineSvg }], { config: imageConfig });
  assert.deepEqual(result.issues, []); assert.equal(result.assets[0].width, 3835); assert.equal(result.assets[0].height, 2048);
  assert.equal(await readFile(join(assetDir, result.assets[0].originalPath), 'utf8'), inlineSvg);
  const normalized = await normalizeEbookImage(Buffer.from(inlineSvg), imageConfig);
  const pixel = await sharp(normalized.bytes).extract({ left: 1, top: 1, width: 1, height: 1 }).removeAlpha().raw().toBuffer();
  assert.deepEqual([...pixel], [0x12, 0x34, 0x56]);
});

test('SVG snapshots avoid expanding a compressed JPEG beyond the XML attribute limit through an intermediate PNG', async t => {
  const width = 2048, height = 1536, pixels = Buffer.alloc(width * height * 3);
  let value = 0x12345678;
  for (let at = 0; at < pixels.length; at++) { value ^= value << 13; value ^= value >>> 17; value ^= value << 5; pixels[at] = value & 255; }
  const raw = await sharp(pixels, { raw: { width, height, channels: 3 } }).jpeg({ quality: 85 }).toBuffer();
  const imageConfig = { ...config, maxImageBytes: 32 << 20, maxImagePixels: 16 << 20, maxImageDimension: 8192 };
  const raster = await normalizeEbookImage(raw, imageConfig);
  assert.ok(Math.ceil(raster.bytes.length / 3) * 4 > 10_000_000);
  const svg = Buffer.from(`<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}"><image href="page.jpg" width="${width}" height="${height}"/></svg>`);
  const normalized = await normalizeEbookImage(svg, imageConfig, { dependencies: { 'page.jpg': raw } });
  assert.equal(normalized.width, width); assert.equal(normalized.height, height);
  assert.equal((await sharp(normalized.bytes).metadata()).format, 'png');
});

test('manifest file inventory accounts for raster evidence persisted before a later SVG dependency fails', async t => {
  const svg = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="3" height="5"><image href="../Images/cover.png"/><image href="../Images/missing.png"/></svg>');
  const bytes = Buffer.from(zipSync({ 'OPS/Covers/title.svg': svg, 'OPS/Images/cover.png': await png() }));
  const { result, assetDir } = await extract(t, bytes, [{ ...reference, source: '../Covers/title.svg' }]);
  assert.equal(result.assets[0].pngPath, undefined); assert.equal(result.issues.length, 1);
  assert.deepEqual(result.files.map(file => file.path).sort(), (await readdir(assetDir)).sort());
  assert.equal(result.files.reduce((sum, file) => sum + file.bytes, 0), result.bytes);
  for (const file of result.files) assert.equal(createHash('sha256').update(await readFile(join(assetDir, file.path))).digest('hex'), file.sha256);
});

test('animated GIF defers normalization while preserving its first-frame limitation', async t => {
  const raw = await sharp(Buffer.from([255, 0, 0, 0, 0, 255]), { raw: { width: 1, height: 2, channels: 3, pageHeight: 1 } }).gif({ delay: [100, 100], loop: 0 }).toBuffer();
  const { result, assetDir } = await extract(t, zip(raw));
  assert.deepEqual(result.issues, []); assert.equal(result.assets[0].sourceFrames, 2); assert.equal(result.assets[0].firstFrameOnly, true);
  assert.equal(result.assets[0].originalMediaType, 'image/gif');
  assert.equal(result.assets[0].height, 1);
  assert.equal(result.assets[0].normalizationDeferred, true);
  const pixels = await sharp((await normalizeEbookImage(await readFile(join(assetDir, result.assets[0].originalPath)), config)).bytes).removeAlpha().raw().toBuffer();
  assert.deepEqual([...pixels], [255, 0, 0]);
});

test('JPEG normalization applies source EXIF orientation before removing metadata', async t => {
  const raw = await sharp({ create: { width: 3, height: 5, channels: 3, background: '#123456' } }).jpeg().withMetadata({ orientation: 6 }).toBuffer();
  const { result, assetDir } = await extract(t, zip(raw));
  assert.deepEqual(result.issues, []); assert.equal(result.assets[0].width, 5); assert.equal(result.assets[0].height, 3);
  assert.equal(result.assets[0].originalMediaType, 'image/jpeg');
  assert.equal(result.assets[0].sourceOrientation, 6); assert.equal(result.assets[0].normalizationDeferred, true);
  const metadata = await sharp((await normalizeEbookImage(await readFile(join(assetDir, result.assets[0].originalPath)), config)).bytes).metadata();
  assert.equal(metadata.width, 5); assert.equal(metadata.height, 3);
});

test('APNG initial-frame normalization retains animation metadata even when the decoder exposes one page', async t => {
  const chunk = (type, data) => {
    const length = Buffer.alloc(4); length.writeUInt32BE(data.length);
    const body = Buffer.concat([Buffer.from(type), data]); let crc = 0xffffffff;
    for (const byte of body) { crc ^= byte; for (let bit = 0; bit < 8; bit++) crc = crc & 1 ? 0xedb88320 ^ crc >>> 1 : crc >>> 1; }
    const checksum = Buffer.alloc(4); checksum.writeUInt32BE((crc ^ 0xffffffff) >>> 0);
    return Buffer.concat([length, body, checksum]);
  };
  const frame = (sequence) => { const value = Buffer.alloc(26); value.writeUInt32BE(sequence); value.writeUInt32BE(1, 4); value.writeUInt32BE(1, 8); value.writeUInt16BE(1, 20); value.writeUInt16BE(10, 22); return chunk('fcTL', value); };
  const red = await sharp({ create: { width: 1, height: 1, channels: 3, background: '#ff0000' } }).png().toBuffer();
  const blue = await sharp({ create: { width: 1, height: 1, channels: 3, background: '#0000ff' } }).png().toBuffer();
  const parts = raw => { const result = []; for (let at = 8; at + 12 <= raw.length;) { const end = at + raw.readUInt32BE(at) + 12; result.push({ type: raw.toString('ascii', at + 4, at + 8), data: raw.subarray(at + 8, end - 4), raw: raw.subarray(at, end) }); at = end; } return result; };
  const reds = parts(red), blues = parts(blue), animation = Buffer.alloc(8); animation.writeUInt32BE(2);
  const sequence = Buffer.alloc(4); sequence.writeUInt32BE(2);
  const raw = Buffer.concat([red.subarray(0, 8), reds[0].raw, chunk('acTL', animation), frame(0), ...reds.filter(part => part.type === 'IDAT').map(part => part.raw), frame(1), chunk('fdAT', Buffer.concat([sequence, ...blues.filter(part => part.type === 'IDAT').map(part => part.data)])), chunk('IEND', Buffer.alloc(0))]);
  const { result } = await extract(t, zip(raw));
  assert.deepEqual(result.issues, []); assert.equal(result.assets[0].sourceFrames, 2); assert.equal(result.assets[0].firstFrameOnly, true);
});
