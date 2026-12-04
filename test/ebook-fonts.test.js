import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtemp, readFile, writeFile, mkdir, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { zipSync } from 'fflate';
import { decodeEpubFont, IDPF_FONT_OBFUSCATION as IDPF, ADOBE_FONT_OBFUSCATION as ADOBE } from '../dist/ebook-fonts.js';
import { EbookArchive } from '../dist/ebook-archive.js';
import { extractEbookPackage } from '../dist/ebook-package.js';
import { parseEbook } from '../dist/ebook-parser.js';
import { loadEbookAssets } from '../dist/ebook-assets.js';

const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const config = { maxInputBytes: 16 << 20, maxArchiveEntries: 100, maxUncompressedBytes: 16 << 20, maxXmlBytes: 4 << 20, maxImageBytes: 4 << 20, maxArtifactBytes: 16 << 20 };
const idpfKey = Buffer.from('a9993e364706816aba3e25717850c26c9cd0d89d', 'hex');
const uuid = 'urn:uuid:00112233-4455-6677-8899-aabbccddeeff', adobeKey = Buffer.from('00112233445566778899aabbccddeeff', 'hex');
function fontFixture() {
  const bytes = Buffer.alloc(2048);
  for (let i = 28; i < bytes.length; i++) bytes[i] = i % 251;
  bytes.writeUInt32BE(0x00010000); bytes.writeUInt16BE(1, 4); bytes.write('name', 12); bytes.writeUInt32BE(28, 20); bytes.writeUInt32BE(bytes.length - 28, 24);
  return bytes;
}
function obfuscate(source, key, limit) { return Buffer.from(source.map((byte, index) => index < limit ? byte ^ key[index % key.length] : byte)); }
function inventory() { return { schema: 'ebook-images-v1', assets: [], issues: [], files: [], bytes: 0 }; }
const encryptedData = (algorithm, href) => `<EncryptedData><EncryptionMethod Algorithm="${algorithm}"/><CipherData><CipherReference URI="${href}"/></CipherData></EncryptedData>`;

test('IDPF and Adobe font transforms use the specified key and exact prefix, preserving source bytes', () => {
  const original = fontFixture();
  for (const [algorithm, key, prefix, metadata] of [
    [IDPF, idpfKey, 1040, { uniqueIdentifier: ' a\tb\r\nc ' }],
    [ADOBE, adobeKey, 1024, { uniqueIdentifier: 'unrelated-numeric-id', adobeFontIdentifier: uuid }],
  ]) {
    const source = obfuscate(original, key, prefix), before = hash(source), result = decodeEpubFont(source, algorithm, metadata, 4096);
    assert.deepEqual(result.bytes, original); assert.equal(result.mimeType, 'font/ttf'); assert.equal(result.extension, 'ttf'); assert.equal(hash(source), before);
    assert.deepEqual(source.subarray(prefix), original.subarray(prefix)); assert.notDeepEqual(source.subarray(0, prefix), original.subarray(0, prefix));
  }
  const identifier = 'a\u00a0bc', source = obfuscate(original, createHash('sha1').update(identifier).digest(), 1040);
  assert.deepEqual(decodeEpubFont(source, IDPF, { uniqueIdentifier: identifier }, 4096).bytes, original, 'non-XML whitespace belongs to the identifier');
});

test('EPUB font decoding refuses unknown algorithms, missing keys, invalid font structure and byte overruns', () => {
  const source = obfuscate(fontFixture(), idpfKey, 1040);
  assert.throws(() => decodeEpubFont(source, 'https://unknown.invalid/encryption', {}, 4096), { code: 'DOCUMENT_ENCRYPTED' });
  assert.throws(() => decodeEpubFont(source, IDPF, {}, 4096), { code: 'DOCUMENT_CORRUPT' });
  assert.throws(() => decodeEpubFont(source, ADOBE, { adobeFontIdentifier: '123' }, 4096), { code: 'DOCUMENT_CORRUPT' });
  assert.throws(() => decodeEpubFont(source, IDPF, { uniqueIdentifier: 'wrong' }, 4096), { code: 'DOCUMENT_CORRUPT' });
  assert.throws(() => decodeEpubFont(source, IDPF, { uniqueIdentifier: 'abc' }, 1024), { code: 'DOCUMENT_TOO_LARGE' });
  const outside = fontFixture(); outside.writeUInt32BE(outside.length, 20);
  assert.throws(() => decodeEpubFont(obfuscate(outside, idpfKey, 1040), IDPF, { uniqueIdentifier: 'abc' }, 4096), { code: 'DOCUMENT_CORRUPT' });
  const shortWoff = Buffer.alloc(12); shortWoff.write('wOFF');
  assert.throws(() => decodeEpubFont(obfuscate(shortWoff, idpfKey, 1040), IDPF, { uniqueIdentifier: 'abc' }, 4096), { code: 'DOCUMENT_CORRUPT' });
});

test('EPUB package retains source/decoded font hashes and publishes decoded fonts through Unicode ZIP aliases', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'epub-font-assets-')); t.after(() => rm(directory, { recursive: true, force: true }));
  const output = join(directory, 'assets'); await mkdir(output);
  const original = fontFixture(), rawIdpf = obfuscate(original, idpfKey, 1040), rawAdobe = obfuscate(original, adobeKey, 1024);
  const bytes = Buffer.from(zipSync({
    mimetype: Buffer.from('application/epub+zip'),
    'META-INF/container.xml': Buffer.from('<container><rootfiles><rootfile full-path="OPS/book.opf"/></rootfiles></container>'),
    'OPS/book.opf': Buffer.from(`<package unique-identifier="uid"><metadata><identifier id="uid"> a&#9;b&#13;&#10;c </identifier><identifier>${uuid}</identifier></metadata><manifest><item id="c" href="chapter.xhtml" media-type="application/xhtml+xml"/><item id="f1" href="Fonts/字体.ttf" media-type="font/ttf"/><item id="f2" href="Fonts/adobe.ttf" media-type="font/ttf"/></manifest><spine><itemref idref="c"/></spine></package>`),
    'META-INF/encryption.xml': Buffer.from(`<encryption>${encryptedData(IDPF, 'OPS/Fonts/字体.ttf')}${encryptedData(ADOBE, 'OPS/Fonts/adobe.ttf')}</encryption>`),
    'OPS/chapter.xhtml': Buffer.from('<html><body><p>Unicode body</p></body></html>'),
    'OPS/Fonts/字体.ttf': rawIdpf, 'OPS/Fonts/adobe.ttf': rawAdobe,
    'OPS/Styles/style.css': Buffer.from('@font-face{font-family:Book;src:url(../Fonts/字体.ttf)}'),
  }));
  for (let at = 0; at + 46 <= bytes.length; at++) {
    const signature = bytes.readUInt32LE(at);
    if (signature === 0x02014b50) { bytes.writeUInt16LE(bytes.readUInt16LE(at + 8) & ~0x800, at + 8); const local = bytes.readUInt32LE(at + 42); bytes.writeUInt16LE(bytes.readUInt16LE(local + 6) & ~0x800, local + 6); }
  }
  const path = join(directory, 'book.epub'); await writeFile(path, bytes);
  const parsed = await parseEbook(path, 'epub', config, output), manifest = inventory();
  assert.equal(parsed.document.metadata.uniqueIdentifier, ' a\tb\r\nc '); assert.equal(parsed.document.metadata.adobeFontIdentifier, uuid);
  await extractEbookPackage(new EbookArchive(bytes, config), output, manifest, config, parsed.document.metadata);
  assert.deepEqual(manifest.issues, []);
  const resource = manifest.resources.find(value => value.href === 'OPS/Fonts/字体.ttf');
  assert.ok(resource); assert.equal(resource.sourceSha256, hash(rawIdpf)); assert.equal(resource.decodedSha256, hash(original));
  assert.deepEqual(await readFile(join(output, resource.originalPath)), rawIdpf); assert.deepEqual(await readFile(join(output, resource.path)), original);
  assert.equal(manifest.resources.find(value => value.href === 'OPS/Fonts/adobe.ttf').decodedSha256, hash(original));
  assert.ok(manifest.resources.some(value => value.href !== resource.href && value.sourceSha256 === resource.sourceSha256));
  assert.equal(manifest.bytes, manifest.files.reduce((sum, file) => sum + file.bytes, 0));
  assert.equal(manifest.files.length, 4, 'two original streams, one deduplicated decoded stream, one CSS');
  await loadEbookAssets(Buffer.from(JSON.stringify(manifest)), name => readFile(join(output, name)), config);
  await assert.rejects(extractEbookPackage(new EbookArchive(bytes, config), output, inventory(), config), { code: 'DOCUMENT_ENCRYPTED' });
  await assert.rejects(extractEbookPackage(new EbookArchive(bytes, config), output, inventory(), { ...config, maxArtifactBytes: 1 }, parsed.document.metadata), { code: 'DOCUMENT_TOO_LARGE' });
});

test('bad obfuscated fonts retain original evidence without publishing broken fonts as usable resources', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'epub-font-failure-')); t.after(() => rm(directory, { recursive: true, force: true }));
  const raw = Buffer.alloc(100, 3), bytes = Buffer.from(zipSync({ 'font.ttf': raw })), manifest = inventory();
  await extractEbookPackage(new EbookArchive(bytes, config), directory, manifest, config, { uniqueIdentifier: 'abc', fontObfuscation: [{ href: 'font.ttf', algorithm: IDPF }] });
  assert.equal(manifest.resources.length, 0); assert.equal(manifest.files.length, 1); assert.equal(manifest.files[0].sha256, hash(raw));
  assert.equal(manifest.issues[0].code, 'EBOOK_FONT_DEOBFUSCATION_FAILED');
  const unknown = { fontObfuscation: [{ href: 'font.ttf', algorithm: 'unknown' }] };
  await assert.rejects(extractEbookPackage(new EbookArchive(bytes, config), directory, inventory(), config, unknown), { code: 'DOCUMENT_ENCRYPTED' });
});
