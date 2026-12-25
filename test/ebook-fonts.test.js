import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtemp, readFile, writeFile, mkdir, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { zipSync } from 'fflate';
import { decodeEpubFont, IDPF_FONT_OBFUSCATION as IDPF, ADOBE_FONT_OBFUSCATION as ADOBE } from '../dist/ebook/ebook-fonts.js';
import { EbookArchive } from '../dist/ebook/ebook-archive.js';
import { extractEbookPackage } from '../dist/ebook/ebook-package.js';
import { parseEbook } from '../dist/ebook/ebook-parser.js';
import { loadEbookAssets } from '../dist/ebook/ebook-assets.js';
import { buildEbookHtmlExport } from '../dist/ebook/ebook-export.js';
import { withRecoveryMode } from '../dist/recovery-policy.js';
import { fontWithCmap } from './word-embedded-font-fixture.js';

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
function inventory() { return { schema: 'ebook-images', assets: [], issues: [], files: [], bytes: 0 }; }
const encryptedData = (algorithm, href) => `<EncryptedData><EncryptionMethod Algorithm="${algorithm}"/><CipherData><CipherReference URI="${href}"/></CipherData></EncryptedData>`;

test('EPUB projects only the active packaged font and exports the same reading while retaining original XHTML', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'epub-scoped-font-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const font = fontWithCmap([[0xe100, 1], [0x03b1, 1], [0xe101, 2], [0x003d, 2], [0x00bc, 2]]);
  const html = '<html><head><link rel="stylesheet" href="../css/book.css"/></head><body><p class="math"><em>\ue100</em></p><p>\ue100 [U+E100] ⾃</p><table><tr><td class="math">\ue100</td></tr></table><math class="math"><mo>&#xE101;</mo><mn>¼</mn></math><p class="math">Ambiguous &#xE101;</p></body></html>';
  const css = '@font-face{font-family:"Local Math";src:url(../fonts/book.ttf);unicode-range:U+E100-E101}.math{font-family:"Local Math",serif}';
  const book = {
    mimetype: 'application/epub+zip',
    'META-INF/container.xml': '<container><rootfiles><rootfile full-path="book.opf"/></rootfiles></container>',
    'book.opf': '<package unique-identifier="id"><metadata><identifier id="id">abc</identifier></metadata><manifest><item id="a" href="text/a.xhtml" media-type="application/xhtml+xml"/><item id="f" href="fonts/book.ttf" media-type="font/ttf"/><item id="s" href="css/book.css" media-type="text/css"/></manifest><spine><itemref idref="a"/></spine></package>',
    'META-INF/encryption.xml': `<encryption>${encryptedData(IDPF, 'fonts/book.ttf')}</encryption>`,
    'text/a.xhtml': html, 'css/book.css': css,
  };
  const path = join(directory, 'book.epub');
  const save = source => writeFile(path, zipSync({ ...Object.fromEntries(Object.entries({ ...book, 'css/book.css': source }).map(([key, value]) => [key, Buffer.from(value)])), 'fonts/book.ttf': obfuscate(font, idpfKey, 1040) }));
  await save(css);
  for (const mode of ['strict', 'heuristic']) {
    const result = await withRecoveryMode(mode, () => parseEbook(path, 'epub', config, directory));
    assert.match(result.view, /<em>α<\/em>/);
    assert.match(result.view, /\[unknown symbol\] \[U\+E100\] ⾃/);
    assert.equal(result.document.tables[0].data.table_cells[0].text, 'α');
    const section = result.document.sections[0];
    assert.equal(section.sourceHtml, html);
    const changes = section.characterRecovery.flatMap(record => record.changes);
    assert.equal(changes.length, 5);
    const operator = changes.find(change => change.mathToken === 'operator');
    assert.equal(operator.reading, mode === 'heuristic' ? '=' : '[unknown symbol]');
    assert.ok(result.view.includes(mode === 'heuristic' ? '$=¼$' : '$\\text{[unknown symbol]}¼$'));
    assert.match(result.view, /Ambiguous \[unknown symbol\]/);
    const unresolved = changes.at(-1);
    assert.equal(unresolved.recovery.evidenceStatus, 'ambiguous');
    assert.deepEqual(unresolved.candidates.map(c => c.text).sort(), ['=', '¼']);
    assert.equal(changes[0].font.programSha256, hash(font));
    assert.notEqual(changes[0].font.sourceSha256, hash(font));
    const output = await buildEbookHtmlExport(result.document, inventory(), {}, config, {});
    const exported = output.files.find(file => file.name.endsWith('.html') && file.name !== 'index.html').bytes.toString();
    assert.match(exported, /<em>α<\/em>/);
    assert.match(exported, /\[unknown symbol\] \[U\+E100\] ⾃/);
  }
  await save(css + '@media print{.math{font-family:Another}}');
  const uncertain = await parseEbook(path, 'epub', config, directory);
  assert.match(uncertain.view, /<em>\[unknown symbol\]<\/em>/);
});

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

test('EPUB reports the member and byte offset for malformed UTF-16 and preserves valid supplementary text', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'epub-character-encoding-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const path = join(directory, 'book.epub');
  const prefix = Buffer.from('\ufeff<p>', 'utf16le');
  const save = bytes => writeFile(path, zipSync({
    'META-INF/container.xml': Buffer.from('<container><rootfiles><rootfile full-path="book.opf"/></rootfiles></container>'),
    'book.opf': Buffer.from('<package><manifest><item id="t" href="chapter.xhtml" media-type="application/xhtml+xml"/></manifest><spine><itemref idref="t"/></spine></package>'),
    'chapter.xhtml': Buffer.concat([prefix, bytes, Buffer.from('</p>', 'utf16le')]),
  }));
  await save(Buffer.from('𠀀', 'utf16le'));
  assert.match((await parseEbook(path, 'epub', config, directory)).view, /𠀀/u);
  await save(Buffer.from([0x00, 0xd8]));
  await assert.rejects(parseEbook(path, 'epub', config, directory), {
    code: 'DOCUMENT_CORRUPT', details: { backend: 'node-ebook', source: 'chapter.xhtml', encoding: 'utf-16le', byteOffset: prefix.length },
  });
});

test('EPUB resolves @font-face PUA mappings through unconditionally @imported stylesheets while staying uncertain on conditional imports', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'epub-import-font-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const font = fontWithCmap([[0xe100, 1], [0x03b1, 1]]);
  const path = join(directory, 'book.epub');
  const writeBook = mainCss => writeFile(path, zipSync({
    mimetype: Buffer.from('application/epub+zip'),
    'META-INF/container.xml': Buffer.from('<container><rootfiles><rootfile full-path="book.opf"/></rootfiles></container>'),
    'book.opf': Buffer.from('<package><manifest>'
      + '<item id="a" href="text/a.xhtml" media-type="application/xhtml+xml"/>'
      + '<item id="f" href="fonts/book.ttf" media-type="font/ttf"/>'
      + '<item id="s0" href="css/main.css" media-type="text/css"/>'
      + '<item id="s1" href="css/sub/faces.css" media-type="text/css"/>'
      + '<item id="s2" href="css/print.css" media-type="text/css"/>'
      + '</manifest><spine><itemref idref="a"/></spine></package>'),
    'text/a.xhtml': Buffer.from('<html><head><link rel="stylesheet" href="../css/main.css"/></head><body><p class="sym">\ue100</p></body></html>'),
    'css/main.css': Buffer.from(mainCss),
    'css/sub/faces.css': Buffer.from('@font-face{font-family:"SubFont";src:url(../../fonts/book.ttf)}.sym{font-family:"SubFont"}'),
    'css/print.css': Buffer.from('.sym{font-family:serif}'),
    'fonts/book.ttf': font,
  }));
  await writeBook('@import url("sub/faces.css");');
  const resolved = await parseEbook(path, 'epub', config, directory);
  assert.equal(resolved.view.trim(), 'α');
  await writeBook('@import url("sub/faces.css");\n@import url("print.css") print;');
  const conditional = await parseEbook(path, 'epub', config, directory);
  assert.equal(conditional.view.trim(), '[unknown symbol]');
});
