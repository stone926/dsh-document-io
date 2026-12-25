import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { crc32, deflateRawSync } from 'node:zlib';
import { zipSync, strToU8 } from 'fflate';
import { readEbookZipEntry } from '../dist/ebook/ebook-archive.js';
import { inspectEbookZip } from '../dist/ebook/ebook-format.js';

const LIMITS = { maxArchiveEntries: 100, maxUncompressedBytes: 64 * 1024 * 1024 };

function member(content, { method = 8, size = content.length, crc = crc32(content), packed } = {}) {
  const data = packed ?? (method === 8 ? deflateRawSync(content) : Buffer.from(content));
  const bytes = Buffer.concat([Buffer.from('leading bytes of the archive'), data, Buffer.from('trailing')]);
  return { bytes, entry: { name: 'OPS/member.bin', size, crc, dataOffset: 28, compressedSize: data.length, method } };
}

test('a stored and a deflated member are returned with their declared size and checksum', () => {
  const text = Buffer.from('chapter text '.repeat(4000));
  for (const method of [0, 8]) {
    const { bytes, entry } = member(text, { method });
    assert.ok(readEbookZipEntry(bytes, entry, 1 << 20).equals(text));
  }
  const empty = member(Buffer.alloc(0));
  assert.equal(readEbookZipEntry(empty.bytes, empty.entry, 1).length, 0);
  const noise = Buffer.concat(Array.from({ length: 9400 }, (_, index) => createHash('sha256').update(String(index)).digest()));
  const packed = member(noise);
  assert.ok(packed.entry.compressedSize > 100000);
  assert.ok(readEbookZipEntry(packed.bytes, packed.entry, 1 << 20).equals(noise));
});

test('a real archive member is read through its inspected entry', () => {
  const page = 'Body text of the first chapter. '.repeat(500);
  const archive = Buffer.from(zipSync({ mimetype: [strToU8('application/epub+zip'), { level: 0 }], 'OPS/1.xhtml': strToU8(page) }));
  const entries = inspectEbookZip(archive, LIMITS);
  const chapter = entries.find(entry => entry.name === 'OPS/1.xhtml');
  assert.equal(chapter.method, 8);
  assert.equal(readEbookZipEntry(archive, chapter, 1 << 20).toString('utf8'), page);
  assert.equal(readEbookZipEntry(archive, entries.find(entry => entry.name === 'mimetype'), 64).toString('ascii'), 'application/epub+zip');
});

test('EPUB with non-UTF-8 CSS stylesheet degrades gracefully without rejecting chapter text', async t => {
  const { mkdtemp, rm, writeFile } = await import('node:fs/promises');
  const { tmpdir } = await import('node:os');
  const { join } = await import('node:path');
  const { parseEbook } = await import('../dist/ebook/ebook-parser.js');
  const { resolveConfig } = await import('../dist/config.js');
  const dir = await mkdtemp(join(tmpdir(), 'epub-bad-css-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  // Unlabelled CSS with GB18030 Chinese comment bytes ("条目", 0xCC 0xF5 is invalid UTF-8)
  const gbkCss = Buffer.concat([Buffer.from('/* '), Buffer.from([0xcc, 0xf5, 0xc4, 0xbf]), Buffer.from(' */\n.head { font-size: 1.5em; text-align: center; }\np { color: #333; }\n')]);
  const epub = Buffer.from(zipSync({
    mimetype: [strToU8('application/epub+zip'), { level: 0 }],
    'META-INF/container.xml': strToU8('<?xml version="1.0"?><container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles></container>'),
    'OEBPS/content.opf': strToU8('<?xml version="1.0" encoding="utf-8"?><package xmlns="http://www.idpf.org/2007/opf" version="2.0"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Test</dc:title></metadata><manifest><item id="c1" href="ch1.xhtml" media-type="application/xhtml+xml"/><item id="s1" href="style.css" media-type="text/css"/></manifest><spine><itemref idref="c1"/></spine></package>'),
    'OEBPS/style.css': new Uint8Array(gbkCss),
    'OEBPS/ch1.xhtml': strToU8('<?xml version="1.0" encoding="utf-8"?><html xmlns="http://www.w3.org/1999/xhtml"><head><link rel="stylesheet" href="style.css"/></head><body><p class="head">标题</p><p>正文内容正常可读。</p></body></html>'),
  }));
  const filePath = join(dir, 'book.epub');
  await writeFile(filePath, epub);
  const parsed = await parseEbook(filePath, 'epub', resolveConfig());
  assert.match(parsed.view, /^## 标题\n正文内容正常可读。\n$/);
  assert.ok(parsed.warnings.some(w => JSON.stringify(w).includes('EBOOK_EXPORT_STYLESHEET_ENCODING_INVALID')));

  // @charset "gb18030"; declares encoding per CSS Syntax Level 3 and decodes cleanly without warnings
  const declaredCss = Buffer.concat([Buffer.from('@charset "gb18030";\n/* '), Buffer.from([0xcc, 0xf5, 0xc4, 0xbf]), Buffer.from(' */\n.head { font-size: 1.5em; text-align: center; }\n')]);
  const epubDeclared = Buffer.from(zipSync({
    mimetype: [strToU8('application/epub+zip'), { level: 0 }],
    'META-INF/container.xml': strToU8('<?xml version="1.0"?><container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles></container>'),
    'OEBPS/content.opf': strToU8('<?xml version="1.0" encoding="utf-8"?><package xmlns="http://www.idpf.org/2007/opf" version="2.0"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Test</dc:title></metadata><manifest><item id="c1" href="ch1.xhtml" media-type="application/xhtml+xml"/><item id="s1" href="style.css" media-type="text/css"/></manifest><spine><itemref idref="c1"/></spine></package>'),
    'OEBPS/style.css': new Uint8Array(declaredCss),
    'OEBPS/ch1.xhtml': strToU8('<?xml version="1.0" encoding="utf-8"?><html xmlns="http://www.w3.org/1999/xhtml"><head><link rel="stylesheet" href="style.css"/></head><body><p class="head">标题</p><p>正文。</p></body></html>'),
  }));
  const declaredPath = join(dir, 'declared.epub');
  await writeFile(declaredPath, epubDeclared);
  const parsedDeclared = await parseEbook(declaredPath, 'epub', resolveConfig());
  assert.match(parsedDeclared.view, /^## 标题\n正文。\n$/);
  assert.equal(parsedDeclared.document.sections[0].stylesheets[0].source.includes('条目'), true);
  assert.ok(!parsedDeclared.warnings.some(w => w.startsWith('EBOOK_EXPORT_STYLESHEET_ENCODING_INVALID:')));
});

test('a member that expands past its declared size is refused as corrupt', () => {
  const content = Buffer.alloc(200000, 0x61);
  for (const declared of [0, 1, 4096, content.length - 1]) {
    const { bytes, entry } = member(content, { size: declared });
    assert.throws(() => readEbookZipEntry(bytes, entry, 1 << 20),
      error => error.code === 'DOCUMENT_CORRUPT' && /expanded beyond its declared size: OPS\/member\.bin/.test(error.message), String(declared));
  }
});

test('a damaged member is corrupt and a member over its budget is too large', () => {
  const content = Buffer.from('chapter text '.repeat(4000));
  const corrupt = (options, pattern, limit = 1 << 20) => {
    const { bytes, entry } = member(content, options);
    assert.throws(() => readEbookZipEntry(bytes, entry, limit), error => error.code === 'DOCUMENT_CORRUPT' && pattern.test(error.message), String(pattern));
  };
  const packed = deflateRawSync(content);
  corrupt({ packed: packed.subarray(0, packed.length - 8) }, /decompression failed/);
  corrupt({ packed: Buffer.alloc(0) }, /decompression failed/);
  corrupt({ packed: Buffer.from([0xff, 0xff, 0xff, 0xff, 0xff, 0xff]) }, /decompression failed/);
  corrupt({ crc: (crc32(content) ^ 1) >>> 0 }, /checksum\/size mismatch/);
  corrupt({ size: content.length + 1 }, /checksum\/size mismatch/);
  corrupt({ method: 0, crc: 0 }, /checksum\/size mismatch/);
  corrupt({ method: 12 }, /Unsupported EPUB compression/);
  const { bytes, entry } = member(content);
  assert.throws(() => readEbookZipEntry(bytes, entry, content.length - 1), error => error.code === 'DOCUMENT_TOO_LARGE');
  assert.throws(() => readEbookZipEntry(bytes, { ...entry, dataOffset: bytes.length }, 1 << 20), error => error.code === 'DOCUMENT_CORRUPT' && /byte range is invalid/.test(error.message));
});

test('EPUB ZIP accepts trailing zero padding after EOCD, non-tabular tables preserve flow text, and missing spine items degrade gracefully', async t => {
  const { detectEbookFormat, inspectEbookZip } = await import('../dist/ebook/ebook-format.js');
  const { zipSync } = await import('fflate');
  const { mkdtemp, writeFile, rm } = await import('node:fs/promises');
  const { tmpdir } = await import('node:os');
  const { join } = await import('node:path');
  const { parseEbook } = await import('../dist/ebook/ebook-parser.js');
  const { resolveConfig } = await import('../dist/config.js');
  const dir = await mkdtemp(join(tmpdir(), 'ebook-resilience-'));
  t.after(() => rm(dir, { recursive: true, force: true }));

  const epub = Buffer.from(zipSync({
    '/': [Buffer.alloc(0), { level: 0 }],
    mimetype: [Buffer.from('application/epub+zip'), { level: 0 }],
    'META-INF/container.xml': Buffer.from('<?xml version="1.0"?><container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles></container>'),
    'OEBPS/content.opf': Buffer.from('<?xml version="1.0"?><package xmlns="http://www.idpf.org/2007/opf" version="2.0" unique-identifier="id"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Resilience</dc:title><dc:identifier id="id">urn:uuid:2</dc:identifier><dc:language>zh</dc:language></metadata><manifest><item id="ch1" href="ch1.xhtml" media-type="application/xhtml+xml"/><item id="missing" href="missing.xhtml" media-type="application/xhtml+xml"/></manifest><spine><itemref idref="ch1"/><itemref idref="missing"/></spine></package>'),
    'OEBPS/ch1.xhtml': Buffer.from('<?xml version="1.0" encoding="utf-8"?><html xmlns="http://www.w3.org/1999/xhtml"><body><table class="layout"><div>Title inside layout table</div></table><p>Body text</p></body></html>'),
  }));
  const padded = Buffer.concat([epub, Buffer.alloc(16, 0)]);
  assert.equal(detectEbookFormat(padded, resolveConfig()), 'epub');
  assert.ok(inspectEbookZip(padded, LIMITS).every(e => e.name !== '/'));

  // Non-zero trailing byte still rejected
  const corruptTail = Buffer.concat([epub, Buffer.from([0, 1, 0])]);
  assert.throws(() => inspectEbookZip(corruptTail, LIMITS), { code: 'DOCUMENT_CORRUPT' });

  // Zero padding beyond 512 bytes is rejected
  const overPadded = Buffer.concat([epub, Buffer.alloc(513, 0)]);
  assert.throws(() => inspectEbookZip(overPadded, LIMITS), { code: 'DOCUMENT_CORRUPT' });

  // Ambiguous EOCD inside a trailing comment plus zero padding is rejected
  const fakeEocd = Buffer.alloc(22);
  fakeEocd.writeUInt32LE(0x06054b50, 0);
  const ambiguous = Buffer.concat([epub, fakeEocd, Buffer.alloc(4, 0)]);
  assert.throws(() => inspectEbookZip(ambiguous, LIMITS), { code: 'DOCUMENT_CORRUPT' });

  const filePath = join(dir, 'resilient.epub');
  await writeFile(filePath, padded);
  const parsed = await parseEbook(filePath, 'epub', resolveConfig());
  assert.equal(parsed.document.tables.length, 0);
  assert.match(parsed.view, /Title inside layout table/);
  assert.match(parsed.view, /Body text/);
  assert.ok(parsed.warnings.some(w => w.startsWith('EBOOK_SPINE_RESOURCE_MISSING:') && w.includes('OEBPS/missing.xhtml')));
});
