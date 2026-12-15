import test from 'node:test';
import assert from 'node:assert/strict';
import iconv from 'iconv-lite';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { inspectEbookZip } from '../dist/ebook/ebook-format.js';
import { prepareEbookMetadataXml } from '../dist/ebook/ebook-xml.js';
import { parseEbook } from '../dist/ebook/ebook-parser.js';

function crc32(bytes) {
  let crc = 0xffffffff;
  for (const byte of bytes) { crc ^= byte; for (let bit = 0; bit < 8; bit++) crc = crc & 1 ? 0xedb88320 ^ crc >>> 1 : crc >>> 1; }
  return (crc ^ 0xffffffff) >>> 0;
}
function unicodePath(raw, text, crc = crc32(raw)) {
  const name = Buffer.from(text), extra = Buffer.alloc(9 + name.length);
  extra.writeUInt16LE(0x7075); extra.writeUInt16LE(5 + name.length, 2); extra[4] = 1; extra.writeUInt32LE(crc, 5); name.copy(extra, 9);
  return extra;
}
function archive(definitions) {
  const local = [], central = []; let offset = 0;
  for (const { raw, localRaw = raw, flags = 0, extra = Buffer.alloc(0), data = Buffer.alloc(0) } of definitions) {
    const header = Buffer.alloc(30); header.writeUInt32LE(0x04034b50); header.writeUInt16LE(flags, 6); header.writeUInt16LE(localRaw.length, 26);
    const directory = Buffer.alloc(46); directory.writeUInt32LE(0x02014b50); directory.writeUInt16LE(flags, 8);
    directory.writeUInt16LE(raw.length, 28); directory.writeUInt16LE(extra.length, 30); directory.writeUInt32LE(offset, 42);
    for (const [target, at] of [[header, 14], [directory, 16]]) { target.writeUInt32LE(crc32(data), at); target.writeUInt32LE(data.length, at + 4); target.writeUInt32LE(data.length, at + 8); }
    local.push(header, localRaw, data); central.push(directory, raw, extra); offset += header.length + localRaw.length + data.length;
  }
  const directory = Buffer.concat(central), end = Buffer.alloc(22); end.writeUInt32LE(0x06054b50); end.writeUInt16LE(definitions.length, 8); end.writeUInt16LE(definitions.length, 10);
  end.writeUInt32LE(directory.length, 12); end.writeUInt32LE(offset, 16);
  return Buffer.concat([...local, directory, end]);
}
const inspect = definitions => inspectEbookZip(archive(definitions), {});
const corrupt = error => error.code === 'DOCUMENT_CORRUPT';

test('ZIP default CP437 remains canonical while undeclared UTF-8 and GB18030 are reversible lookup aliases', () => {
  const latin = inspect([{ raw: iconv.encode('café.txt', 'cp437') }])[0];
  assert.equal(latin.name, 'café.txt'); assert.deepEqual(latin.aliases, []);
  for (const encoding of ['utf-8', 'gb18030']) {
    const raw = iconv.encode('OPS/新约22.jpg', encoding), entry = inspect([{ raw }])[0];
    assert.equal(entry.name, iconv.decode(raw, 'cp437'));
    assert.ok(entry.aliases.includes('OPS/新约22.jpg'));
  }
});

test('ZIP Unicode Path verifies CRC/version, preserves the standard name as alias and refuses conflicts', () => {
  const raw = iconv.encode('café.txt', 'cp437');
  const entry = inspect([{ raw, extra: unicodePath(raw, '正文.txt') }])[0];
  assert.equal(entry.name, '正文.txt'); assert.deepEqual(entry.aliases, ['café.txt']);
  assert.equal(inspect([{ raw, extra: unicodePath(raw, 'ignored.txt', 0) }])[0].name, 'café.txt');
  assert.throws(() => inspect([{ raw, extra: Buffer.concat([unicodePath(raw, 'one.txt'), unicodePath(raw, 'two.txt')]) }]), corrupt);
  assert.throws(() => inspect([{ raw: Buffer.from('name'), flags: 0x800, extra: unicodePath(Buffer.from('name'), 'other') }]), corrupt);
  assert.throws(() => inspect([{ raw, extra: unicodePath(raw, '../outside') }]), corrupt);
});

test('ZIP strict UTF-8, raw local names, path safety and cross-encoding uniqueness are enforced', () => {
  assert.equal(inspect([{ raw: Buffer.from('正文.txt'), flags: 0x800 }])[0].name, '正文.txt');
  assert.throws(() => inspect([{ raw: Buffer.from([0xff]), flags: 0x800 }]), corrupt);
  assert.throws(() => inspect([{ raw: Buffer.from([0x82]), localRaw: Buffer.from([0x83]) }]), corrupt);
  for (const name of ['../outside', '/absolute', 'C:/absolute', 'folder\\outside', 'a\0b', './same', 'folder//same']) assert.throws(() => inspect([{ raw: Buffer.from(name) }]), corrupt);
  assert.throws(() => inspect([{ raw: iconv.encode('新约.txt', 'gb18030') }, { raw: Buffer.from('新约.txt'), flags: 0x800 }]), corrupt);
  assert.throws(() => inspect([{ raw: Buffer.from('same') }, { raw: Buffer.from('same') }]), corrupt);
  assert.throws(() => inspect([{ raw: Buffer.from('name'), extra: Buffer.from([0x75, 0x70, 0x20, 0]) }]), corrupt);
});

test('metadata XML strips external public/system DOCTYPE without resolving resources and preserves line positions', () => {
  for (const declaration of ['<!DOCTYPE ncx PUBLIC "-//NISO//DTD ncx 2005-1//EN"\n "http://www.daisy.org/z3986/2005/ncx-2005-1.dtd">', "<!DOCTYPE package SYSTEM 'file:///private/not-opened.dtd'>", '<!DOCTYPE container>']) {
    const source = `<?xml version="1.0"?>\n${declaration}\n<ncx/>`, prepared = prepareEbookMetadataXml(source);
    assert.ok(!prepared.includes('<!DOCTYPE')); assert.equal(prepared.length, source.length);
    assert.equal(prepared.split('\n').length, source.split('\n').length); assert.match(prepared, /<ncx\/>$/);
  }
  const neutral = '<!-- <!DOCTYPE fake [<!ENTITY x "unsafe">]> --><?test "<!DOCTYPE fake>"?><ncx><![CDATA[<!DOCTYPE literal [<!ENTITY x>]>]]></ncx>';
  assert.equal(prepareEbookMetadataXml(neutral), neutral);
});

test('metadata XML refuses entity definitions, internal subsets, duplicate/misplaced and malformed DOCTYPEs', () => {
  for (const source of [
    '<!DOCTYPE ncx [<!ENTITY x SYSTEM "file:///private">]><ncx/>',
    '<!DOCTYPE ncx SYSTEM "https://example.invalid/external" [ ]><ncx/>',
    '<!ENTITY x "expansion"><ncx/>', '<!DOCTYPE ncx><!DOCTYPE ncx><ncx/>', '<ncx/><!DOCTYPE ncx>',
    '<!DOCTYPE ncx PUBLIC "only-one"><ncx/>', '<!DOCTYPE ncx SYSTEM "unterminated><ncx/>', '<!DOCTYPE ncx garbage><ncx/>',
  ]) assert.throws(() => prepareEbookMetadataXml(source), corrupt, source);
});

test('EPUB package Unicode references select legacy ZIP aliases across safe external metadata DOCTYPEs', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'ebook-compat-')); t.after(() => rm(directory, { recursive: true, force: true }));
  const path = join(directory, 'legacy.epub');
  const member = (name, text, encoding = 'utf-8') => ({ raw: iconv.encode(name, encoding), data: Buffer.from(text) });
  const entries = [
    member('mimetype', 'application/epub+zip'),
    member('META-INF/container.xml', '<!DOCTYPE container SYSTEM "file:///not-opened.dtd"><container><rootfiles><rootfile full-path="OPS/书.opf"/></rootfiles></container>'),
    member('OPS/书.opf', '<!DOCTYPE package PUBLIC "-//Example//DTD package//EN" "https://example.invalid/not-opened.dtd"><package><metadata><title>Alias fixture</title></metadata><manifest><item id="c" href="章节.xhtml" media-type="application/xhtml+xml"/><item id="toc" href="目录.ncx" media-type="application/x-dtbncx+xml"/></manifest><spine toc="toc"><itemref idref="c"/></spine></package>', 'gb18030'),
    member('OPS/目录.ncx', '<!DOCTYPE ncx PUBLIC "-//NISO//DTD ncx 2005-1//EN" "https://example.invalid/not-opened.dtd"><ncx><navMap><navPoint><navLabel><text>Read</text></navLabel><content src="章节.xhtml#start"/></navPoint></navMap></ncx>', 'gb18030'),
    member('OPS/章节.xhtml', '<html><body><h1 id="start">Unicode source</h1><p>完整正文 tail</p></body></html>', 'gb18030'),
  ];
  await writeFile(path, archive(entries));
  const parsed = await parseEbook(path, 'epub', {}, join(directory, 'resources'));
  assert.match(parsed.view, /完整正文 tail/); assert.equal(parsed.document.metadata.title, 'Alias fixture');
  assert.equal(parsed.document.sections[0].href, 'OPS/章节.xhtml'); assert.equal(parsed.document.navigation[0].target.kind, 'internal');
});

test('EPUB deduplicates identical manifest declarations with evidence and refuses every conflicting attribute', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'ebook-duplicate-manifest-')); t.after(() => rm(directory, { recursive: true, force: true }));
  const path = join(directory, 'duplicate.epub');
  const fixture = duplicate => archive([
    { raw: Buffer.from('mimetype'), data: Buffer.from('application/epub+zip') },
    { raw: Buffer.from('META-INF/container.xml'), data: Buffer.from('<container><rootfiles><rootfile full-path="book.opf"/></rootfiles></container>') },
    { raw: Buffer.from('book.opf'), data: Buffer.from(`<package><manifest><item id="c" href="chapter.xhtml" media-type="application/xhtml+xml"/>${duplicate}</manifest><spine><itemref idref="c"/></spine></package>`) },
    { raw: Buffer.from('chapter.xhtml'), data: Buffer.from('<html><body><p>One source chapter only</p></body></html>') },
  ]);
  await writeFile(path, fixture('<item media-type="application/xhtml+xml" href="chapter.xhtml" id="c"/>'));
  const parsed = await parseEbook(path, 'epub', {}, join(directory, 'resources'));
  assert.equal(parsed.document.sections.length, 1); assert.equal(parsed.view, 'One source chapter only\n');
  assert.ok(parsed.warnings.some(w => w.startsWith('EBOOK_DUPLICATE_MANIFEST_ITEM_IGNORED:')));
  for (const changed of ['href="other.xhtml" media-type="application/xhtml+xml"', 'href="chapter.xhtml" media-type="text/html"', 'href="chapter.xhtml" media-type="application/xhtml+xml" fallback="other"', 'href="chapter.xhtml" media-type="application/xhtml+xml" properties="nav"']) {
    await writeFile(path, fixture(`<item id="c" ${changed}/>`));
    await assert.rejects(parseEbook(path, 'epub', {}, join(directory, 'resources')), corrupt);
  }
});
