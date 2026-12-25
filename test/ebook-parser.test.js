import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdir, mkdtemp, readFile, writeFile, rm, access } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { fileURLToPath } from 'node:url';
import { zipSync, strToU8 } from 'fflate';
import { resolveConfig } from '../dist/config.js';
import { DEFAULTS } from '../dist/document-service.js';
import { parseEbook, resolveEbookTarget } from '../dist/ebook/ebook-parser.js';
import { readEbook, ebookHealth, detectEbookFormat } from '../dist/ebook/ebook-reader.js';
import { isEbook } from '../dist/document-formats.js';
import { epubFixture, mobiFixture, falsifyZipExpandedSize } from './ebook-fixtures.js';
import { workspaceTemporary } from './workspace-temporary.js';

async function parseFixture(t, bytes, format = 'epub', config = {}) {
  const directory = await mkdtemp(join(tmpdir(), 'ebook-parser-test-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const source = join(directory, `source.${format}`); await writeFile(source, bytes);
  return { directory, source, parsed: await parseEbook(source, format, { ...DEFAULTS, ...config }, join(directory, 'resources')) };
}

test('EPUB preserves list items, table spans/caption, formula structure, anchors, image alt and source links', async t => {
  const html = '<h1 id="c1">Heading</h1><p>E=mc<sup>2</sup>, H<sub>2</sub>O; <a href="#note">note</a></p><ul><li><p>first</p><ul><li>nested</li></ul></li><li>second</li></ul><math><mfrac><mi>a</mi><mi>b</mi></mfrac><mo>+</mo><msup><mi>x</mi><mn>2</mn></msup></math><table><caption>Useful table</caption><tr><th rowspan="2">Span</th><td>A</td></tr><tr><td>B</td></tr></table><figure><img src="pic.png" alt="Original alt"/><figcaption>Independent caption</figcaption></figure><p id="note">Footnote</p><script>NEVER_INCLUDE</script>';
  const { parsed } = await parseFixture(t, epubFixture({ html }));
  for (const value of ['E=mc^{2}', 'H_{2}O', '- first\n  - nested\n- second', '$\\frac{a}{b}+x^2$', 'Useful table', 'Original alt', 'Independent caption']) assert.ok(parsed.view.includes(value), value);
  assert.ok(!parsed.view.includes('NEVER_INCLUDE'));
  assert.equal(parsed.document.tables[0].data.table_cells[0].row_span, 2);
  assert.ok(parsed.document.sections[0].anchors.some(anchor => anchor.id === 'note'));
  assert.deepEqual(parsed.document.sections[0].links.map(({ href, text }) => ({ href, text })), [{ href: '#note', text: 'note' }]);
  assert.ok(parsed.document.sections[0].links[0].blockId);
  assert.match(parsed.document.sections[0].formulas[0].source, /<mfrac>/);
  assert.ok(parsed.index.blocks.every(block => block.locations[0].href === 'OPS/chapter.xhtml'));
  assert.equal(new Set(parsed.index.blocks.map(block => block.blockId)).size, parsed.index.blocks.length);
});

test('read-window readLimit does not truncate or reject a full electronic book', async t => {
  const { parsed } = await parseFixture(t, epubFixture({ html: '<p>paragraph</p>'.repeat(2101) }), 'epub', { readLimit: 1 });
  assert.equal(parsed.index.totalLines, 2101);
});

test('inline formulas in headings/tables and ordered list numbering retain meaning with control-removal evidence', async t => {
  const html = '<h1>Formula <math><mfrac><mn>1</mn><mn>2</mn></mfrac></math><img src="heading.png" alt="heading visual"/></h1><table><tr><td><math><mfrac><mn>1</mn><mn>2</mn></mfrac></math></td></tr></table><ol start="4"><li>Fourth</li><li value="8">Eighth</li><li>Ninth</li></ol><ol reversed><li>Two</li><li>One</li></ol><p>a\u202eb</p>';
  const { parsed } = await parseFixture(t, epubFixture({ html }));
  assert.ok(parsed.view.includes('Formula $\\frac{1}{2}$[figure figures/1 · alt "heading visual"]'));
  assert.equal(parsed.document.tables[0].data.table_cells[0].text, '$\\frac{1}{2}$');
  assert.match(parsed.view, /4\. Fourth\n8\. Eighth\n9\. Ninth/); assert.match(parsed.view, /2\. Two\n1\. One/);
  assert.equal(parsed.document.pictures[0].alt, 'heading visual');
  assert.ok(parsed.warnings.some(value => value.startsWith('EBOOK_CONTROL_CHARACTERS_REMOVED:')));
  assert.equal(parsed.coverage.semanticQuality, 'known-loss');
});

test('preformatted code retains its first-line and subsequent indentation', async t => {
  const code = '    if condition:\n        do_work()\n    next_step()';
  const { parsed } = await parseFixture(t, epubFixture({ html: `<pre>${code}</pre>` }));
  assert.equal(parsed.view, `[code]\n${code}\n[/code]\n`);
  assert.equal(parsed.document.texts[0].text, code);
});

test('EPUB refuses missing spine resources, DTDs, traversal, depth/entry/expanded/text budgets and forged compressed output sizes', async t => {
  for (const [bytes, config] of [
    [epubFixture({ spine: '<itemref idref="missing"/>' }), {}],
    [epubFixture({ extra: { 'META-INF/container.xml': '<!DOCTYPE container [<!ENTITY x SYSTEM "file:///private">]><container/>' } }), {}],
    [epubFixture({ extra: { '../outside': 'x' } }), {}],
    [epubFixture({ html: '<div>'.repeat(20) + 'text' + '</div>'.repeat(20) }), { maxNestingDepth: 10 }],
    [epubFixture(), { maxArchiveEntries: 1 }], [epubFixture(), { maxUncompressedBytes: 8 }],
    [epubFixture({ html: '<p>' + 'long'.repeat(100) + '</p>' }), { maxArtifactBytes: 16 }],
    [falsifyZipExpandedSize(epubFixture({ html: '<p>' + 'long'.repeat(4000) + '</p>' }), 'OPS/chapter.xhtml', '<html><body><p>'), {}],
  ]) await assert.rejects(parseFixture(t, bytes, 'epub', config), error => ['DOCUMENT_CORRUPT', 'DOCUMENT_TOO_LARGE'].includes(error.code));
});

test('EPUB font obfuscation is scoped to declared fonts; encrypted text is refused', async t => {
  const encryption = uri => `<encryption><EncryptedData><EncryptionMethod Algorithm="http://www.idpf.org/2008/embedding"/><CipherData><CipherReference URI="${uri}"/></CipherData></EncryptedData></encryption>`;
  const { parsed } = await parseFixture(t, epubFixture({ extra: { 'META-INF/encryption.xml': encryption('OPS/font.otf'), 'OPS/font.otf': 'font' } }));
  assert.deepEqual(parsed.document.metadata.fontObfuscation, [{ href: 'OPS/font.otf', algorithm: 'http://www.idpf.org/2008/embedding' }]);
  await assert.rejects(parseFixture(t, epubFixture({ extra: { 'META-INF/encryption.xml': encryption('OPS/chapter.xhtml') } })), { code: 'DOCUMENT_ENCRYPTED' });
});

test('MOBI6 plain/PalmDOC and HUFF preserve body attributes/case and missing body tags', async t => {
  for (const [compression, exth] of [[1, false], [2, false], [1, true], [2, true], [17480, true], [17480, false]]) for (const html of [
    '<HTML><BODY class="book"><h1>Case</h1><p>完整中文 body tail</p></BODY></HTML>',
    '<h1>Missing body</h1><p>完整中文 body tail</p>',
  ]) {
    const { parsed } = await parseFixture(t, mobiFixture({ html, compression, exth }), 'mobi');
    assert.match(parsed.view, /完整中文 body tail/);
    assert.equal(parsed.document.metadata.title, 'MOBI fixture');
  }
});

test('MOBI rejects DRM, truncated text, malformed PalmDOC references, invalid KF8 and cyclic/oversized HUFF explicitly', async t => {
  const cycle = mobiFixture({ compression: 17480 });
  const cdic = cycle.readUInt32BE(78 + 3 * 8); cycle.writeUInt16BE(1, cdic + 18); cycle[cdic + 20] = 0;
  for (const [bytes, code] of [
    [mobiFixture({ encryption: 1 }), 'DOCUMENT_ENCRYPTED'],
    [mobiFixture({ declaredLength: 9999 }), 'DOCUMENT_CORRUPT'],
    [mobiFixture({ declaredLength: 10 }), 'DOCUMENT_CORRUPT'],
    [mobiFixture({ compression: 2, exth: false, rawText: Buffer.from([0x80]) }), 'DOCUMENT_CORRUPT'],
    [mobiFixture({ compression: 2, exth: false, rawText: Buffer.from([0x80, 0x08]) }), 'DOCUMENT_CORRUPT'],
    [mobiFixture({ boundaries: [0, 0] }), 'DOCUMENT_CORRUPT'],
    [cycle, 'DOCUMENT_CORRUPT'],
    [mobiFixture({ compression: 17480, html: '<p>' + 'x'.repeat(5000) + '</p>' }), 'DOCUMENT_CORRUPT'],
  ]) await assert.rejects(parseFixture(t, bytes, 'mobi'), { code });
  await assert.rejects(parseFixture(t, mobiFixture({ version: 8 }), 'azw3'));
});

test('format detection recognizes content and leaves unrelated ZIP budgets to its own parser', () => {
  assert.equal(isEbook('awz3'), false);
  assert.equal(detectEbookFormat(epubFixture(), DEFAULTS), 'epub');
  assert.equal(detectEbookFormat(mobiFixture(), DEFAULTS), 'mobi');
  assert.equal(detectEbookFormat(mobiFixture({ version: 8 }), DEFAULTS), 'azw3');
  assert.equal(detectEbookFormat(Buffer.from(zipSync({ '[Content_Types].xml': strToU8('Office') })), { ...DEFAULTS, maxArchiveEntries: 1, maxUncompressedBytes: 1 }), undefined);
});

test('worker produces verified artifact roles, detects fingerprint drift and honors cancellation/timeout', async t => {
  const { source, directory } = await parseFixture(t, epubFixture());
  const health = await ebookHealth(DEFAULTS);
  const result = await readEbook(source, join(directory, 'out'), 'epub', DEFAULTS, undefined, health.parseFingerprint);
  assert.deepEqual(result.artifacts, { document: 'ebook.json', sources: 'ebook-sections.bin', view: 'view.txt', index: 'line-index.json', images: 'ebook-images.json' });
  assert.equal(result.pageCount, null); assert.equal(result.locationKind, 'ebook-section');
  assert.match(await readFile(join(directory, 'out', 'view.txt'), 'utf8'), /body tail/);
  await assert.rejects(readEbook(source, join(directory, 'bad'), 'epub', DEFAULTS, undefined, 'stale'), { code: 'DOCUMENT_BACKEND_UNAVAILABLE' });
  await assert.rejects(readEbook(source, join(directory, 'abort'), 'epub', DEFAULTS, AbortSignal.abort()), { code: 'FS_ABORTED' });
  await assert.rejects(readEbook(source, join(directory, 'timeout'), 'epub', { ...DEFAULTS, totalTimeoutMs: 1 }), { code: 'DOCUMENT_TIMEOUT' });
});

test('multi-chapter EPUB and MOBI6 corpus (plus optional external Alice samples) preserves all sections and reading order', async t => {
  const romans = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII'];
  const epubEntries = {
    mimetype: [strToU8('application/epub+zip'), { level: 0 }],
    'META-INF/container.xml': strToU8('<container xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="OPS/book.opf" media-type="application/oebps-package+xml"/></rootfiles></container>'),
    'OPS/book.opf': strToU8(`<package xmlns="http://www.idpf.org/2007/opf" version="2.0"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Multi-chapter Book</dc:title></metadata><manifest><item id="toc" href="toc.ncx" media-type="application/x-dtbncx+xml"/>${romans.map((_, i) => `<item id="c${i + 1}" href="c${i + 1}.xhtml" media-type="application/xhtml+xml"/>`).join('')}</manifest><spine toc="toc">${romans.map((_, i) => `<itemref idref="c${i + 1}"/>`).join('')}</spine></package>`),
    'OPS/toc.ncx': strToU8(`<ncx><navMap>${romans.map((r, i) => `<navPoint id="n${i + 1}"><navLabel><text>CHAPTER ${r}</text></navLabel><content src="c${i + 1}.xhtml"/></navPoint>`).join('')}</navMap></ncx>`),
  };
  for (const [i, r] of romans.entries()) {
    const ending = i === romans.length - 1 ? '<p>It was a wonderful dream.</p>' : `<p>Narrative body for chapter ${i + 1}.</p>`;
    epubEntries[`OPS/c${i + 1}.xhtml`] = strToU8(`<html xmlns="http://www.w3.org/1999/xhtml"><head><title>CHAPTER ${r}</title></head><body><h1>CHAPTER ${r}</h1>${ending}</body></html>`);
  }
  const mobiHtml = `<html><body>${romans.map((r, i) => `<h1>CHAPTER ${r}</h1>${i === romans.length - 1 ? '<p>It was a wonderful dream.</p>' : `<p>Narrative body for chapter ${i + 1}.</p>`}`).join('<mbp:pagebreak/>')}</body></html>`;
  for (const [bytes, format] of [[Buffer.from(zipSync(epubEntries)), 'epub'], [mobiFixture({ html: mobiHtml }), 'mobi']]) {
    const { parsed } = await parseFixture(t, bytes, format);
    assert.match(parsed.view, /CHAPTER I/); assert.match(parsed.view, /CHAPTER XII/);
    assert.match(parsed.view, /wonderful dream/); assert.equal(parsed.document.sections.length, 12);
  }
  const samples = process.env.DSH_DOCUMENT_EBOOK_SAMPLES ?? fileURLToPath(new URL('../.local/ebook-validation/samples/', import.meta.url));
  let hasExternalAlice = false;
  try { await access(join(samples, 'alice-gutenberg.epub')); hasExternalAlice = true; } catch {}
  if (hasExternalAlice) {
    for (const [name, format] of [['alice-gutenberg.epub', 'epub'], ['alice-mobi6.mobi', 'mobi'], ['alice-kf8.azw3', 'azw3']]) {
      const directory = await mkdtemp(join(tmpdir(), 'ebook-alice-test-')); t.after(() => rm(directory, { recursive: true, force: true }));
      const parsed = await parseEbook(join(samples, name), format, DEFAULTS, join(directory, 'resources'));
      assert.match(parsed.view, /CHAPTER I/); assert.match(parsed.view, /CHAPTER XII/);
      assert.match(parsed.view, /wonderful dream/); assert.ok(parsed.document.sections.length >= 10);
    }
  }
});

test('EPUB indexed target resolution, pre-indexed navigation depth, and streamed JSON artifacts match JSON.stringify byte-for-byte', async t => {
  const dir = await workspaceTemporary('dsh-epub-indexed-');
  t.after(() => rm(dir, { recursive: true, force: true }));

  const epubBytes = Buffer.from(zipSync({
    mimetype: [strToU8('application/epub+zip'), { level: 0 }],
    'META-INF/container.xml': strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">
  <rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles>
</container>`),
    'OEBPS/content.opf': strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<package xmlns="http://www.idpf.org/2007/opf" version="2.0" unique-identifier="uid">
  <metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Indexed Book</dc:title><dc:language>en</dc:language></metadata>
  <manifest>
    <item id="ncx" href="toc.ncx" media-type="application/x-dtbncx+xml"/>
    <item id="c1" href="ch1.xhtml" media-type="application/xhtml+xml"/>
    <item id="c2" href="ch2.xhtml" media-type="application/xhtml+xml"/>
  </manifest>
  <spine toc="ncx"><itemref idref="c1"/><itemref idref="c2"/></spine>
</package>`),
    'OEBPS/toc.ncx': strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" version="2005-1">
  <navMap>
    <navPoint id="n1" playOrder="1"><navLabel><text>Part One</text></navLabel><content src="ch1.xhtml#h1"/>
      <navPoint id="n2" playOrder="2"><navLabel><text>Part Two</text></navLabel><content src="ch2.xhtml#dup"/></navPoint>
    </navPoint>
  </navMap>
</ncx>`),
    'OEBPS/ch1.xhtml': strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<html xmlns="http://www.w3.org/1999/xhtml"><head><title>Ch1</title></head><body>
  <h1 id="h1">Chapter One</h1>
  <p>See <a href="ch2.xhtml#dup">target anchor</a>.</p>
</body></html>`),
    'OEBPS/ch2.xhtml': strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<html xmlns="http://www.w3.org/1999/xhtml"><head><title>Ch2</title></head><body>
  <p id="dup">First duplicate anchor target.</p>
  <p id="dup">Second duplicate anchor target.</p>
</body></html>`),
  }));

  const epubPath = join(dir, 'indexed.epub');
  const outDir = join(dir, 'out');
  await writeFile(epubPath, epubBytes);
  await mkdir(outDir, { recursive: true });

  const result = await readEbook(epubPath, outDir, 'epub', resolveConfig());
  assert.equal(result.sectionCount, 2);

  for (const name of ['ebook.json', 'line-index.json', 'ebook-images.json']) {
    const raw = await readFile(join(outDir, name), 'utf8');
    assert.equal(raw, JSON.stringify(JSON.parse(raw)), `${name} streamed JSON must match JSON.stringify byte-for-byte`);
  }

  const doc = JSON.parse(await readFile(join(outDir, 'ebook.json'), 'utf8'));
  const resolved = resolveEbookTarget(doc, 'OEBPS/ch1.xhtml', 'ch2.xhtml#dup');
  assert.equal(resolved.kind, 'internal');
  assert.equal(resolved.section, 2);
  assert.equal(resolved.blockId, doc.sections[1].blocks[0]);
  assert.equal(doc.sections[0].links[0].target.blockId, doc.sections[1].blocks[0]);
  assert.equal(doc.navigation[1].target.blockId, doc.sections[1].blocks[0]);

  const tinyOut = join(dir, 'out-tiny');
  await mkdir(tinyOut, { recursive: true });
  await assert.rejects(
    () => readEbook(epubPath, tinyOut, 'epub', resolveConfig({ maxArtifactBytes: 256 })),
    err => err.code === 'DOCUMENT_TOO_LARGE',
  );
});
