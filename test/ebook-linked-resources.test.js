import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, writeFile, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import sharp from 'sharp';
import { zipSync, strToU8 } from 'fflate';
import { parseEbook, EBOOK_SERIALIZER_VERSION } from '../dist/ebook/ebook-parser.js';
import { DEFAULTS, DocumentService } from '../dist/document-service.js';
import { validateResult } from '../dist/validate-result.js';

function book({ extraLinks = false, image, firstFragment = 'front' } = {}) {
  const members = {
    mimetype: 'application/epub+zip', 'META-INF/container.xml': '<container><rootfiles><rootfile full-path="OPS/book.opf"/></rootfiles></container>',
    'OPS/book.opf': '<package><metadata><title>Linked resources</title></metadata><manifest><item id="one" href="one.xhtml" media-type="application/xhtml+xml"/><item id="two" href="two.xhtml" media-type="application/xhtml+xml"/><item id="cover" href="cover.xhtml" media-type="application/xhtml+xml"/><item id="nested" href="nested.xhtml" media-type="text/html"/><item id="nav-extra" href="nav-extra.xhtml" media-type="application/xhtml+xml"/><item id="unused" href="unused.xhtml" media-type="application/xhtml+xml"/><item id="ignored" href="ignored.xhtml" media-type="application/xhtml+xml"/><item id="missing" href="missing.xhtml" media-type="application/xhtml+xml"/><item id="external" href="https://example.invalid/unused.xhtml" media-type="application/xhtml+xml"/><item id="toc" href="toc.ncx" media-type="application/x-dtbncx+xml"/></manifest><spine toc="toc"><itemref idref="two"/><itemref idref="one"/></spine></package>',
    'OPS/one.xhtml': `<html><body><h1>First source member</h1><p><a href="cover.xhtml#${firstFragment}">Cover</a> <a href="cover.xhtml#front">Repeated cover</a></p>${extraLinks ? '<a href="outside.xhtml">Not in manifest</a><a href="missing.xhtml">Missing member</a><object><a href="ignored.xhtml">Ignored active fallback</a></object>' : ''}</body></html>`,
    'OPS/two.xhtml': '<html><body><h1>Second source member</h1><p>Original spine first.</p></body></html>',
    'OPS/cover.xhtml': `<html><body><h1 id="front">Linked cover</h1><a href="nested.xhtml#deep">Nested</a>${image ? '<img src="cover.png"/>' : ''}</body></html>`,
    'OPS/nested.xhtml': '<html><body><p id="deep">Nested linked reading.</p><a href="cover.xhtml#front">Cycle</a><a href="one.xhtml">Original spine</a></body></html>',
    'OPS/nav-extra.xhtml': '<html><body><p id="info">Navigation-only linked reading.</p></body></html>',
    'OPS/toc.ncx': '<ncx><navMap><navPoint><navLabel><text>Extra navigation</text></navLabel><content src="nav-extra.xhtml#info"/></navPoint></navMap></ncx>',
    'OPS/unused.xhtml': '<p>UNLINKED_RESOURCE_MUST_NOT_LOAD</p>'.repeat(2000),
    'OPS/ignored.xhtml': '<p>Ignored fallback must not add a section.</p>',
    'OPS/outside.xhtml': '<p>Unmanifested HTML must not add a section.</p>',
  };
  return Buffer.from(zipSync({ ...Object.fromEntries(Object.entries(members).map(([name, text]) => [name, strToU8(text)])), ...(image ? { 'OPS/cover.png': image } : {}) }));
}
async function parsed(t, bytes = book(), config = {}) {
  const directory = await mkdtemp(join(tmpdir(), 'ebook-linked-html-')); t.after(() => rm(directory, { recursive: true, force: true }));
  const source = join(directory, 'source.epub'); await writeFile(source, bytes);
  return parseEbook(source, 'epub', { ...DEFAULTS, ...config }, join(directory, 'resources'));
}
function checked(parsed) {
  const artifacts = { 'document.json': Buffer.from(JSON.stringify(parsed.document)), 'view.txt': Buffer.from(parsed.view), 'line-index.json': Buffer.from(JSON.stringify(parsed.index)) };
  const metadata = { format: 'epub', parserFingerprint: 'linked-test', serializerVersion: EBOOK_SERIALIZER_VERSION, locationKind: 'ebook-section', pageCount: null, sectionCount: parsed.document.sections.length, processing: 'complete', totalLines: parsed.index.totalLines, coverage: parsed.coverage, warnings: parsed.warnings };
  return () => validateResult('parse', metadata, artifacts, DEFAULTS, 'epub');
}

test('EPUB linked HTML forms a bounded deduplicated supplemental graph after the unchanged original spine', async t => {
  const result = await parsed(t, book(), { maxXmlBytes: 8192 }), sections = result.document.sections;
  assert.deepEqual(sections.map(section => section.href), ['OPS/two.xhtml', 'OPS/one.xhtml', 'OPS/cover.xhtml', 'OPS/nav-extra.xhtml', 'OPS/nested.xhtml']);
  assert.deepEqual(sections.map(section => section.spineOrdinal), [1, 2, undefined, undefined, undefined]);
  assert.ok(sections.slice(2).every(section => section.supplemental === true));
  assert.deepEqual(sections[2].linkedFrom, { href: 'OPS/one.xhtml', reference: 'cover.xhtml#front' });
  assert.deepEqual(sections[3].linkedFrom, { href: 'OPS/toc.ncx', reference: 'nav-extra.xhtml#info' });
  assert.equal(result.coverage.originalSpineSections, 2); assert.equal(result.coverage.linkedResourceSections, 3);
  for (const section of sections) for (const id of section.blocks) assert.equal(result.document.texts.find(block => block.blockId === id).locations[0].coordinateSpace, section.supplemental ? 'ebook-linked-resource' : 'ebook-spine');
  assert.equal(result.document.sections[1].links[0].target.kind, 'internal'); assert.equal(result.document.navigation[0].target.kind, 'internal');
  assert.ok(!result.view.includes('UNLINKED_RESOURCE_MUST_NOT_LOAD'));
  assert.equal(result.coverage.semanticQuality, 'not-verified'); checked(result)();
});

test('unmanifested, absent and omitted-source links do not cause unrelated HTML admission', async t => {
  const result = await parsed(t, book({ extraLinks: true }));
  assert.equal(result.document.sections.length, 5);
  for (const name of ['outside.xhtml', 'ignored.xhtml', 'unused.xhtml', 'missing.xhtml']) assert.ok(!result.document.sections.some(section => section.href.endsWith(name)));
  const links = result.document.sections[1].links;
  assert.equal(links.find(link => link.href === 'outside.xhtml').target.kind, 'unresolved');
  assert.equal(links.find(link => link.href === 'missing.xhtml').target.kind, 'unresolved');
});

test('a bad fragment does not prevent loading its real linked HTML or invalidate supplemental provenance', async t => {
  const result = await parsed(t, book({ firstFragment: 'absent-fragment' }));
  assert.equal(result.document.sections[2].href, 'OPS/cover.xhtml');
  assert.equal(result.document.sections[2].linkedFrom.reference, 'cover.xhtml#absent-fragment');
  assert.equal(result.document.sections[1].links[0].target.kind, 'unresolved');
  assert.match(result.document.sections[1].links[0].target.reason, /Fragment is absent/);
  assert.equal(result.document.sections[1].links[1].target.kind, 'internal');
  checked(result)();
});

test('supplemental source coordinates, provenance and spine ordinals are validated together', async t => {
  const original = await parsed(t);
  for (const mutate of [
    parsed => { parsed.document.sections[2].spineOrdinal = 3; },
    parsed => { parsed.document.sections[2].linkedFrom.reference = 'invented.xhtml'; },
    parsed => { parsed.document.sections[0].spineOrdinal = 2; },
    parsed => { parsed.index.blocks.find(block => block.locations[0].coordinateSpace === 'ebook-linked-resource').locations[0].coordinateSpace = 'ebook-spine'; },
  ]) { const result = structuredClone(original); mutate(result); assert.throws(checked(result), { code: 'DOCUMENT_WORKER_PROTOCOL' }); }
  const repeated = Buffer.from(zipSync({ mimetype: strToU8('application/epub+zip'), 'META-INF/container.xml': strToU8('<container><rootfiles><rootfile full-path="book.opf"/></rootfiles></container>'), 'book.opf': strToU8('<package><manifest><item id="a" href="a.xhtml" media-type="text/html"/><item id="b" href="b.xhtml" media-type="text/html"/></manifest><spine>'+ '<itemref idref="a"/>'.repeat(5) +'</spine></package>'), 'a.xhtml': strToU8('<p><a href="b.xhtml">Linked</a></p>'), 'b.xhtml': strToU8('<p>Supplement</p>') }));
  await assert.rejects(parsed(t, repeated, { maxArchiveEntries: 5 }), { code: 'DOCUMENT_TOO_LARGE' });
});

test('public supplementary cover links resolve to readable sections, image resources and local HTML chapter files', async t => {
  const workspace = await mkdtemp(join(tmpdir(), 'ebook-linked-public-')), image = await sharp({ create: { width: 3, height: 2, channels: 3, background: '#123456' } }).png().toBuffer(), bytes = book({ image });
  const source = { path: 'linked.epub', identity: 'linked-public', world: 'linked-test', scope: 'test', stat: async () => ({ kind: 'file', version: 'v1', size: bytes.length }), open: async function* () { yield bytes; } };
  const service = new DocumentService({}, { workspace, officeWorker: { request: async () => { throw Error('Unexpected Office worker request'); }, dispose: async () => {} } }); t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  const args = { source, format: 'epub', workspace }, root = await service.readResource(args), route = name => root.resourceUri.replace(/reading\.txt$/, name);
  const rawExport = await service.exportResource({ ...args, resourceUri: route('meta/ir.json'), exportFormat: 'json' }), raw = JSON.parse(rawExport.mainFiles.find(file => file.name === rawExport.main).data.toString());
  const cover = raw.sections.find(section => section.supplemental && section.href.endsWith('/cover.xhtml')), link = raw.sections[1].links.find(link => link.href === 'cover.xhtml#front');
  assert.equal(link.target.section, cover.order); assert.ok(link.reading.resourceUri.endsWith(`/sections/${cover.order}/reading.txt`));
  const reading = await service.readResource({ ...args, resourceUri: link.reading.resourceUri, offset: link.reading.offset, limit: 3 });
  assert.ok(reading.lines.some(line => /Linked cover/.test(line.text)));
  const navigation = await service.readResource({ ...args, resourceUri: route('index.txt') }); assert.ok(navigation.lines.some(line => /Linked resource 3/.test(line.text)));
  const picture = raw.pictures.find(picture => picture.section === cover.order); assert.ok(picture.resourceUri);
  const rendered = await service.renderResource({ ...args, resourceUri: picture.resourceUri }); assert.equal(rendered.width, 3); assert.equal(rendered.height, 2);
  const html = await service.exportResource({ ...args, exportFormat: 'html', includeEvidence: true }), from = html.mainFiles.find(file => file.name === 'chapters/00002.html').data.toString();
  assert.ok(from.includes('href="00003.html#front"')); assert.ok(html.mainFiles.some(file => file.name === 'chapters/00003.html'));
  const manifest = JSON.parse(html.evidenceFiles.find(file => file.name === 'ebook-chapters.json').data.toString()); assert.deepEqual(manifest.issues, []);
  assert.equal(manifest.chapters[2].supplemental, true); assert.equal(manifest.chapters[2].spineOrdinal, undefined);
  assert.match(html.mainFiles.find(file => file.name === 'index.html').data.toString(), /<h2>Linked resources<\/h2>/);
});
