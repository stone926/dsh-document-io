import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtemp, mkdir, readFile, writeFile, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { zipSync } from 'fflate';
import { ebookMediaType, ebookMediaByteBudget, epubMediaDeclarations } from '../dist/ebook/ebook-media.js';
import { EbookArchive } from '../dist/ebook/ebook-archive.js';
import { extractEbookPackage } from '../dist/ebook/ebook-package.js';
import { parseEbook } from '../dist/ebook/ebook-parser.js';
import { buildEbookHtmlExport } from '../dist/ebook/ebook-export.js';
import { DocumentService } from '../dist/document-service.js';
import sharp from 'sharp';
import { hostHarness } from './host-document-fixture.js';

const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const config = { maxInputBytes: 16 << 20, maxArtifactBytes: 16 << 20, maxXmlBytes: 1 << 20, maxImageBytes: 1024, maxArchiveEntries: 100 };
function mp4() { const value = Buffer.alloc(128); value.writeUInt32BE(24); value.write('ftypisom', 4); value.write('isommp42', 16); value.writeUInt32BE(104, 24); value.write('mdat', 28); return value; }
function mp3() { return Buffer.concat([Buffer.from([0xff, 0xfb, 0x90, 0x64]), Buffer.alloc(2048)]); }
function wav() { const value = Buffer.alloc(76); value.write('RIFF'); value.writeUInt32LE(68, 4); value.write('WAVEfmt ', 8); value.writeUInt32LE(16, 16); value.writeUInt16LE(1, 20); value.writeUInt16LE(1, 22); value.writeUInt32LE(8000, 24); value.writeUInt32LE(16000, 28); value.writeUInt16LE(2, 32); value.writeUInt16LE(16, 34); value.write('data', 36); value.writeUInt32LE(32, 40); return value; }
function inventory() { return { schema: 'ebook-images', assets: [], issues: [], files: [], bytes: 0 }; }
async function directory(t) { const path = await mkdtemp(join(tmpdir(), 'ebook-media-')); t.after(() => rm(path, { recursive: true, force: true })); return path; }

test('public EPUB export retains audio above image limits and video poster pixels', async t => {
  const workspace = await directory(t), sound = mp3(), poster = await sharp({ create: { width: 3, height: 2, channels: 3, background: '#123456' } }).png().toBuffer();
  const bytes = Buffer.from(zipSync({ mimetype: Buffer.from('application/epub+zip'),
    'META-INF/container.xml': Buffer.from('<container><rootfiles><rootfile full-path="book.opf"/></rootfiles></container>'),
    'book.opf': Buffer.from('<package><manifest><item id="c" href="c.xhtml" media-type="application/xhtml+xml"/><item id="m" href="sound.mp3" media-type="audio/mpeg"/><item id="p" href="poster.png" media-type="image/png"/></manifest><spine><itemref idref="c"/></spine></package>'),
    'c.xhtml': Buffer.from('<html><body><p>Static explanation</p><audio src="sound.mp3" autoplay=""/><video poster="poster.png"/></body></html>'), 'sound.mp3': sound, 'poster.png': poster }));
  const source = { path: 'media.epub', identity: 'media', world: 'test', scope: 'test', stat: async () => ({ kind: 'file', version: 'v1', size: bytes.length }), open: async function* () { yield bytes; } };
  const service = new DocumentService({ maxImageBytes: 1024 }, { workspace, officeWorker: { request: async () => { throw Error('Unexpected Office worker request'); }, dispose: async () => {} } });
  t.after(() => service.close()); const args = { source, format: 'epub', workspace };
  const reading = await service.readResource(args); assert.ok(reading.lines.some(line => line.text.includes('Static explanation')));
  const lines = reading.lines.map(row => row.text).join('\n');
  assert.match(lines, /\[audio media\/1\.mp3 · export only\]/u);
  assert.doesNotMatch(lines, /poster\.png|figures\//u);
  const original = await service.exportResource({ ...args, resourceUri: reading.root + '/media/1.mp3', exportFormat: 'original' });
  assert.deepEqual(original.mainFiles[0].data, sound);
  const exported = await service.exportResource({ ...args, exportFormat: 'html' }), html = exported.mainFiles.find(file => file.name.startsWith('chapters/')).data.toString();
  assert.deepEqual(exported.assetFiles.find(file => file.name.endsWith('.mp3')).data, sound);
  assert.deepEqual(exported.assetFiles.find(file => file.name.endsWith('.png')).data, poster);
  assert.match(html, /poster="\.\.\/assets\/[a-f\d]+\.png"/); assert.match(html, /controls=""/); assert.doesNotMatch(html, /autoplay/);
  const rawExport = await service.exportResource({ ...args, exportFormat: 'json' }), raw = JSON.parse(rawExport.mainFiles.find(file => file.name === rawExport.main).data);
  const image = raw.pictures.find(picture => picture.usage === 'poster'); assert.ok(image.resourceUri);
  const rendered = await service.renderResource({ ...args, resourceUri: image.resourceUri }); assert.equal(rendered.width, 3); assert.equal(rendered.height, 2);
});

test('media allowlist checks typed container headers without promoting scripts or arbitrary named bytes', () => {
  assert.deepEqual(ebookMediaType(mp3(), 'audio/mpeg'), { extension: 'mp3', mimeType: 'audio/mpeg' });
  assert.deepEqual(ebookMediaType(mp4(), 'video/mp4'), { extension: 'mp4', mimeType: 'video/mp4' });
  assert.deepEqual(ebookMediaType(mp4(), 'audio/mp4'), { extension: 'm4a', mimeType: 'audio/mp4' });
  assert.deepEqual(ebookMediaType(wav(), 'audio/x-wav'), { extension: 'wav', mimeType: 'audio/wav' });
  assert.equal(ebookMediaType(mp4(), 'constructor'), undefined); assert.equal(ebookMediaType(mp3(), 'text/html'), undefined);
  for (const bytes of [Buffer.alloc(0), Buffer.from('<script>active()</script>'), Buffer.from('ID3short')]) assert.equal(ebookMediaType(bytes, 'audio/mpeg'), undefined);
  const invalid = mp4(); invalid.writeUInt32BE(0xffffffff); assert.equal(ebookMediaType(invalid, 'video/mp4'), undefined);
  assert.equal(ebookMediaType(mp4(), 'audio/mpeg'), undefined);
  assert.equal(ebookMediaByteBudget({ maxInputBytes: 8000, maxArtifactBytes: 9000 }), 8000);
});

test('OPF media declarations use XML attributes and one URI decode, excluding comments, strings and unsafe entities', () => {
  const source = '<!DOCTYPE package SYSTEM "https://example.invalid/not-opened.dtd"><opf:package><opf:metadata><![CDATA[<item href="fake.mp4" media-type="video/mp4"/>]]></opf:metadata><opf:manifest><!-- <item href="comment.mp3" media-type="audio/mpeg"/> --><opf:item media-type="audio/mpeg" href="Audio/a%2520b.mp3"/><opf:item href="Video/a&amp;b.mp4" media-type="video/mp4"/><opf:item href="script.js" media-type="application/javascript"/></opf:manifest></opf:package>';
  assert.deepEqual(epubMediaDeclarations(source, 'OPS/book.opf', 4096), [{ href: 'OPS/Audio/a%20b.mp3', mimeType: 'audio/mpeg' }, { href: 'OPS/Video/a&b.mp4', mimeType: 'video/mp4' }]);
  for (const href of ['../../../outside.mp4', 'https://example.invalid/remote.mp4', '%2foutside.mp4', '%68ttps%3a//example.invalid/remote.mp4', 'bad%zz.mp4']) assert.throws(() => epubMediaDeclarations(`<package><manifest><item href="${href}" media-type="video/mp4"/></manifest></package>`, 'OPS/book.opf', 4096), { code: 'DOCUMENT_CORRUPT' });
  assert.throws(() => epubMediaDeclarations('<!DOCTYPE package [<!ENTITY x "unsafe">]><package/>', 'book.opf', 4096), { code: 'DOCUMENT_CORRUPT' });
  assert.throws(() => epubMediaDeclarations(source, 'book.opf', 8), { code: 'DOCUMENT_TOO_LARGE' });
});

test('package media preserves original streams and hashes, exporting native controls without autoplay or event execution', async t => {
  const root = await directory(t), output = join(root, 'assets'); await mkdir(output);
  const video = mp4(), sound = mp3();
  const source = '<html><body><video src="../Video/clip.mp4#t=1,2" autoplay="autoplay" onplay="active()" preload="auto"></video><audio autoplay=""><source src="../Audio/sound.mp3" type="audio/mpeg"/></audio></body></html>';
  const bytes = Buffer.from(zipSync({
    mimetype: Buffer.from('application/epub+zip'), 'META-INF/container.xml': Buffer.from('<container><rootfiles><rootfile full-path="OPS/book.opf"/></rootfiles></container>'),
    'OPS/book.opf': Buffer.from('<package><manifest><item id="c" href="Text/c.xhtml" media-type="application/xhtml+xml"/><item id="v" href="Video/clip.mp4" media-type="video/mp4"/><item id="a" href="Audio/sound.mp3" media-type="audio/mpeg"/></manifest><spine><itemref idref="c"/></spine></package>'),
    'OPS/Text/c.xhtml': Buffer.from(source), 'OPS/Video/clip.mp4': video, 'OPS/Audio/sound.mp3': sound,
    'OPS/Video/orphan.mp4': mp4(),
  }));
  const path = join(root, 'source.epub'); await writeFile(path, bytes);
  const parsed = await parseEbook(path, 'epub', config, output), manifest = inventory(); await extractEbookPackage(new EbookArchive(bytes, config), output, manifest, config, parsed.document.metadata);
  assert.deepEqual(manifest.issues, []); assert.equal(manifest.resources.length, 2); assert.equal(manifest.files.length, 2);
  assert.equal(manifest.resources.some(resource => resource.href.endsWith('orphan.mp4')), false, 'only exact manifest media declarations are admitted');
  const artifacts = {};
  for (const file of manifest.files) artifacts[file.path] = await readFile(join(output, file.path));
  for (const resource of manifest.resources) { assert.equal(resource.originalPath, resource.path); assert.equal(hash(artifacts[resource.path]), resource.sourceSha256); assert.equal(artifacts[resource.path].length, resource.sourceBytes); }
  const html = await buildEbookHtmlExport(parsed.document, manifest, artifacts, config), chapter = html.files.find(file => file.name === 'chapters/00001.html').bytes.toString();
  assert.deepEqual(html.issues, []); assert.ok(chapter.includes(`../assets/${hash(video)}.mp4#t=1,2`)); assert.ok(chapter.includes(`../assets/${hash(sound)}.mp3`));
  assert.equal((chapter.match(/controls=""/g) ?? []).length, 2); assert.equal((chapter.match(/preload="none"/g) ?? []).length, 2); assert.ok(!chapter.includes('autoplay')); assert.ok(!chapter.includes('onplay'));
  assert.deepEqual(html.assetFiles.find(file => file.name.endsWith('.mp4')).bytes, video); assert.deepEqual(html.assetFiles.find(file => file.name.endsWith('.mp3')).bytes, sound);
  assert.match(chapter, /media-src (?:&#39;|')self(?:&#39;|')/);
});

test('media budgets use input/artifact bounds; missing and invalid declared streams retain precise evidence', async t => {
  const root = await directory(t), bytes = Buffer.from(zipSync({ 'book.opf': Buffer.from('<package><manifest><item href="bad.mp4" media-type="video/mp4"/><item href="missing.mp3" media-type="audio/mpeg"/></manifest></package>'), 'bad.mp4': Buffer.from('<script>not a media stream</script>') }));
  const manifest = inventory(); await extractEbookPackage(new EbookArchive(bytes, config), root, manifest, config, { packagePath: 'book.opf' });
  assert.deepEqual(manifest.issues.map(issue => issue.code).sort(), ['EBOOK_MEDIA_RESOURCE_MISSING', 'EBOOK_MEDIA_TYPE_UNAVAILABLE']); assert.equal(manifest.resources.length, 0); assert.equal(manifest.files.length, 1);
  const output = join(root, 'bounded'); await mkdir(output);
  await assert.rejects(extractEbookPackage(new EbookArchive(bytes, config), output, inventory(), { ...config, maxArtifactBytes: 1 }, { packagePath: 'book.opf' }), { code: 'DOCUMENT_TOO_LARGE' });
});

test('EPUB reads and original exports bind the first admitted local source and keep repeated occurrences', async t => {
  const h = await hostHarness(t), name = 'chapter.epub', body = '<html><body>'
    + '<video src="video.mp4#t=0,1" title="Opening"></video><audio title="Listening lesson"><source src="bad.mp3"/><source src="a%201.mp3"/></audio>'
    + '<p>Repeat</p><video src="video.mp4" title="Closing"/><audio src="https://example.invalid/a.mp3"/>'
    + '<audio src="bad.mp3"/><video src="a%201.mp3"/></body></html>';
  const bytes = zipSync({ mimetype: Buffer.from('application/epub+zip'),
    'META-INF/container.xml': Buffer.from('<container><rootfiles><rootfile full-path="book.opf"/></rootfiles></container>'),
    'book.opf': Buffer.from('<package><manifest><item id="c" href="c.xhtml" media-type="application/xhtml+xml"/>'
      + '<item id="sound" href="a%201.mp3" media-type="audio/mpeg"/><item id="bad" href="bad.mp3" media-type="audio/mpeg"/>'
      + '<item id="video" href="video.mp4" media-type="video/mp4"/></manifest><spine><itemref idref="c"/></spine></package>'),
    'c.xhtml': Buffer.from(body), 'a 1.mp3': mp3(), 'video.mp4': mp4(), 'bad.mp3': Buffer.from('wrong') });
  await writeFile(join(h.directory, name), bytes);
  const file = 'docio://chapter.epub/versions/1/';
  const read = await h.call('read', { query: name });
  const text = read.content[0].text;
  assert.equal(read.isError, false, text);
  assert.equal(text.match(/video media\/1\.mp4 · export only/gu)?.length, 2, text);
  assert.match(text, /audio media\/2\.mp3 · export only/u);
  assert.match(text, /audio · external/u);
  assert.match(text, /audio · original unavailable/u);
  assert.match(text, /video · original unavailable/u);
  assert.doesNotMatch(text, /media\/3|example\.invalid|media\/index|figures\//);
  assert.match(text, /alt "Opening"/u);
  assert.match(text, /alt "Closing"/u);
  assert.match(text, /alt "Listening lesson"/u);
  const index = await h.call('read', { query: file + 'media/index.txt' });
  assert.match(index.content[0].text, /audio "Listening lesson"/u);
  assert.doesNotMatch(index.content[0].text, /Opening|Closing/u);
  for (const [route, expected] of [['media/1.mp4', mp4()], ['media/2.mp3', mp3()]]) {
    const file_path = file + route;
    const handle = await h.call('read', { query: file_path });
    assert.match(handle.content[0].text, /format="original"/u);
    const exportResult = await h.call('export', { query: file_path, format: 'original' });
    assert.equal(exportResult.isError, false, JSON.stringify(exportResult.error));
    assert.deepEqual(await readFile(exportResult.value.file.path), expected);
  }
  assert.ok((await h.call('export', { query: file + 'media/1.mp3', format: 'original' })).isError);
});
