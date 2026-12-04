import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import sharp from 'sharp';
import { buildEbookHtmlExport } from '../dist/ebook-export.js';

const config = { maxArtifactBytes: 4 << 20, maxXmlBytes: 1 << 20, maxArchiveEntries: 1000 };
const hash = value => createHash('sha256').update(value).digest('hex');
function section(order, sourceHtml, overrides = {}) {
  return { id: `c${order}`, href: `OPS/Text/c${order}.xhtml`, title: `Chapter ${order}`, order, sourceHtml, blocks: [], anchors: [], links: [], formulas: [], stylesheets: [], ...overrides };
}
function book(sections) { return { schema: 'ebook-document-v1', metadata: { title: 'Offline book', sourceSha256: 'source-book-sha' }, sections, texts: [], pictures: [], tables: [] }; }
function file(result, name) { const found = result.files.find(item => item.name === name); assert.ok(found, name); return found.bytes.toString('utf8'); }
function manifest(assets = [], resources = []) { return { schema: 'ebook-images-v1', assets, resources, files: [], issues: [], bytes: 0 }; }
async function png() { return sharp({ create: { width: 2, height: 3, channels: 4, background: '#123456' } }).png().toBuffer(); }
function imageAsset(raw, overrides = {}) { return { key: 'ebook:/pictures/0', section: 1, href: 'OPS/Text/c1.xhtml', source: '../Images/glyph.png', alt: '', sourceSha256: hash(raw), sourceMimeType: 'image/png', originalPath: 'glyph.original.png', originalBytes: raw.length, ...overrides }; }

test('a known missing source fragment remains diagnosed instead of becoming a broken offline chapter link', async () => {
  const source = 'c1.xhtml#missing', first = section(1, '<a href="c1.xhtml#missing">Glossary entry</a><p id="different">Definition</p>', {
    links: [{ href: source, text: 'Glossary entry', target: { kind: 'unresolved', reason: 'Fragment is absent from the source chapter.' } }],
  });
  const result = await buildEbookHtmlExport(book([first]), undefined, {}, config), html = file(result, 'chapters/00001.html');
  assert.match(html, /data-ebook-source-href="c1.xhtml#missing"/);
  assert.doesNotMatch(html, /(?:\s)href="00001.html#missing"/);
  assert.equal(result.issues[0].code, 'EBOOK_EXPORT_LINK_UNRESOLVED');
  assert.equal(result.issues[0].message, 'Fragment is absent from the source chapter.');
});

test('offline export retains source structure, ruby and vertical CSS with independent chapter style scopes', async () => {
  const html = '<html lang="ja"><head><link rel="stylesheet" href="../Styles/book.css"/></head><body class="vertical"><h2 id="top">Heading</h2><ruby>漢<rt>かん</rt></ruby><p><em>source structure</em></p></body></html>';
  const first = section(1, html, { stylesheets: [{ href: '../Styles/book.css', source: 'body {writing-mode:vertical-rl} em {color:red}', unevaluated: [] }] });
  const second = section(2, '<body><p>Other chapter</p></body>', { stylesheets: [{ href: 'OPS/Text/c2.xhtml#style-1', source: 'em{color:blue}', unevaluated: [] }] });
  const result = await buildEbookHtmlExport(book([first, second]), undefined, {}, config);
  const chapter = file(result, 'chapters/00001.html'), other = file(result, 'chapters/00002.html');
  assert.ok(chapter.includes('<ruby>漢<rt>かん</rt></ruby>')); assert.ok(chapter.includes('writing-mode:vertical-rl')); assert.ok(chapter.includes('<em>source structure</em>'));
  assert.ok(!chapter.includes('color:blue')); assert.ok(!other.includes('color:red')); assert.ok(!chapter.includes('<pre>'));
  assert.ok(chapter.includes(hash(html))); assert.ok(chapter.includes('ebook-source-href')); assert.ok(chapter.includes('OPS/Text/c1.xhtml'));
  assert.ok(file(result, 'index.html').includes('chapters/00002.html')); assert.deepEqual(result.issues, []);
});

test('offline contents retain nested source entry order and exact targets', async () => {
  const first = section(1, '<p id="first">Parent</p><p id="next">Child</p>', {
    anchors: [{ id: 'first', tag: 'p' }, { id: 'next', tag: 'p' }],
  });
  const raw = book([first]);
  raw.navigation = [
    { text: 'Parent', href: '#first', sourceHref: first.href, depth: 1 },
    { text: 'Child', href: '#next', sourceHref: first.href, depth: 2 },
    { text: 'Missing', href: '#missing', sourceHref: first.href, depth: 2 },
  ];
  const index = file(await buildEbookHtmlExport(raw, undefined, {}, config), 'index.html');
  assert.match(index, /<nav aria-label="Contents"><ol><li><a href="chapters\/00001\.html#first">Parent<\/a><ol><li><a href="chapters\/00001\.html#next">Child<\/a><\/li><li>Missing<\/li><\/ol><\/li><\/ol><\/nav>/u);
});

test('verified original raster pixels are copied and referenced with safe local filenames', async () => {
  const raw = await png(), asset = imageAsset(raw);
  const result = await buildEbookHtmlExport(book([section(1, '<body><p><img src="../Images/glyph.png" alt="original alt"/>text</p></body>')]), manifest([asset]), { [asset.originalPath]: raw }, config);
  const name = `assets/${hash(raw)}.png`;
  assert.deepEqual(result.files.find(item => item.name === name).bytes, raw);
  assert.ok(file(result, 'chapters/00001.html').includes(`src="../${name}"`)); assert.ok(file(result, 'chapters/00001.html').includes('alt="original alt"')); assert.deepEqual(result.issues, []);
});

test('SVG image members use a verified PNG while original source location remains in export evidence', async () => {
  const raw = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="2" height="3"/>'), raster = await png();
  const asset = imageAsset(raw, { source: '../Images/vector.svg', sourceMimeType: 'image/svg+xml', originalPath: 'vector.original.svg', pngPath: 'vector.png', pngSha256: hash(raster) });
  const result = await buildEbookHtmlExport(book([section(1, '<img src="../Images/vector.svg"/>')]), manifest([asset]), { 'vector.original.svg': raw, 'vector.png': raster }, config);
  assert.deepEqual(result.issues, []); assert.ok(file(result, 'chapters/00001.html').includes(`../assets/${hash(raster)}.png`));
  assert.equal(result.files.some(item => item.name.endsWith('.svg')), false);
});

test('inline SVG structure and local image dependencies remain present without replacing vectors with preformatted text', async () => {
  const raw = await png(), asset = imageAsset(Buffer.from('<svg/>'), { source: '../Images/glyph.png', sourceMimeType: 'image/svg+xml', originalPath: 'inline.original.svg', dependencies: [{ source: 'OPS/Images/glyph.png', sourceSha256: hash(raw), sourceMimeType: 'image/png', originalPath: 'dep.png' }] });
  const result = await buildEbookHtmlExport(book([section(1, '<svg xmlns="http://www.w3.org/2000/svg" width="20" height="30"><rect width="20" height="30" fill="red"/><image href="../Images/glyph.png" width="2" height="3"/></svg>')]), manifest([asset]), { 'dep.png': raw }, config);
  const chapter = file(result, 'chapters/00001.html');
  assert.ok(chapter.includes('<svg')); assert.ok(chapter.includes('<rect')); assert.ok(chapter.includes(`href="../assets/${hash(raw)}.png"`)); assert.deepEqual(result.issues, []);
});

test('EPUB chapter anchors and MOBI resolved targets are rewritten to independent chapter files', async () => {
  const first = section(1, '<a href="c2.xhtml#note">note</a><a href="#self">self</a><a href="kindle:pos:fid:0:off:2">kindle</a><p id="self">target</p>', { links: [{ href: 'kindle:pos:fid:0:off:2', text: 'kindle', target: { kind: 'internal', section: 2 } }] });
  const second = section(2, '<p id="note">note target</p>');
  const result = await buildEbookHtmlExport(book([first, second]), undefined, {}, config), chapter = file(result, 'chapters/00001.html');
  assert.ok(chapter.includes('href="00002.html#note"')); assert.ok(chapter.includes('href="00001.html#self"')); assert.ok(chapter.includes('href="00002.html"')); assert.deepEqual(result.issues, []);
});

test('verified Kindle aid targets become browser IDs and exact-case fragments rather than chapter-top links', async () => {
  const reference = 'kindle:pos:fid:0001:off:0002';
  const first = section(1, `<a href="${reference}">target</a>`, { links: [{ href: reference, text: 'target', target: { kind: 'internal', section: 2 } }] });
  const second = section(2, '<p aid="abc">different case</p><p aid="AbC">actual target</p>', { styledContent: [{ attributes: { aid: 'AbC' } }] });
  const raw = book([first, second]); raw.linkTargets = { [reference]: { href: second.href, attribute: 'aid', value: 'AbC' } };
  const result = await buildEbookHtmlExport(raw, undefined, {}, config), source = file(result, 'chapters/00001.html'), target = file(result, 'chapters/00002.html');
  const fragment = /href="00002.html#([^"]+)"/.exec(source)?.[1]; assert.ok(fragment);
  assert.ok(target.includes(`<p aid="AbC" id="${decodeURIComponent(fragment)}">actual target</p>`)); assert.ok(target.includes('<p aid="abc">different case</p>')); assert.deepEqual(result.issues, []);
});

test('Kindle aid links reuse an existing source ID with exact case even without styledContent metadata', async () => {
  const reference = 'kindle:pos:fid:0001:off:0002';
  const first = section(1, `<a href="${reference}">target</a>`, { links: [{ href: reference, text: 'target', target: { kind: 'internal', section: 2 } }] });
  const second = section(2, '<p aid="AbC" id="OriginalCase">actual target</p>');
  const raw = book([first, second]); raw.linkTargets = { [reference]: { href: second.href, attribute: 'aid', value: 'AbC' } };
  const result = await buildEbookHtmlExport(raw, undefined, {}, config);
  assert.ok(file(result, 'chapters/00001.html').includes('href="00002.html#OriginalCase"')); assert.ok(file(result, 'chapters/00002.html').includes('id="OriginalCase"')); assert.deepEqual(result.issues, []);
});

test('links to omitted source anchors retain provenance without a fabricated browser fragment', async () => {
  const first = section(1, '<a href="#ignored"><em>source link</em></a><script id="ignored">active()</script><p>retained body</p>', { links: [{ href: '#ignored', text: 'source link', target: { kind: 'internal', section: 1, position: { kind: 'omitted' } } }] });
  const result = await buildEbookHtmlExport(book([first]), undefined, {}, config), chapter = file(result, 'chapters/00001.html');
  assert.ok(!chapter.includes('href="00001.html#ignored"')); assert.ok(chapter.includes('data-ebook-source-href="#ignored"')); assert.ok(chapter.includes('<em>source link</em>')); assert.ok(!chapter.includes('<script'));
  assert.ok(result.issues.some(item => item.code === 'EBOOK_EXPORT_LINK_TARGET_OMITTED' && item.source === '#ignored'));
});

test('TIFF source images select their verified PNG artifact for browser display', async () => {
  const raw = await sharp({ create: { width: 2, height: 3, channels: 3, background: '#123456' } }).tiff().toBuffer(), raster = await png();
  const asset = imageAsset(raw, { source: '../Images/scan.tiff', sourceMimeType: 'image/tiff', originalPath: 'scan.original.tiff', pngPath: 'scan.png', pngSha256: hash(raster) });
  const result = await buildEbookHtmlExport(book([section(1, '<img src="../Images/scan.tiff"/>')]), manifest([asset]), { 'scan.original.tiff': raw, 'scan.png': raster }, config);
  assert.ok(file(result, 'chapters/00001.html').includes(`../assets/${hash(raster)}.png`)); assert.equal(result.files.some(item => item.name.endsWith('.tiff')), false); assert.deepEqual(result.issues, []);
});

test('deferred TIFF and standalone SVG image elements materialize bounded browser PNG fallbacks', async () => {
  const tiff = await sharp({ create: { width: 2, height: 3, channels: 3, background: '#123456' } }).tiff().toBuffer();
  const svg = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="4" height="5"><rect width="4" height="5" fill="red"/></svg>');
  const assets = [imageAsset(tiff, { source: '../Images/scan.tiff', originalPath: 'scan.tiff', sourceMimeType: 'image/tiff', normalizationDeferred: true }), imageAsset(svg, { source: 'kindle:flow:0002?mime=image/svg+xml', originalPath: 'vector.svg', sourceMimeType: 'image/svg+xml', normalizationDeferred: true })];
  const result = await buildEbookHtmlExport(book([section(1, '<img src="../Images/scan.tiff"/><img src="kindle:flow:0002?mime=image/svg+xml"/>')]), manifest(assets), { 'scan.tiff': tiff, 'vector.svg': svg }, config);
  assert.deepEqual(result.issues, []);
  const pngs = result.files.filter(item => item.name.endsWith('.png'));
  assert.equal(pngs.length, 2);
  const sizes = await Promise.all(pngs.map(async item => { const m = await sharp(item.bytes).metadata(); return `${m.width}x${m.height}`; }));
  assert.deepEqual(sizes.sort(), ['2x3', '4x5']);
  assert.equal(result.files.some(item => /\.(?:svg|tiff)$/.test(item.name)), false);
});

test('deferred inline SVG wrappers keep vector layout and original compressed Kindle raster dependencies', async () => {
  const raster = await sharp({ create: { width: 2, height: 3, channels: 3, background: '#123456' } }).jpeg().toBuffer(), reference = 'kindle:embed:0010?mime=image/jpeg';
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="50000" height="50000"><rect width="1" height="1"/><image href="${reference}" width="2" height="3"/></svg>`;
  const asset = imageAsset(Buffer.from(svg), { source: reference, sourceMimeType: 'image/svg+xml', originalPath: 'wrapper.svg', normalizationDeferred: true, dependencies: [{ source: reference, reference, sourceSha256: hash(raster), sourceMimeType: 'image/jpeg', originalPath: 'page.jpg', originalBytes: raster.length, sourceFrames: 1, firstFrameOnly: false }] });
  const result = await buildEbookHtmlExport(book([section(1, svg)]), manifest([asset]), { 'wrapper.svg': Buffer.from(svg), 'page.jpg': raster }, config);
  assert.deepEqual(result.issues, []);
  assert.ok(file(result, 'chapters/00001.html').includes('<svg'));
  assert.ok(file(result, 'chapters/00001.html').includes(`href="../assets/${hash(raster)}.jpg"`));
  assert.deepEqual(result.files.find(item => item.name.endsWith('.jpg')).bytes, raster);
  assert.equal(result.files.some(item => item.name.endsWith('.png')), false);
});

test('ebook image export records a fixed diagnostic for a decoder exception', async () => {
  const vector = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="4" height="5"/>');
  const source = '../Images/vector.svg';
  const asset = imageAsset(vector, {
    source, sourceMimeType: 'image/svg+xml', originalPath: 'vector.svg', normalizationDeferred: true,
  });
  const input = book([section(1, '<img src="../Images/vector.svg"/>')]);
  const error = 'Decoder internals\n</content>\n7: fake';
  let attempted = false;
  const result = await buildEbookHtmlExport(input, manifest([asset]), { 'vector.svg': vector }, config, {
    renderImage: async () => {
      attempted = true;
      throw new Error(error);
    },
  });
  assert.ok(attempted);
  assert.ok(result.issues.some(issue => issue.code === 'EBOOK_EXPORT_IMAGE_UNAVAILABLE'
    && issue.message === 'Embedded image could not be rendered for offline display.'));
  assert.ok(result.issues.every(issue => !issue.message.includes('Decoder internals')));
});

test('Kindle flow stylesheets resolve opaque embedded FONT and background image inventory keys', async () => {
  const font = Buffer.concat([Buffer.from([0, 1, 0, 0]), Buffer.alloc(20)]), background = await png();
  const sheet = 'kindle:flow:0001?mime=text/css', fontRef = 'kindle:embed:0001', imageRef = 'kindle:embed:0004?mime=image/png';
  const chapter = section(1, `<html><head><link rel="stylesheet" href="${sheet}"/></head><body>Body</body></html>`, { href: 'kindle:section:0', stylesheets: [{ href: sheet, source: `@font-face{font-family:book;src:url(${fontRef})}body{background:url(${imageRef})}`, unevaluated: [] }] });
  const asset = imageAsset(background, { href: sheet, source: imageRef, originalPath: 'background.png', normalizationDeferred: true });
  const result = await buildEbookHtmlExport(book([chapter]), manifest([asset], [{ href: fontRef, path: 'font.ttf', mimeType: 'font/ttf' }]), { 'font.ttf': font, 'background.png': background }, config);
  assert.deepEqual(result.issues, []);
  const html = file(result, 'chapters/00001.html');
  assert.ok(html.includes(`url("../assets/${hash(font)}.ttf")`)); assert.ok(html.includes(`url("../assets/${hash(background)}.png")`));
  assert.equal((html.match(/@font-face/g) ?? []).length, 1);
});

test('source resource URL boundary whitespace is removed before decoding without trimming encoded filename spaces', async () => {
  const raster = await png(), asset = imageAsset(raster, { source: '../Images/%20glyph.png%20' });
  const result = await buildEbookHtmlExport(book([section(1, '<img src=" \t../Images/%20glyph.png%20\r "/>')]), manifest([asset]), { [asset.originalPath]: raster }, config);
  assert.deepEqual(result.issues, []);
  assert.ok(file(result, 'chapters/00001.html').includes(`src="../assets/${hash(raster)}.png"`));
});

test('offline CSP and sanitization disable scripts, events, refresh, frames and network resources', async () => {
  const source = '<html><head><meta http-equiv="refresh" content="0;url=https://example.invalid"/><base href="https://example.invalid/"/></head><body onload="alert(1)"><script>alert(2)</script><iframe src="https://example.invalid/f"/><p>retained tail</p><img src="https://example.invalid/a.png" onerror="alert(3)"/><svg><image href="file:///private.png"/></svg></body></html>';
  const result = await buildEbookHtmlExport(book([section(1, source)]), undefined, {}, config), chapter = file(result, 'chapters/00001.html');
  assert.ok(!/<script|<iframe|<base|onload=|onerror=|http-equiv="refresh"/i.test(chapter)); assert.ok(chapter.includes('retained tail'));
  assert.ok(chapter.includes('Content-Security-Policy')); assert.ok(chapter.includes("script-src 'none'") || chapter.includes('script-src &#39;none&#39;'));
  assert.ok(!chapter.includes('src="https:')); assert.ok(!chapter.includes('href="file:'));
  assert.ok(result.issues.some(item => item.code === 'EBOOK_EXPORT_EXTERNAL_RESOURCE_DISABLED'));
});

test('source CSS font URLs resolve from stylesheet member base using the package resource inventory', async () => {
  const ttf = Buffer.concat([Buffer.from([0, 1, 0, 0]), Buffer.alloc(20)]);
  const first = section(1, '<p class="printed">font evidence</p>', { stylesheets: [{ href: '../Styles/book.css', source: '@font-face{font-family:book;src:url("../Fonts/book.ttf")} .printed{font-family:book}', unevaluated: [] }] });
  const result = await buildEbookHtmlExport(book([first]), manifest([], [{ href: 'OPS/Fonts/book.ttf', path: 'font.original.ttf', mimeType: 'font/ttf' }]), { 'font.original.ttf': ttf }, config);
  assert.ok(file(result, 'chapters/00001.html').includes(`url("../assets/${hash(ttf)}.ttf")`)); assert.deepEqual(result.files.find(item => item.name.endsWith('.ttf')).bytes, ttf); assert.deepEqual(result.issues, []);
});

test('linked CSS falls back to retained package resources and empty CSS is available', async () => {
  const first = section(1, '<html><head><link rel="stylesheet" href="../Styles/empty.css"/><link rel="stylesheet" href="../Styles/book.css"/></head><body><ruby>漢<rt>かん</rt></ruby></body></html>');
  const resources = [{ href: 'OPS/Styles/empty.css', path: 'empty.css', mimeType: 'text/css' }, { href: 'OPS/Styles/book.css', path: 'book.css', mimeType: 'text/css' }];
  const result = await buildEbookHtmlExport(book([first]), manifest([], resources), { 'empty.css': Buffer.alloc(0), 'book.css': Buffer.from('body{writing-mode:vertical-rl}') }, config);
  assert.deepEqual(result.issues, []); const chapter = file(result, 'chapters/00001.html');
  assert.ok(chapter.includes('data-ebook-source-href="../Styles/empty.css"')); assert.ok(chapter.includes('writing-mode:vertical-rl')); assert.ok(chapter.includes('<ruby>漢<rt>かん</rt></ruby>'));
});

test('source page-template references report their actual type and resolved package path', async () => {
  const result = await buildEbookHtmlExport(book([section(1, '<link rel="stylesheet" type="application/vnd.adobe-page-template+xml" href="page-template.xpgt"/><p>body</p>')]), manifest(), {}, config);
  assert.equal(result.issues.length, 1); assert.equal(result.issues[0].source, 'page-template.xpgt'); assert.equal(result.issues[0].code, 'EBOOK_EXPORT_STYLESHEET_TYPE_UNAVAILABLE');
  assert.ok(result.issues[0].message.includes('type=application/vnd.adobe-page-template+xml')); assert.ok(result.issues[0].message.includes('OPS/Text/page-template.xpgt'));
});

test('source HTTP hyperlinks remain inert user navigation while nested image loads are sanitized', async () => {
  const result = await buildEbookHtmlExport(book([section(1, '<a href="http://www.polity.co.uk" target="_blank"><em>publisher</em><img src="https://example.invalid/track.png" onerror="alert(1)"/></a>')]), manifest(), {}, config);
  const chapter = file(result, 'chapters/00001.html');
  assert.ok(chapter.includes('href="http://www.polity.co.uk"')); assert.ok(chapter.includes('noopener noreferrer')); assert.ok(chapter.includes('<em>publisher</em>')); assert.ok(!chapter.includes('src="https:')); assert.ok(!chapter.includes('onerror='));
  assert.equal(result.issues.some(item => item.code === 'EBOOK_EXPORT_LINK_UNRESOLVED'), false);
  assert.ok(JSON.parse(file(result, 'export-manifest.json')).limitations.some(item => item.includes('user-initiated navigation')));
});

test('unavailable package placeholders and external device fonts produce explicit export issues', async () => {
  const first = section(1, '<p>text</p>', { stylesheets: [{ href: '../Styles/book.css', source: '@font-face{src:url(res:///Data/FONT/device.ttf)} p{background:url(../Images/〓.png)}', unevaluated: [] }] });
  const result = await buildEbookHtmlExport(book([first]), manifest(), {}, config), chapter = file(result, 'chapters/00001.html');
  assert.ok(result.issues.some(item => item.source === 'res:///Data/FONT/device.ttf' && item.code === 'EBOOK_EXPORT_EXTERNAL_RESOURCE_DISABLED'));
  assert.ok(result.issues.some(item => item.source === '../Images/〓.png' && item.code === 'EBOOK_EXPORT_RESOURCE_UNAVAILABLE'));
  assert.ok(!chapter.includes('url(res:')); assert.ok(chapter.includes('url("")'));
  assert.equal(JSON.parse(file(result, 'export-manifest.json')).issues.length, 2);
});

test('archive inventory distinguishes an absent source page template from an unsupported retained type', async () => {
  const raw = book([section(1, '<link rel="stylesheet" type="application/vnd.adobe-page-template+xml" href="page-template.xpgt"/><p>Body</p>')]);
  const missing = await buildEbookHtmlExport(raw, { ...manifest(), packageEntries: ['OPS/Text/c1.xhtml'] }, {}, config);
  assert.equal(missing.issues[0].code, 'EBOOK_EXPORT_SOURCE_RESOURCE_MISSING');
  assert.match(missing.issues[0].message, /OPS\/Text\/page-template\.xpgt/);
  const present = await buildEbookHtmlExport(raw, { ...manifest(), packageEntries: ['OPS/Text/page-template.xpgt'] }, {}, config);
  assert.equal(present.issues[0].code, 'EBOOK_EXPORT_STYLESHEET_TYPE_UNAVAILABLE');
});

test('CSS documentation comments containing placeholder font/image URLs do not create missing-resource issues', async () => {
  const first = section(1, '<p>body</p>', { stylesheets: [{ href: '../Styles/template_r.css', source: 'body{writing-mode:vertical-rl}\n/* @font-face{src:url(../Fonts/〓)} p{background:url(../Images/〓.png)} */', unevaluated: [] }] });
  const result = await buildEbookHtmlExport(book([first]), manifest(), {}, config);
  assert.deepEqual(result.issues, []); assert.ok(file(result, 'chapters/00001.html').includes('writing-mode:vertical-rl'));
});

test('local CSS imports expand using their own dependency base, preserving media conditions', async () => {
  const font = Buffer.concat([Buffer.from('wOF2'), Buffer.alloc(20)]);
  const first = section(1, '<p>text</p>', { stylesheets: [{ href: '../Styles/book.css', source: '@import "nested/font.css" screen; p{writing-mode:vertical-rl}', unevaluated: [] }] });
  const resources = [{ href: 'OPS/Styles/nested/font.css', path: 'nested.css', mimeType: 'text/css' }, { href: 'OPS/Fonts/book.woff2', path: 'book.woff2', mimeType: 'font/woff2' }];
  const result = await buildEbookHtmlExport(book([first]), manifest([], resources), { 'nested.css': Buffer.from('@font-face{src:url(../../Fonts/book.woff2)}'), 'book.woff2': font }, config);
  const chapter = file(result, 'chapters/00001.html'); assert.ok(chapter.includes('@media screen{')); assert.ok(chapter.includes(`../assets/${hash(font)}.woff2`)); assert.ok(chapter.includes('writing-mode:vertical-rl')); assert.deepEqual(result.issues, []);
});

test('escaped CSS URL identifiers are sanitized while escaped generated text remains intact', async () => {
  const css = String.raw`p{background:u\72l(https://example.invalid/a.png)}p::before{content:"\"quoted\""}`;
  const result = await buildEbookHtmlExport(book([section(1, '<p>body</p>', { stylesheets: [{ href: 'OPS/Text/c1.xhtml#style-1', source: css, unevaluated: [] }] })]), manifest(), {}, config);
  const chapter = file(result, 'chapters/00001.html'); assert.ok(chapter.includes('background:url("")')); assert.ok(chapter.includes(String.raw`content:"\"quoted\""`)); assert.ok(result.issues.some(item => item.source === 'https://example.invalid/a.png'));
});

test('self-closing XHTML script tags do not consume subsequent chapter content during sanitization', async () => {
  const result = await buildEbookHtmlExport(book([section(1, '<html><body><script src="bad.js"/><p>source tail retained</p></body></html>')]), undefined, {}, config);
  assert.ok(file(result, 'chapters/00001.html').includes('<p>source tail retained</p>')); assert.ok(!file(result, 'chapters/00001.html').includes('<script'));
});

test('inline source styles remain at their source position even without redundant stylesheet metadata', async () => {
  const result = await buildEbookHtmlExport(book([section(1, '<html><head><style>p{writing-mode:vertical-rl;color:red}</style></head><body><p>body</p><style>p{color:blue}</style></body></html>')]), undefined, {}, config);
  const chapter = file(result, 'chapters/00001.html');
  assert.ok(chapter.indexOf('color:red') < chapter.indexOf('<p>body</p>')); assert.ok(chapter.indexOf('color:blue') > chapter.indexOf('<p>body</p>')); assert.ok(chapter.includes('writing-mode:vertical-rl')); assert.deepEqual(result.issues, []);
});

test('missing chapter source is explicitly diagnosed and never substituted with linear reading text', async () => {
  const raw = book([section(1, undefined)]); raw.texts.push({ text: 'linear text must not impersonate source structure' });
  const result = await buildEbookHtmlExport(raw, undefined, {}, config);
  assert.equal(result.issues[0].code, 'EBOOK_EXPORT_SOURCE_HTML_UNAVAILABLE'); assert.ok(!file(result, 'chapters/00001.html').includes(raw.texts[0].text));
});

test('export file and byte budgets are enforced before returning an oversized artifact set', async () => {
  await assert.rejects(buildEbookHtmlExport(book([section(1, '<p>body</p>')]), undefined, {}, { ...config, maxArtifactBytes: 8 }), { code: 'DOCUMENT_TOO_LARGE' });
  await assert.rejects(buildEbookHtmlExport(book([section(1, '<p>body</p>'), section(2, '<p>body</p>')]), undefined, {}, { ...config, maxArchiveEntries: 1 }), { code: 'DOCUMENT_TOO_LARGE' });
});
