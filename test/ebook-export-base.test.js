import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { parse } from 'parse5';
import sharp from 'sharp';
import { buildEbookHtmlExport } from '../dist/ebook/ebook-export.js';

const config = { maxArtifactBytes: 4 << 20, maxXmlBytes: 1 << 20, maxArchiveEntries: 1000 };
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const raster = background => sharp({ create: { width: 2, height: 3, channels: 4, background } }).png().toBuffer();
function section(order, href, body, stylesheets = []) {
  return { id: `c${order}`, order, href, title: `Chapter ${order}`, blocks: [], anchors: [], links: [], formulas: [], stylesheets,
    sourceHtml: `<html><head>${stylesheets.map(sheet => `<link rel="stylesheet" href="${sheet.href}">`).join('')}</head><body>${body}</body></html>` };
}
function sheet(href, selector) { return { href, source: `${selector} { background-image: url(same.png) }`, unevaluated: [] }; }
function asset(bytes, source, href, section = 1, extension = 'png', dependencies) {
  return { key: `${section}:${href}:${source}`, section, href, source, sourceSha256: hash(bytes), sourceMimeType: extension === 'svg' ? 'image/svg+xml' : 'image/png',
    originalPath: `${hash(bytes)}.original.${extension}`, originalBytes: bytes.length, width: 2, height: 3, normalizationDeferred: true,
    ...(dependencies ? { dependencies } : {}) };
}
function dependency(bytes, source, reference = 'same.png') {
  return { source, reference, sourceSha256: hash(bytes), sourceMimeType: 'image/png', originalPath: `${hash(bytes)}.original.png`, originalBytes: bytes.length, sourceFrames: 1, firstFrameOnly: false };
}
async function exportBook(sections, assets, sourceBytes) {
  const artifacts = Object.fromEntries(sourceBytes.map(([record, bytes]) => [record.originalPath, bytes]));
  return buildEbookHtmlExport({ schema: 'ebook-document-v1', metadata: { title: 'Resource bases' }, sections, pictures: [], texts: [], tables: [] },
    { schema: 'ebook-images-v1', assets, resources: [], files: [], issues: [], bytes: 0 }, artifacts, config);
}
function chapter(result, order = 1) {
  return result.files.find(file => file.name === `chapters/${String(order).padStart(5, '0')}.html`).bytes.toString('utf8');
}
function imagePath(html, id) {
  const pending = [parse(html)];
  while (pending.length) {
    const node = pending.pop();
    if (node.tagName === 'img' && node.attrs.some(attr => attr.name === 'id' && attr.value === id)) return node.attrs.find(attr => attr.name === 'src')?.value;
    pending.push(...(node.childNodes ?? []));
  }
  assert.fail(`Missing image ${id}`);
}
function imageFile(result, path) { assert.ok(path, 'Image retains an exported resource'); return result.assetFiles.find(file => file.name === path.replace(/^\.\.\/assets\//, '')).bytes; }
function cssPaths(html) { return [...html.matchAll(/background-image:\s*url\("([^\"]+)"\)/g)].map(match => match[1]); }
const vector = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="2" height="3"><image href="same.png" width="2" height="3"/></svg>');

test('offline export keeps body and stylesheet images with the same relative name distinct', async () => {
  const red = await raster('red'), blue = await raster('blue');
  const chapterSource = section(1, 'OPS/Text/c1.xhtml', '<img id="body" src="same.png">', [sheet('../Styles/book.css', '.background')]);
  const body = asset(red, 'same.png', chapterSource.href), background = asset(blue, 'same.png', 'OPS/Styles/book.css');
  const result = await exportBook([chapterSource], [body, background], [[body, red], [background, blue]]), html = chapter(result);
  assert.deepEqual(imageFile(result, imagePath(html, 'body')), red);
  assert.deepEqual(cssPaths(html).map(path => hash(imageFile(result, path))), [hash(blue)]);
  assert.deepEqual(result.issues, []);
});

test('offline export resolves same-named images relative to each stylesheet in one chapter', async () => {
  const red = await raster('red'), blue = await raster('blue');
  const chapterSource = section(1, 'OPS/Text/c1.xhtml', '<p>Two backgrounds</p>', [sheet('../Styles/a/book.css', '.a'), sheet('../Styles/b/book.css', '.b')]);
  const first = asset(red, 'same.png', 'OPS/Styles/a/book.css'), second = asset(blue, 'same.png', 'OPS/Styles/b/book.css');
  const result = await exportBook([chapterSource], [first, second], [[first, red], [second, blue]]);
  assert.deepEqual(cssPaths(chapter(result)).map(path => hash(imageFile(result, path))), [hash(red), hash(blue)]);
  assert.deepEqual(result.issues, []);
});

test('a shared stylesheet keeps its resource base in every chapter after collection deduplicates it', async () => {
  const red = await raster('red'), blue = await raster('blue'), green = await raster('lime');
  const shared = sheet('../Styles/book.css', '.background');
  const first = section(1, 'OPS/Text/c1.xhtml', '<img id="body" src="same.png">', [shared]);
  const second = section(2, 'OPS/Other/c2.xhtml', '<img id="body" src="same.png">', [shared]);
  const firstBody = asset(red, 'same.png', first.href), secondBody = asset(green, 'same.png', second.href, 2), background = asset(blue, 'same.png', 'OPS/Styles/book.css');
  const result = await exportBook([first, second], [firstBody, secondBody, background], [[firstBody, red], [secondBody, green], [background, blue]]);
  for (const [order, expected] of [[1, red], [2, green]]) {
    const html = chapter(result, order);
    assert.deepEqual(imageFile(result, imagePath(html, 'body')), expected);
    assert.deepEqual(cssPaths(html).map(path => hash(imageFile(result, path))), [hash(blue)]);
  }
  assert.deepEqual(result.issues, []);
});

test('an external SVG dependency does not alias an unrelated image beside its referring chapter', async () => {
  const red = await raster('red'), blue = await raster('blue');
  const chapterSource = section(1, 'OPS/Text/c1.xhtml', '<img id="body" src="same.png"><img id="wrapper" src="../Images/wrapper.svg">');
  const body = asset(red, 'same.png', chapterSource.href), embedded = dependency(blue, 'OPS/Images/same.png');
  const wrapper = asset(vector, '../Images/wrapper.svg', chapterSource.href, 1, 'svg', [embedded]);
  const result = await exportBook([chapterSource], [body, wrapper], [[body, red], [wrapper, vector], [embedded, blue]]);
  assert.deepEqual(imageFile(result, imagePath(chapter(result), 'body')), red);
  const pixels = await sharp(imageFile(result, imagePath(chapter(result), 'wrapper'))).removeAlpha().raw().toBuffer();
  assert.deepEqual([...pixels.subarray(0, 3)], [0, 0, 255]);
  assert.deepEqual(result.issues, []);
});

test('identical SVG bytes with different relative dependencies produce distinct exported pixels', async () => {
  const red = await raster('red'), blue = await raster('blue');
  const chapterSource = section(1, 'OPS/Text/c1.xhtml', '<img id="first" src="../Images/wrapper.svg"><img id="second" src="../Other/wrapper.svg">');
  const firstDependency = dependency(red, 'OPS/Images/same.png'), secondDependency = dependency(blue, 'OPS/Other/same.png');
  const first = asset(vector, '../Images/wrapper.svg', chapterSource.href, 1, 'svg', [firstDependency]);
  const second = asset(vector, '../Other/wrapper.svg', chapterSource.href, 1, 'svg', [secondDependency]);
  const result = await exportBook([chapterSource], [first, second], [[first, vector], [firstDependency, red], [secondDependency, blue]]);
  for (const [id, expected] of [['first', [255, 0, 0]], ['second', [0, 0, 255]]]) {
    const pixels = await sharp(imageFile(result, imagePath(chapter(result), id))).removeAlpha().raw().toBuffer();
    assert.deepEqual([...pixels.subarray(0, 3)], expected);
  }
  assert.deepEqual(result.issues, []);
});

test('canonical package and SVG dependency filenames keep literal percent escapes distinct from spaces', async () => {
  const red = await raster('red'), blue = await raster('blue');
  const chapterSource = section(1, 'OPS/c.xhtml', '<img id="literal" src="a%2520b.png"><img id="space" src="a%20b.png">');
  const raw = { schema: 'ebook-document-v1', metadata: {}, sections: [chapterSource], pictures: [], texts: [], tables: [] };
  const resources = [[red, 'OPS/a%20b.png'], [blue, 'OPS/a b.png']].map(([bytes, href]) => ({ href, path: `${hash(bytes)}.original.png`, mimeType: 'image/png' }));
  const artifacts = Object.fromEntries(resources.map((resource, i) => [resource.path, [red, blue][i]]));
  const manifest = { schema: 'ebook-images-v1', assets: [], resources, files: [], issues: [], bytes: 0 };
  const packageResult = await buildEbookHtmlExport(raw, manifest, artifacts, config);
  assert.deepEqual(imageFile(packageResult, imagePath(chapter(packageResult), 'literal')), red);
  assert.deepEqual(imageFile(packageResult, imagePath(chapter(packageResult), 'space')), blue);
  const dependencies = [dependency(red, 'OPS/a%20b.png'), dependency(blue, 'OPS/a b.png')];
  const wrapper = asset(vector, 'wrapper.svg', chapterSource.href, 1, 'svg', dependencies);
  const dependencyResult = await exportBook([chapterSource], [wrapper], [[wrapper, vector], ...dependencies.map((value, i) => [value, [red, blue][i]])]);
  assert.deepEqual(imageFile(dependencyResult, imagePath(chapter(dependencyResult), 'literal')), red);
  assert.deepEqual(imageFile(dependencyResult, imagePath(chapter(dependencyResult), 'space')), blue);
  assert.deepEqual(packageResult.issues, []); assert.deepEqual(dependencyResult.issues, []);
});

test('SVG dependency names matching object prototype properties retain their pixels', async () => {
  const red = await raster('red'), svg = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="2" height="3"><image href="__proto__" width="2" height="3"/></svg>');
  const chapterSource = section(1, 'OPS/c.xhtml', '<img id="wrapper" src="wrapper.svg">'), embedded = dependency(red, 'OPS/__proto__', '__proto__');
  const wrapper = asset(svg, 'wrapper.svg', chapterSource.href, 1, 'svg', [embedded]);
  const result = await exportBook([chapterSource], [wrapper], [[wrapper, svg], [embedded, red]]);
  const pixels = await sharp(imageFile(result, imagePath(chapter(result), 'wrapper'))).removeAlpha().raw().toBuffer();
  assert.deepEqual([...pixels.subarray(0, 3)], [255, 0, 0]); assert.deepEqual(result.issues, []);
});
