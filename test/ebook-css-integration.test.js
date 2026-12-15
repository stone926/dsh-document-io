import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { zipSync, strToU8 } from 'fflate';
import sharp from 'sharp';
import { DEFAULTS } from '../dist/document-service.js';
import { validateResult } from '../dist/validate-result.js';
import { readEbook } from '../dist/ebook/ebook-reader.js';
import { buildEbookHtmlExport } from '../dist/ebook/ebook-export.js';

const config = { ...DEFAULTS, maxArtifactBytes: 4 << 20, maxXmlBytes: 1 << 20, maxImageBytes: 1 << 20, maxImagePixels: 100_000, parseTimeoutMs: 30_000 };
function epub({ cssHref, cssPath, imageName, image, imageMime }) {
  const imageHref = cssHref.replace(/book\.css$/, imageName), imagePath = cssPath.replace(/book\.css$/, imageName);
  return Buffer.from(zipSync({
    mimetype: [strToU8('application/epub+zip'), { level: 0 }],
    'META-INF/container.xml': strToU8('<container><rootfiles><rootfile full-path="OPS/book.opf" media-type="application/oebps-package+xml"/></rootfiles></container>'),
    'OPS/book.opf': strToU8(`<package version="3.0"><metadata><title>CSS resource bases</title></metadata><manifest><item id="chapter" href="chapter.xhtml" media-type="application/xhtml+xml"/><item id="style" href="${cssHref}" media-type="text/css"/><item id="background" href="${imageHref}" media-type="${imageMime}"/></manifest><spine><itemref idref="chapter"/></spine></package>`),
    'OPS/chapter.xhtml': strToU8(`<html><head><link rel="stylesheet" href="${cssHref}"/></head><body><p>Background image from CSS only.</p></body></html>`),
    [`OPS/${cssPath}`]: strToU8(`body { background-image: url(${imageName}) }`),
    [`OPS/${imagePath}`]: image,
  }));
}
async function exportedBackground(t, bytes) {
  const directory = await mkdtemp(join(tmpdir(), 'ebook-css-integration-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const source = join(directory, 'book.epub');
  await writeFile(source, bytes);
  const parsed = await readEbook(source, directory, 'epub', config);
  const { document } = validateResult('parse', parsed, Object.fromEntries(await Promise.all(
    Object.entries(parsed.artifacts).map(async ([key, name]) => [key === 'document' ? 'document.json' : name, await readFile(join(directory, name))]),
  )), config, 'epub');
  const manifest = JSON.parse(await readFile(join(directory, 'ebook-images.json'), 'utf8'));
  const artifacts = Object.fromEntries(await Promise.all(manifest.files.map(async file => [file.path, await readFile(join(directory, file.path))])));
  const result = await buildEbookHtmlExport(document, manifest, artifacts, config);
  const html = result.files.find(file => file.name === 'chapters/00001.html').bytes.toString('utf8');
  const path = /background-image:\s*url\("([^\"]*)"\)/.exec(html)?.[1];
  assert.ok(path, `CSS background has an exported resource; extraction=${JSON.stringify(manifest.issues)}, export=${JSON.stringify(result.issues)}`);
  const background = result.assetFiles.find(file => file.name === path.replace(/^\.\.\/assets\//, ''));
  assert.ok(background, 'CSS URL resolves to a file in the offline export');
  assert.deepEqual(manifest.issues, []);
  assert.deepEqual(result.issues, []);
  return background.bytes;
}

test('EPUB stylesheet URLs with percent-encoded directories retain their background image pixels', async t => {
  const image = await sharp({ create: { width: 2, height: 3, channels: 4, background: '#2471ab' } }).png().toBuffer();
  const exported = await exportedBackground(t, epub({ cssHref: 'Styles%20Dir/book.css', cssPath: 'Styles Dir/book.css', imageName: 'background.png', image, imageMime: 'image/png' }));
  assert.deepEqual(exported, image);
});

test('a deferred SVG referenced only by EPUB CSS remains a visible offline background', async t => {
  const image = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="2" height="3"><rect width="2" height="3" fill="#2471ab"/></svg>');
  const exported = await exportedBackground(t, epub({ cssHref: 'Styles/book.css', cssPath: 'Styles/book.css', imageName: 'background.svg', image, imageMime: 'image/svg+xml' }));
  const { data, info } = await sharp(exported).removeAlpha().raw().toBuffer({ resolveWithObject: true });
  assert.equal(info.width, 2); assert.equal(info.height, 3);
  assert.deepEqual([...data], Array.from({ length: 6 }, () => [0x24, 0x71, 0xab]).flat());
});
