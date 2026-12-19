import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import test from 'node:test';
import sharp from 'sharp';
import { DEFAULT_CONFIG } from '../dist/config.js';
import { tableImageResolver, regionPixels, cropSlide } from '../dist/pptx/pptx-region.js';
import { parseResourceUri, displayRoute } from '../dist/resource-uri.js';

const bounds = [19, 7, 81, 43];
const bbox = { l: 19, t: 7, r: 81, b: 43, coord_origin: 'TOPLEFT' };
const table = { sourceObject: 'ppt/slides/key.xml#shape-51/table', geometryTrusted: true,
  prov: [{ page_no: 3, bbox }], overlappingTables: [{ ordinal: 2 }] };
const shape = { id: 51, kind: 'graphicFrame', viewport: 'inside', bounds };
const page = { page_no: 3, sourcePart: 'ppt/slides/key.xml', inventory: { shapes: [shape] },
  size: { width: 100, height: 50 } };
const imageFor = (shapes = [shape]) => tableImageResolver({ 3: { ...page, inventory: { shapes } } });
const recipe = imageFor()(table, 3);
const frame = recipe.slideRegion;

test('table text and its slide crop share one address with separate tool bindings', () => {
  const target = 'slides/3/tables/1';
  const uri = 'docio://a.pptx/versions/2/' + target;
  assert.equal(parseResourceUri(uri).route, target + '/reading.txt');
  assert.equal(parseResourceUri(uri, { preferImage: true }).route, target + '/image.png');
  assert.equal(displayRoute(target + '/image.png', 'read_image'), target);
  assert.equal(recipe.evidenceKind, 'page-crop');
  assert.deepEqual(frame, { page: 3, width: 100, height: 50, bounds, sourceObject: table.sourceObject, overlay: true });
});

test('only an unambiguous, visible instance with aligned native table geometry can be cropped', () => {
  for (const candidates of [[], [shape, shape], [{ ...shape, id: 1 }], [{ ...shape, hidden: true }],
    [{ ...shape, kind: 'sp' }], [{ ...shape, viewport: 'partial' }], [{ ...shape, bounds: [18, 7, 81, 43] }]]) {
    assert.equal(imageFor(candidates)(table, 3), undefined);
  }
  const resolve = imageFor();
  assert.equal(resolve(table, 2), undefined);
  for (const change of [{ geometryTrusted: false }, { prov: [...table.prov, ...table.prov] },
    { prov: [{ page_no: 2, bbox }] }, { sourceObject: 'ppt/slides/key.xml#shape-51/chart' },
    { prov: [{ page_no: 3, bbox: { ...bbox, coord_origin: 'BOTTOMLEFT' } }] }]) {
    assert.equal(resolve({ ...table, ...change }, 3), undefined);
  }
});

test('binary table groups require both a verified group frame and a reconstructed grid', () => {
  const source = 'PowerPoint Document#slide-17';
  const group = { ...shape, kind: 'tableGroup' };
  const candidate = { ...table, sourceObject: source + '#shape-51/table' };
  const resolver = tableImageResolver({ 3: { ...page, sourcePart: source, inventory: { shapes: [group] } } });
  assert.equal(resolver(candidate, 3), undefined);
  assert.deepEqual(resolver({ ...candidate, reconstruction: { method: 'shape-grid' } }, 3).slideRegion.bounds, bounds);
});

test('slide crops round outwards in actual raster coordinates and retain the parent fingerprint', async () => {
  const pixels = { left: 9, top: 3, width: 32, height: 19 };
  assert.deepEqual(regionPixels(frame, 50, 25), pixels);
  assert.deepEqual(regionPixels(frame, 101, 51), { left: 19, top: 7, width: 63, height: 37 });
  assert.equal(regionPixels(frame, 50, 50), undefined);
  assert.equal(regionPixels({ ...frame, bounds: [-1, 0, 20, 5] }, 50, 25), undefined);
  const image = await sharp({ create: { width: 50, height: 25, channels: 3, background: '#123' } }).png().toBuffer();
  const parent = { page: 3, pageCount: 5, width: 50, height: 25, dpi: 144, image,
    mapping: 'source-order-and-render-count-verified', pageKind: 'slide' };
  const crop = await cropSlide(parent, frame, DEFAULT_CONFIG);
  assert.deepEqual(crop.slideRegion, { ...pixels, parent: { width: 50, height: 25,
    sha256: createHash('sha256').update(image).digest('hex') }, sourceObject: table.sourceObject, overlay: true });
  assert.equal(crop.dpi, parent.dpi);
  assert.equal((await sharp(crop.image).metadata()).height, pixels.height);
  for (const change of [{ mapping: undefined }, { page: 1 }, { pageKind: 'printed-page' }, { width: 51 }]) {
    await assert.rejects(cropSlide({ ...parent, ...change }, frame, DEFAULT_CONFIG), { code: 'PAGE_MAPPING_UNAVAILABLE' });
  }
  await assert.rejects(cropSlide(parent, frame, { ...DEFAULT_CONFIG, maxImageBytes: 1 }), { code: 'DOCUMENT_TOO_LARGE' });
  await assert.rejects(cropSlide(parent, frame, DEFAULT_CONFIG, AbortSignal.abort()));
});
