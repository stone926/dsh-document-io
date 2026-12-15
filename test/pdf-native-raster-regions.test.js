import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { PDFDocument, PDFName, StandardFonts } from '@cantoo/pdf-lib';
import { extractNativePdf } from '../dist/pdf/pdf-native-extraction.js';
import { rasterAlphaBounds } from '../dist/pdf/pdfium-engine-clip.js';

test('a transformed soft mask is bounded only when it fits its convex clip', () => {
  const placement = { matrix: [20, 0, 0, 20, 10, 10], clip: [0, 0, 50, 50],
    paths: [[[10, 10], [31, 11], [31, 31], [10, 30]]], crop: [0, 50, 50, 0], rotation: 0 };
  assert.deepEqual(rasterAlphaBounds([0.25, 0.25, 0.75, 0.75], placement), [15, 25, 25, 35]);
  assert.equal(rasterAlphaBounds([0, 0, 1, 1], placement), undefined);
});

test('verified soft-mask regions appear in page evidence and link to the image while preserving native text', async t => {
  const dir = await mkdtemp(join(tmpdir(), 'docio-pdf-raster-regions-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const source = join(dir, 'source.pdf');
  const document = await PDFDocument.create();
  const font = await document.embedFont(StandardFonts.Helvetica);
  const page = document.addPage([600, 800]), { context } = document;
  const image = { Type: 'XObject', Subtype: 'Image', Width: 4, Height: 4, BitsPerComponent: 8, ColorSpace: 'DeviceGray' };
  const mask = context.register(context.flateStream(Buffer.from('0000000000ffff0000ffff0000000000', 'hex'), image));
  const graphic = context.register(context.flateStream(Buffer.alloc(16), { ...image, SMask: mask }));
  const logo = context.register(context.flateStream(Buffer.alloc(16, 90), image));
  page.node.set(PDFName.of('Resources'), context.obj({ Font: { F1: font.ref }, XObject: { Mark: graphic, Logo: logo } }));
  page.node.set(PDFName.of('Contents'), context.register(context.flateStream([
    'q 80 0 0 40 75 735 cm /Mark Do Q',
    '/Artifact BMC q 80 0 0 40 175 735 cm /Mark Do Q EMC',
    'q 70 0 0 20 290 750 cm /Logo Do Q',
    'q 26 0 0 26 102 638 cm /Mark Do Q',
    'BT /F1 18 Tf 80 645 Td (left) Tj 43 0 Td (right) Tj ET',
    'BT /F1 18 Tf 80 615 Td (second row) Tj ET',
    'BT /F1 18 Tf 80 585 Td (third row) Tj ET',
  ].join('\n'))));
  await writeFile(source, await document.save({ useObjectStreams: false }));
  await extractNativePdf(source, dir, { maxLineChars: 64 }, 1);
  const view = (await readFile(join(dir, 'reading.txt'), 'utf8')).split('\n');
  const raw = JSON.parse(await readFile(join(dir, 'raw.json'), 'utf8')).pages[0];
  const sourceMap = JSON.parse(await readFile(join(dir, 'source-map.json'), 'utf8'));
  assert.deepEqual(raw.rasterRegions.map(({ placement, sourceLine, bbox }) => [placement, sourceLine ?? null, bbox]), [
    ['above-text', null, [95, 35, 135, 55]], ['next-to-text', 1, [108.5, 142.5, 121.5, 155.5]],
  ]);
  assert.match(view[1], /1 above, 1 beside text.*pages\/1\/image\.png\]/);
  assert.ok(view[1].length <= 64);
  assert.equal(sourceMap.lines[1].reason, 'masked-raster-regions');
  assert.match(raw.text, /left\s*right/);
  assert.match(view.slice(2).join('\n'), /left\s*right/);
  assert.equal(raw.diagnostics.semanticQuality, 'not-verified');
});
