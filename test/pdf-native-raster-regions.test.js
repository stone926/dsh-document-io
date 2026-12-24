import { validatePdfText } from '../dist/pdf/validate-pdf-result.js';
import { DEFAULT_CONFIG } from '../dist/config.js';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { heuristicTwoColumnOrder } from '../dist/pdf/pdf-native-flow-order.js';
import { PDFDocument, PDFName, StandardFonts } from '@cantoo/pdf-lib';
import { withRecoveryMode } from '../dist/recovery-policy.js';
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
  assert.match(view[1], /1 above, 1 beside text\. read_image\(pages="1"\)\]/);
  assert.ok(view[1].length <= 64);
  assert.equal(sourceMap.lines[1].reason, 'masked-raster-regions');
  assert.match(raw.text, /left\s*right/);
  assert.match(view.slice(2).join('\n'), /left\s*right/);
  const heur = join(dir, 'heuristic');
  await withRecoveryMode('heuristic', () => extractNativePdf(source, heur, { maxLineChars: 64 }, 1));
  assert.match(await readFile(join(heur, 'reading.txt'), 'utf8'), /left \[graphic\] right/);
  assert.equal(raw.diagnostics.semanticQuality, 'not-verified');
});

test('PDF unlabeled two-column heuristic order separates top title and corner page number only in heuristic mode', async t => {
  const dir = await mkdtemp(join(tmpdir(), 'docio-pdf-twocol-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const source = join(dir, 'twocol.pdf');
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const page = doc.addPage([800, 600]);
  // Emit left column, then top title, then corner page number, then right column in native stream order
  for (let i = 0; i < 4; i++) {
    page.drawText(`Left column row ${i + 1}`, { x: 40, y: 450 - i * 30, size: 16, font });
  }
  page.drawText('Main Slide Title', { x: 60, y: 550, size: 28, font });
  page.drawText('4', { x: 760, y: 20, size: 12, font });
  for (let i = 0; i < 4; i++) {
    page.drawText(`Right column row ${i + 1}`, { x: 440, y: 450 - i * 30, size: 16, font });
  }
  await writeFile(source, await doc.save({ useObjectStreams: false }));

  const strictDir = join(dir, 'strict');
  const strictMeta = await extractNativePdf(source, strictDir, {}, 1);
  const strictText = await readFile(join(strictDir, 'reading.txt'), 'utf8');
  assert.ok(strictText.indexOf('Left column row 1') < strictText.indexOf('Main Slide Title'));
  assert.doesNotMatch(strictText, /\[page-margin\]/);
  const readArtifacts = async d => Object.fromEntries(await Promise.all(
    ['reading.txt', 'manifest.json', 'page-index.json', 'raw.json', 'source-map.json', 'diagnostics.json'].map(
      async name => [name, await readFile(join(d, name))],
    ),
  ));
  validatePdfText('pdf_text_page', strictMeta, await readArtifacts(strictDir), DEFAULT_CONFIG, 1);

  const heurDir = join(dir, 'heuristic');
  const heurMeta = await withRecoveryMode('heuristic', () => extractNativePdf(source, heurDir, {}, 1));
  const heurText = await readFile(join(heurDir, 'reading.txt'), 'utf8');
  assert.ok(heurText.indexOf('Main Slide Title') < heurText.indexOf('Left column row 1'));
  assert.ok(heurText.indexOf('Left column row 4') < heurText.indexOf('Right column row 1'));
  assert.match(heurText, /\[page-margin\]\n4\n/);
  validatePdfText('pdf_text_page', heurMeta, await readArtifacts(heurDir), { ...DEFAULT_CONFIG, recoveryMode: 'heuristic' }, 1);
});

test('heuristic PDF gutters reject ambiguous columns, cross-column text and uncertain geometry', () => {
  const rows = (columns = [40, 340]) => [120, 150, 180, 210].flatMap((top, i) => columns.map((x, j) => ({
    sourceLine: columns.length * i + j + 1, bbox: [x, top, x + 120, top + 16],
    fontSize: 16, baseline: { low: top + 15, high: top + 15 },
  })));
  const order = lines => heuristicTwoColumnOrder(lines, lines, 600, 800);
  assert.deepEqual(order(rows()).ordered.map(line => line.sourceLine), [1, 3, 5, 7, 2, 4, 6, 8]);
  assert.equal(order(rows([20, 220, 420])), undefined);
  assert.equal(order(rows([40, 165])), undefined);
  for (const mutate of [
    row => { row.incompleteGeometry = true; },
    row => { row.bbox[2] = 420; },
    row => { row.bbox[3] = 200; },
    row => { delete row.baseline; },
    row => { row.baseline.high += 4; },
  ]) {
    const lines = rows();
    mutate(lines[2]);
    assert.equal(order(lines), undefined, String(mutate));
  }
});
