import assert from 'node:assert/strict';
import test from 'node:test';
import { readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { hostHarness } from './host-document-fixture.js';
import { PdfFigureValidation } from '../dist/pdf/pdf-native-figure-validation.js';
import { positionedFigureRows } from '../dist/pdf/pdf-native-figure-labels.js';
import { projectPdfLineText } from '../dist/pdf/pdf-native-line-text.js';
import { pdfProjectionPolicy } from '../dist/pdf/pdf-native-policy.js';
import { PDFDocument, StandardFonts, rgb } from '@cantoo/pdf-lib';
import sharp from 'sharp';
import { readQuery } from './query-test-support.js';

async function compositePdf({ bar = true, second = true } = {}) {
  const illustration = await PDFDocument.create();
  const source = illustration.addPage([400, 160]);
  const font = await illustration.embedFont(StandardFonts.Helvetica);
  const image = await illustration.embedPng(await sharp({ create: {
    width: 140, height: 88, channels: 3, background: '#b5d4ef',
  } }).png().toBuffer());
  for (const x of second ? [22, 238] : [22]) source.drawImage(image, { x, y: 50, width: 128, height: 71 });
  const draw = (str, x, y) => source.drawText(str, { x, y, size: 8, font });
  draw('Right panel', 264, 134);
  draw('Left panel', 50, 134);
  const base = 25;
  const edge = 150 + font.widthOfTextAtSize('x =', 8) + 1;
  draw('x =', 150, base);
  draw('1', edge + .5, base + 5.4);
  if (bar) source.drawRectangle({ color: rgb(0, 0, 0), x: edge, y: base + 1.7, width: 5.4, height: .48 });
  draw('3', edge + .5, base - 5.7);
  draw('T', edge + 6, base);
  const pdf = await PDFDocument.create();
  const page = pdf.addPage([520, 440]);
  const [picture] = await pdf.embedPdf(await illustration.save());
  page.drawText('Main heading', { x: 60, y: 384, size: 15 });
  page.drawPage(picture, { x: 60, y: 184 });
  page.drawText('Figure 7. Caption outside the illustration.', { x: 60, y: 163, size: 11 });
  page.drawText('Body after figure.', { x: 60, y: 121, size: 11 });
  return pdf.save();
}

test('composite PDF labels use the containing form, preserve captions and publish searchable fraction evidence', async t => {
  const host = await hostHarness(t);
  for (const [file_path, config] of [['figure.pdf', {}], ['no-line.pdf', { bar: false }], ['one-image.pdf', { second: false }]]) {
    await writeFile(join(host.directory, file_path), await compositePdf(config));
    const page = await host.call('read', { query: readQuery(file_path, { pages: '1' }) });
    assert.equal(page.isError, false, JSON.stringify(page.error));
    const text = page.content[0].text;
    if (!Object.keys(config).length) {
      assert.match(text, /Main heading\n3: \[figure labels · pages\/1\]\n4: Left panel\n5: Right panel/);
      assert.match(text, /6: x = \(1\/3\) T\n7: \[end figure labels\]\n8: Figure 7\. Caption outside the illustration\.\n9: Body after figure\./);
      const exported = await host.call('export', { query: readQuery(file_path), format: 'text' });
      assert.equal(exported.isError, false, JSON.stringify(exported.error));
      const body = await readFile(exported.value.file.path, 'utf8');
      assert.ok(body.includes('[figure labels · page image omitted]'));
      assert.ok(body.includes('Caption outside the illustration.'));
      const hit = await host.call('read', { query: readQuery(file_path, { pages: '1', find: { text: '(1/3) T' } }) });
      assert.match(hit.content[0].text, /6: x = \(1\/3\) T/);
      const map = await host.call('read', {
        query: readQuery('docio://figure.pdf/versions/1/meta/pages/1/source-map.json', { lines: '10-10' }),
      });
      assert.match(map.content[0].text, /"fractionBar":\[/);
      assert.match(map.content[0].text, /"spans":\[\[3,0,3\],\[4,0,1\],\[5,0,1\],\[6,0,1\]\]/);
    } else {
      assert.doesNotMatch(text, /\(1\/3\)/);
      if (config.second === false) assert.doesNotMatch(text, /figure labels/);
      assert.match(text, /Figure 7\. Caption outside the illustration\./);
    }
  }
  const literal = '[figure labels · pages/3]';
  const [escaped] = projectPdfLineText(literal, pdfProjectionPolicy({}), false);
  assert.equal(escaped.value, '\\' + literal);
  assert.ok(escaped.rules.includes('reserved-figure-marker'));
});

const glyph = (text, x, baseline, size = 8) => ({
  text, fontSize: size, horizontalBaseline: 500 - baseline, generated: false, unicodeMapError: false,
  bbox: [x, baseline - size * .65, x + size * .45, baseline],
});
const space = { text: ' ', generated: true, fontSize: 0, bbox: null };
function row(...glyphs) { return { glyphs, text: glyphs.map(g => g.text).join('') }; }

test('positioned labels pair interleaved scripts once and reconstruct all source spans', () => {
  const lines = [
    row(glyph('z', 75, 50), space, glyph('z', 20, 50), space, glyph('r', 79, 52, 6), space, glyph('0', 24, 52, 6)),
    row(glyph('A', 20, 10)),
  ];
  const result = positionedFigureRows([1, 2], i => lines[i - 1], []);
  assert.deepEqual(result.map(r => r.text), ['A', 'z0   zr']);
  const raw = lines.map(x => x.text);
  const proof = new PdfFigureValidation(raw, [1, 3]);
  const mappings = result.map(r => ({ sourceLine: r.labels[0].spans[0][0], figureLabels: r.labels, bbox: r.bbox,
    bboxScope: 'source-figure-labels', transformationScope: 'source-line-before-wrap' }));
  for (const [i, mapping] of mappings.entries()) assert.equal(proof.row(mapping, false).text, result[i].text);
  assert.deepEqual(proof.finish(), [1, 2]);
  const truncated = new PdfFigureValidation(raw, [1, 3]);
  truncated.row(mappings[1], false);
  assert.throws(() => truncated.finish(), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  for (const mutate of [
    labels => labels.pop(),
    labels => { labels[1].spans[1] = labels[0].spans[1]; },
    labels => { labels[0].bbox[0] -= 40; },
    labels => { labels[0].spans[0][2] = 500; },
  ]) {
    const bad = structuredClone(mappings);
    mutate(bad[1].figureLabels);
    const validation = new PdfFigureValidation(raw, [1, 3]);
    assert.throws(() => {
      for (const mapping of bad) validation.row(mapping, false);
      validation.finish();
    }, { code: 'DOCUMENT_WORKER_PROTOCOL' });
  }
  assert.equal(positionedFigureRows([1, 3], i => lines[i - 1], []), undefined);
  assert.equal(positionedFigureRows([1, 2], n => n === 1 ? lines[0] : row(glyph('א', 8, 10)), []), undefined);
  assert.equal(positionedFigureRows([1, 2], n => lines[n - 1], Array(200000).fill([10, 11, 18, 11.6])), undefined);
  lines[0].glyphs[0].unicodeMapError = true;
  assert.equal(positionedFigureRows([1, 2], i => lines[i - 1], []), undefined);
});

test('fraction bars require a unique centered pair, a baseline partner and a visible thin rule', () => {
  const raw = [
    row(glyph('A', 10, 30)), row(glyph('x', 40, 60), space, glyph('=', 46, 60)),
    row(glyph('1', 52, 54)), row(glyph('2', 52, 66)), row(glyph('T', 57, 60)),
  ];
  const good = [51.1, 57.6, 56.5, 58.1];
  const project = (lines, rules) => positionedFigureRows(lines.map((_, i) => i + 1), n => lines[n - 1], rules);
  assert.equal(project(raw, [good])[1].text, 'x = (1/2) T');
  for (const bars of [[], [good, good], [[51.1, 57.6, 56.5, 59.8]], [[51.1, 40, 56.5, 40.4]], [[50, 57.6, 64, 58.1]]]) {
    assert.equal(project(raw, bars), undefined);
  }
  assert.equal(project(raw.slice(0, 4), [good]), undefined);
  assert.equal(project([...raw, row(glyph('1', 52, 54))], [good]), undefined);
});
