import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { PDFDocument, PDFName, PDFString } from '@cantoo/pdf-lib';
import { pageVisualIndex, annotationPlacements } from '../dist/pdf/pdf-native-annotation-anchors.js';
import { annotationReading, pdfFormReading } from '../dist/pdf/pdf-annotation-reading.js';
import { extractNativePdf } from '../dist/pdf/pdf-native-extraction.js';
import { validPdfVisual } from '../dist/pdf/pdf-structure.js';
import { hostHarness } from './host-document-fixture.js';
import { readQuery } from './query-test-support.js';

const rect = [10, 60, 50, 70];
const quad = [10, 70, 50, 70, 10, 60, 50, 60];
const markup = { type: 'Highlight', page: 2, rect, quadPoints: quad };
const page = { cropBox: [5, 95, 105, 15], rotation: 0, width: 100, height: 80 };
const chars = ['A', 'B'].map((text, i) => ({ text, bbox: [7 + i * 9, 26, 15 + i * 9, 34], fontSize: 10 }));
const anchors = (records, letters = chars, view = page) => {
  const placements = annotationPlacements({ annotations: records });
  const visual = pageVisualIndex(view, placements.get(2), letters, new Map([[0, 'α']]));
  assert.ok(validPdfVisual(visual, 2, records, records.some(item => item.type === 'Redact')));
  return visual.anchors ?? [];
};

test('only coherent, visible markup uses the projected glyphs on a cropped page', () => {
  const [anchor] = anchors([markup]);
  assert.deepEqual(anchor, { annotation: 0, box: [5, 25, 45, 35], excerpt: 'αB' });
  for (const overrides of [
    { hidden: true }, { quadPoints: undefined },
    { quadPoints: [10, 70, 50, 68, 10, 60, 50, 60] }, { quadPoints: [...quad, ...quad] },
    { quadPoints: [10, 70, 50, 70, 10, 60, 50, 70] }, { rect: [15, 60, 50, 70] },
  ]) assert.equal(anchors([{ ...markup, ...overrides }])[0].excerpt, undefined);
  for (const overrides of [
    { textRenderMode: 3 }, { textRenderMode: 7 }, { generated: true }, { unverifiedFontId: 4 },
    { unicodeMapError: true }, { rectangularClip: [20, 26, 41, 42] },
  ]) assert.equal(anchors([markup], [{ ...chars[0], ...overrides }, chars[1]])[0].excerpt, undefined);
  assert.equal(anchors([markup, { page: 2, type: 'Redact' }])[0].excerpt, undefined);
  const visual = { width: 100, height: 80, anchors: [anchor] };
  assert.equal(validPdfVisual(visual, 2, [markup], true), false);
  assert.equal(validPdfVisual({ ...visual, anchors: [anchor, anchor] }, 2, [markup], false), false);
  assert.equal(validPdfVisual(visual, 3, [markup], false), false);
  assert.deepEqual(anchors([markup], [], { ...page, rotation: 90, width: 80, height: 100 })[0].box, [45, 5, 55, 45]);
});

test('replies address unique visible parents without exposing source identities or changing literal text', () => {
  const items = [
    { type: 'Text', page: 2, id: '24 0 R', replyTo: '31 0 R', contents: 'See #2044468584' },
    { type: 'Underline', page: 2, id: '31 0 R', contents: 'Check', modified: 'D:20251203091234-04\'30\'' },
    { type: 'Text', page: 3, replyTo: '31 0 R', contents: 'Second' },
    { type: 'Text', page: 3, id: '42 0 R', replyTo: '44 0 R' },
    { type: 'Text', page: 3, id: '44 0 R', replyTo: '42 0 R' },
  ];
  const lines = annotationReading({ annotations: items }, 'comments', undefined, []).map(e => e.prefix + e.content);
  assert.deepEqual(lines.slice(0, 3), [
    '[page 2 · underline 1] 2025-12-03 09:12:34-04:30 · Check',
    '  [page 2 · reply to underline 1] See #2044468584',
    '[page 3 · reply to page 2 · underline 1] Second',
  ]);
  assert.doesNotMatch(lines.join(' '), /\d+ 0 R/);
  assert.ok(lines.slice(3).every(line => line.includes('parent unresolved')));
  assert.equal(pdfFormReading({ label: 'Priority', name: 'ctl1', value: 'high' }), 'Priority = high');
});

async function highlightedPdf() {
  const pdf = await PDFDocument.create(), c = pdf.context;
  pdf.addPage([300, 160]).drawText('Title', { x: 10, y: 90, size: 16 });
  for (const text of ['Apples', 'Bananas', 'Oranges']) {
    const p = pdf.addPage([300, 160]);
    p.drawText(text, { x: 20, y: 100, size: 16 });
    p.drawText('Details', { x: 20, y: 40, size: 16 });
    const note = c.register(c.obj({ Subtype: 'Underline', Rect: [18, 98, 101, 116],
      QuadPoints: [18, 116, 101, 116, 101, 98, 18, 98] }));
    const link = () => c.register(c.obj({ Subtype: 'Link', Rect: [18, 38, 71, 55],
      A: { S: 'URI', URI: PDFString.of('https://example.org') } }));
    p.node.set(PDFName.of('Annots'), c.obj([note, link(), link()]));
  }
  return pdf.save();
}

test('field-first, single-page, full-document and parallel extraction select identical excerpts', async t => {
  const h = await hostHarness(t), file_path = 'marks.pdf', path = join(h.directory, file_path);
  await writeFile(path, await highlightedPdf());
  const base = 'docio://marks.pdf/versions/1/';
  const first = await h.call('read', { query: readQuery(file_path, { find: { text: 'Oranges', field: 'comment' } }) });
  assert.match(first.content[0].text, /\[page 4 · underline · top left\] "Oranges"/);
  const comments = async () => (await h.call('read', { query: readQuery(base + 'comments.txt') })).value.lines;
  const before = await comments();
  const single = await h.call('read', { query: readQuery(base + 'pages/4/comments.txt') });
  assert.match(single.content[0].text, /\[underline · top left\] "Oranges"/);
  const links = await h.call('read', { query: readQuery(base + 'links.txt') });
  assert.match(links.content[0].text, /page 3 ×2\] Details → https:\/\/example\.org/);
  assert.equal(links.value.lines.length, 3);
  await h.call('read', { query: readQuery(file_path, { lines: '1-8' }) });
  assert.deepEqual(await comments(), before);
  const dir = await mkdtemp(join(tmpdir(), 'pdf-marks-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  await extractNativePdf(path, dir, { pdfPagesPerWorker: 1, pdfMaxWorkers: 2 });
  const { structure, pages } = JSON.parse(await readFile(join(dir, 'page-index.json'), 'utf8'));
  const projected = annotationReading(structure, 'comments', undefined, pages);
  assert.deepEqual(projected.map(e => e.content), ['"Apples"', '"Bananas"', '"Oranges"']);
});
