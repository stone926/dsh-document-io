import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { resourceUri } from '../dist/resource-uri.js';
import { projectDocxBody } from '../dist/word-body.js';
import { wordAccounting } from '../dist/word-export.js';
import { WordPackage } from '../dist/word-package.js';
import { projectWordReading } from '../dist/word-projector.js';
import { addWordSourceAlerts } from '../dist/word-reading-view.js';
import { buildGraph, buildLimits, docx, R, W } from './word-docx-fixture.js';

const REQUEST = { alias: '分批.docx', format: 'docx', limits: { lineWidth: 120, maxOutputBytes: 1024 ** 2, maxTableRowBytes: 65536, grid: {} } };
const uri = route => resourceUri(REQUEST.alias, route);
const paragraph = text => `<x:p><x:r><x:t>${text}</x:t></x:r></x:p>`;

async function project(bytes, { config, request = REQUEST, append = () => {} } = {}) {
  const workDirectory = await mkdtemp(join(tmpdir(), 'word-body-fixture-'));
  const limits = buildLimits(config);
  try {
    const pkg = await WordPackage.open(bytes, limits);
    return await projectDocxBody(pkg, request, {
      workDirectory, sourceSha256: createHash('sha256').update(bytes).digest('hex'), limits, metafileRenderer: true,
      convertMath: () => assert.fail('Native formulas in a body batch must not call Python.'),
    }, append);
  } finally {
    await rm(workDirectory, { recursive: true, force: true });
  }
}

test('Word body batches retain ordinary text, rich objects and line-scoped facts in the original order', async () => {
  const filler = Array.from({ length: 4200 }, (_, index) => paragraph(`日本語 ${index.toString(36)}`)).join('');
  const fieldStart = '<x:p><x:r><x:fldChar x:fldCharType="begin"/><x:instrText> PAGE </x:instrText>'
    + '<x:fldChar x:fldCharType="separate"/><x:t>Page result</x:t></x:r></x:p>';
  const fieldEnd = '<x:p><x:r><x:fldChar x:fldCharType="end"/><x:t>After field</x:t></x:r></x:p>';
  const tail = '<x:p><x:pPr><x:outlineLvl x:val="1"/></x:pPr><x:r><x:t>Heading</x:t></x:r></x:p>'
    + '<x:p><x:r><x:rPr><x:vanish/></x:rPr><x:t>Hidden</x:t></x:r><x:del><x:r><x:delText>Deleted</x:delText></x:r></x:del>'
    + '<x:ins><x:r><x:t>Inserted</x:t></x:r></x:ins><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></x:p>'
    + '<x:tbl><x:tblGrid><x:gridCol x:w="5000"/></x:tblGrid><x:tr><x:tc>' + paragraph('Cell') + '</x:tc></x:tr></x:tbl>'
    + '<x:p><x:r><x:pict><v:shape><v:textbox><x:txbxContent>' + paragraph('Textbox')
    + '</x:txbxContent></v:textbox></v:shape></x:pict></x:r></x:p>';
  const bytes = docx(paragraph('[table literal]') + paragraph(' ') + filler + fieldStart + paragraph('Field continues')
    + fieldEnd + filler + tail + paragraph('Last &amp; final') + paragraph('\uE123'), {
    extra: { 'word/header.xml': `<x:hdr xmlns:x="${W}">${filler}</x:hdr>` },
    rels: [['h1', R + 'header', 'header.xml', false], ['h2', R + 'header', 'header.xml', false]],
  });
  const graph = await buildGraph(bytes);
  const expected = projectWordReading(graph, { ...REQUEST.limits, uri });
  addWordSourceAlerts(expected, graph, 'docx', 'reading.txt', uri);
  const lines = [], batches = [];
  const actual = await project(bytes, {
    request: { ...REQUEST, limits: { ...REQUEST.limits, maxOutputBytes: 100 } },
    append: batch => { batches.push(batch.length); lines.push(...batch); },
  });
  assert.ok(batches.length > 1);
  assert.equal(lines[0], '\\[table literal]');
  assert.deepEqual(lines, expected.lines);
  assert.equal(actual.totalLines, lines.length);
  assert.equal(actual.processedUnits, graph.objects.length);
  assert.equal(actual.totalUnits, graph.objects.length);
  assert.deepEqual(actual.semanticQuality, expected.semanticQuality);
  assert.deepEqual(actual.alerts, expected.alerts);
  assert.deepEqual(actual.references, expected.references);
  assert.deepEqual(actual.accounting, wordAccounting(graph, expected.coverage));
  assert.deepEqual(actual.blocks, expected.blocks.filter(block => block.heading || block.knownLoss || block.mapping?.startsWith('source-table-')));
});

test('Word body admits empty note containers and separators and preserves unresolved anchors', async () => {
  const bytes = docx(paragraph('正文') + '<x:p><x:r><x:footnoteReference x:id="99"/></x:r></x:p>', {
    extra: {
      'word/footnotes.xml': `<x:footnotes xmlns:x="${W}"><x:footnote x:id="-1" x:type="separator"><x:p><x:r><x:separator/></x:r></x:p></x:footnote></x:footnotes>`,
      'word/endnotes.xml': `<x:endnotes xmlns:x="${W}"><x:endnote x:id="0" x:type="continuationSeparator"><x:p><x:r><x:continuationSeparator/></x:r></x:p></x:endnote></x:endnotes>`,
      'word/comments.xml': `<x:comments xmlns:x="${W}"/>`,
    },
    rels: [
      ['f', R + 'footnotes', 'footnotes.xml', false], ['e', R + 'endnotes', 'endnotes.xml', false],
      ['c', R + 'comments', 'comments.xml', false],
    ],
  });
  const graph = await buildGraph(bytes);
  const expected = projectWordReading(graph, { ...REQUEST.limits, uri });
  const lines = [];
  const actual = await project(bytes, { append: batch => lines.push(...batch) });
  assert.deepEqual(lines, expected.lines);
  assert.equal(actual.processedUnits, graph.objects.length);
  assert.deepEqual(actual.references, expected.references);
  assert.deepEqual(actual.alerts, expected.alerts);
  assert.deepEqual(actual.accounting, wordAccounting(graph, expected.coverage));
});

test('Word body keeps a cross-batch revision link in source order with canonical label and ranges', async () => {
  const filler = Array.from({ length: 6500 }, (_, index) => paragraph(`Paragraph ${index}`)).join('');
  const structural = '<x:p><x:pPr><x:pPrChange x:id="1"><x:pPr/></x:pPrChange></x:pPr><x:r><x:t>Structural revision</x:t></x:r></x:p>';
  const insertion = '<x:p><x:ins x:id="2"><x:r><x:t>Inserted content</x:t></x:r></x:ins></x:p>';
  const bytes = docx(structural + filler + structural + insertion + filler + structural);
  const graph = await buildGraph(bytes);
  const expected = projectWordReading(graph, { ...REQUEST.limits, uri });
  const actual = await project(bytes);
  assert.deepEqual(actual.references, expected.references);
  assert.deepEqual(actual.alerts, expected.alerts);
  const review = actual.references[1];
  assert.equal(review.uri, uri('review/reading.txt'));
  assert.equal(review.label, 'Source revisions and hidden content');
  assert.equal(review.lines, undefined);
  assert.equal(actual.references.filter(reference => reference.label === 'Structural revision source' && reference.lines?.length).length, 3);
});

test('Word body leaves cross-story note resolution to the full graph and enforces source limits', async () => {
  const noteBytes = docx(paragraph('Body with related note'), {
    extra: { 'word/notes.xml': `<x:footnotes xmlns:x="${W}"><x:footnote x:id="1">${paragraph('Ordinary note content')}</x:footnote></x:footnotes>` },
    rels: [['note', R + 'footnotes', 'notes.xml', false]],
  });
  assert.equal(await project(noteBytes, { append: () => assert.fail('fallback must have no lines') }), undefined);
  const linkedSeparator = docx('<x:p><x:r><x:footnoteReference x:id="-1"/></x:r></x:p>', {
    extra: { 'word/notes.xml': `<x:footnotes xmlns:x="${W}"><x:footnote x:id="-1" x:type="separator"/></x:footnotes>` },
    rels: [['note', R + 'footnotes', 'notes.xml', false]],
  });
  assert.equal(await project(linkedSeparator), undefined);
  await assert.rejects(project(docx(paragraph('one') + paragraph('two')), { config: { maxWordObjects: 3 } }),
    { code: 'DOCUMENT_TOO_LARGE' });
  await assert.rejects(project(docx(paragraph('malformed') + '<bad:unexpected/>')), { code: 'DOCUMENT_CORRUPT' });
  const filler = Array.from({ length: 6500 }, (_, index) => paragraph(`Earlier source ${index}`)).join('');
  let staged = 0;
  await assert.rejects(project(docx(filler + paragraph('Late &#x0; malformed content')), {
    append: lines => { staged += lines.length; },
  }), { code: 'DOCUMENT_CORRUPT' });
  assert.ok(staged > 0, 'late malformed XML is detected after earlier lines have been staged');
});
