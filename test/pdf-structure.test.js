import assert from 'node:assert/strict';
import test from 'node:test';
import { pdfWithStructure } from './pdf-structure-fixture.js';
import { openPdfDeclarationSource } from '../dist/pdf/pdf-native-declaration-source.js';
import { compactPdfGlyphRuns } from '../dist/pdf/pdf-native-glyph-readings.js';
import { pdfParallelism } from '../dist/pdf/pdf-native-extraction.js';
import { attachmentText } from '../dist/pdf/pdf-native-text-attachment.js';
import { validPdfStructure } from '../dist/pdf/pdf-structure.js';
import { resolveConfig } from '../dist/config.js';

test('URI annotations decode BOM-less UTF-8 without losing legacy PDFDocEncoding targets', async () => {
  for (const [uriBytes, expected] of [
    [Buffer.from('file:///资料/时序电路.pptx#30. 演示文稿'), 'file:///资料/时序电路.pptx#30. 演示文稿'],
    [Buffer.from('https://example.org/café', 'latin1'), 'https://example.org/café'],
  ]) {
    const source = await openPdfDeclarationSource(await pdfWithStructure({ uriBytes }));
    assert.equal(source.structure({}).annotations.find(item => item.uri).uri, expected);
  }
});

test('catalog follows destination names and reply identities without evaluating actions or disclosing password fields', async () => {
  for (const compressed of [false, true]) {
    const source = await openPdfDeclarationSource(await pdfWithStructure({ compressed }));
    const data = source.structure({});
    assert.equal(data.incomplete, undefined);
    assert.deepEqual(data.bookmarks.map(x => [x.page, x.depth]), [[1, 1], [2, 2], [3, 1]]);
    assert.equal(data.annotations[1].replyTo, data.annotations[0].id);
    assert.equal(data.annotations.filter(x => x.type === 'Link').length, 2);
    assert.doesNotMatch(JSON.stringify(data), /secret-value|no-script/);
    assert.ok(validPdfStructure(JSON.parse(JSON.stringify(data)), 3, 8192));
    assert.ok(!validPdfStructure({ ...data, bookmarks: [{ title: 'bad', page: 4, depth: 1 }] }, 3, 8192));
    assert.equal(source.structure({ maxPdfStructureNodes: 1 }).incomplete, true);
    assert.equal(source.structure({ maxNestingDepth: 1 }).incomplete, true);
    const small = source.structure({ maxPdfStructureBytes: 160 });
    assert.ok(Buffer.byteLength(JSON.stringify(small)) <= 160);
    assert.equal(small.incomplete, true);
  }
  const cycle = (await openPdfDeclarationSource(await pdfWithStructure({ cycle: true }))).structure({});
  assert.equal(cycle.incomplete, true);
  assert.equal(cycle.bookmarks.length, 3);
  assert.ok(cycle.annotations.length);
});

test('PDF text attachment decoding respects Unicode BOMs, unsupported encodings and binary data', () => {
  const xml = '<?xml version="1.0" encoding="UTF-16"?>\n<item>目录</item>';
  const le = Buffer.from('\ufeff' + xml, 'utf16le');
  assert.equal(attachmentText('name.xml', le), xml);
  assert.equal(attachmentText('name.xml', Buffer.from(le).swap16()), xml);
  assert.equal(attachmentText('name.xml', Buffer.from(xml)), undefined);
  assert.equal(attachmentText('name.txt', Buffer.from('a\0b')), undefined);
  assert.equal(attachmentText('name.csv', Buffer.from('a\r\nb')), 'a\nb');
  assert.equal(attachmentText('name.tsv', Buffer.from('a\tb')), 'a\tb');
});

test('PDF parallelism includes the calling lane and honors pdfMaxWorkers', () => {
  assert.equal(pdfParallelism(119, {}, 10), 1);
  assert.equal(pdfParallelism(120, {}, 10), 2);
  assert.equal(pdfParallelism(1200, {}, 10), 6);
  assert.equal(pdfParallelism(12, { pdfPagesPerWorker: 2, pdfMaxWorkers: 3 }, 8), 3);
  assert.equal(pdfParallelism(12, { pdfPagesPerWorker: 2 }, 2), 2);
  assert.throws(() => resolveConfig({ pdfMaxWorkers: 257 }));
});

test('glyph summaries preserve all unresolved source codes outside the reading and split on font, positioning, literal markers and gaps', () => {
  const codes = ['24', '25', '26', '27', '28', '29', '30', '31'];
  const readings = codes.map((sourceCode, i) => ({
    reason: 'unresolved-font-code', backendText: 'x', sourceLine: 1, sourceOffsetUtf16: i,
    source: { fontId: 'A', sourceCode, streamId: 's', invocation: 'i', offset: 4 },
  }));
  const line = '[unknown symbol]'.repeat(codes.length);
  assert.equal(compactPdfGlyphRuns(line, readings, 4), '[8 unknown symbols]');
  assert.deepEqual(readings.map(r => r.source.sourceCode), codes);
  assert.equal(compactPdfGlyphRuns(line, readings, 0), line);
  assert.equal(compactPdfGlyphRuns(line, readings, 9), line);
  assert.equal(compactPdfGlyphRuns('[unknown symbol]' + line, readings, 4), '[unknown symbol]' + line);
  assert.equal(compactPdfGlyphRuns('[?0x95]' + line, readings, 4), '[?0x95][8 unknown symbols]');
  for (const item of readings.slice(4)) item.source.fontId = 'B';
  assert.equal(compactPdfGlyphRuns(line, readings, 4), '[4 unknown symbols][4 unknown symbols]');
  readings[1].source.offset++;
  readings[6].sourceOffsetUtf16++;
  assert.equal(compactPdfGlyphRuns(line, readings, 4), line);
});
