import { createSearch } from '../dist/view/search.js';
import { assertView } from '../dist/view/contract.js';
import { renderView } from '../dist/presentation/view.js';
import assert from 'node:assert/strict';
import test from 'node:test';
import { createHash } from 'node:crypto';
import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { validateJsonSchemaValue } from '@deepseek-ai/dsh-tools';
import { PDFDocument, StandardFonts } from '@cantoo/pdf-lib';
import { pdfWithAssets, pdfWithStructure } from './pdf-structure-fixture.js';
import { docx, R, W, relationships } from './word-docx-fixture.js';
import { zipSync, strToU8, unzipSync } from 'fflate';
import sharp from 'sharp';
import { assertDocioRead, exportSchema, readBaseSchema } from '../dist/contracts.js';
import { validateOpenDocument } from '../dist/office/office-package-validation.js';
import { hostHarness, makeXlsx, makePptx } from './host-document-fixture.js';
import { readQuery, imageQuery, exportQuery } from './query-test-support.js';

const encoder = new TextEncoder();

async function makePdf(pages) {
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);
  for (const label of pages) {
    const page = doc.addPage([360, 200]);
    page.drawText(label, { x: 24, y: 120, size: 16, font });
  }
  return Buffer.from(await doc.save());
}

async function makePng(width = 32, height = 24, color = { r: 24, g: 120, b: 220, alpha: 1 }) {
  return sharp({ create: { width, height, channels: 4, background: color } }).png().toBuffer();
}

function makeDocx(text = 'Hello DOCX') {
  return Buffer.from(zipSync({
    '[Content_Types].xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + '</Types>',
    ),
    '_rels/.rels': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
      + '</Relationships>',
    ),
    'word/document.xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
      + `<w:body><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:body></w:document>`,
    ),
  }));
}

function makeOdf(format, mime) {
  return Buffer.from(zipSync({
    mimetype: [encoder.encode(mime), { level: 0 }],
    'content.xml': strToU8(`<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0">${format}</office:document-content>`),
  }));
}

test('pages handles ordered text leaves, multi-page images, dpi validation and cross-tool guidance', async t => {
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'multi.pdf'), await makePdf(['Page one alpha', 'Page two beta', 'Page three gamma']));

  const page2 = await h.call('read', { query: readQuery('multi.pdf', { pages: '2' }) });
  assert.equal(page2.isError, false, JSON.stringify(page2.error));
  assert.equal(page2.value.kind, 'docio-view');
  assert.equal(page2.value.groups[0].part.index, 2);
  assert.ok(page2.value.lines.some(line => line.text.includes('Page two beta')));

  const multiText = await h.call('read', { query: readQuery('multi.pdf', { pages: '1-2' }) });
  assert.equal(multiText.isError, false, JSON.stringify(multiText.error));
  assert.equal(multiText.value.kind, 'docio-view');
  assert.deepEqual(multiText.value.lines.filter(row => row.number === 1).map(row => row.group), [0, 1]);
  assert.deepEqual(multiText.value.lines.filter(row => row.number === 2).map(row => row.text), ['Page one alpha', 'Page two beta']);
  assert.match(multiText.value.groups[1].file_path, /\/versions\/1\/pages\/2\/reading\.txt$/);
  assert.equal(multiText.value.window.next, null);

  for (const [tool, extra] of [['read', {}], ['read_image', {}], ['export', { format: 'png' }]]) {
    const bad = await h.call(tool, { query: 'multi.pdf | pages all', ...extra });
    assert.equal(bad.isError, true, tool);
    assert.match(bad.error.message, /pages must use 1-based ranges.*"1-" for all/u);
  }
  const allText = await h.call('read', { query: readQuery('multi.pdf', { pages: '1-', lines: '2' }), limit: 2 });
  assert.equal(allText.isError, false, JSON.stringify(allText.error));
  assert.deepEqual(allText.value.lines.map(row => row.number), [2, 2]);
  const next = JSON.parse(allText.content[0].text.match(/Next: (\{.*\})\)/)[1]);
  assert.deepEqual(next, allText.value.window.next);
  const finalPage = await h.call('read', { resume: next.resume });
  assert.equal(finalPage.isError, false, JSON.stringify(finalPage.error));
  assert.deepEqual(finalPage.value.lines.map(line => line.text), ['Page three gamma']);
  const precise = await h.call('read', { query: readQuery(finalPage.value.groups[0].file_path, { lines: '2' }) });
  assert.deepEqual(precise.value.lines, finalPage.value.lines);
  const missingPage = await h.call('read', { query: readQuery('multi.pdf', { pages: '1,9' }), limit: 1 });
  assert.equal(missingPage.isError, true);
  assert.match(missingPage.error.message, /Page must be from 1 to 3/u);
  const crossPage = await h.call('read', {
    query: readQuery('multi.pdf', { pages: '3,1-2,3', find: { regex: 'beta' }, context: 4 }),
  });
  assert.equal(crossPage.isError, false, JSON.stringify(crossPage.error));
  assert.deepEqual(crossPage.value.lines.map(line => line.text), ['[page 2]', 'Page two beta']);
  const outline = await h.call('read', { query: readQuery('multi.pdf', { pages: '2-', view: 'outline' }) });
  assert.deepEqual(outline.value.lines.map(line => line.text), ['[page 2] Page two beta', '[page 3] Page three gamma']);

  const textDpi = await h.call('read', { query: 'multi.pdf', dpi: 96 });
  assert.equal(textDpi.isError, true);
  assert.match(textDpi.error.message, /"dpi" is not a declared argument; read accepts query, resume and limit/);

  const legacyPage = await h.call('read', { query: 'multi.pdf | page 1' });
  assert.equal(legacyPage.isError, true);
  assert.match(legacyPage.error.message, /Invalid query at chars .*Unknown step "page".*Stages are .*pages/u);

  const wrongTool = await h.call('read', { query: 'multi.pdf', format: 'pdf' });
  assert.equal(wrongTool.isError, true);
  assert.match(wrongTool.error.message, /"format" is not a declared argument; read accepts query, resume and limit/);

  const wrongExportArg = await h.call('export', { query: 'multi.pdf | rg -Fi alpha', format: 'text' });
  assert.equal(wrongExportArg.isError, true);
  assert.match(wrongExportArg.error.message, /Invalid query at chars .*export does not support rg/u);

  const badDpi = await h.call('read_image', { query: imageQuery('multi.pdf', { pages: '1' }), dpi: 601 });
  assert.equal(badDpi.isError, true);
  assert.match(badDpi.error.message, /24 to 600/);
});

test('worksheet references resolve against the bound revision before any area is delivered', async t => {
  const h = await hostHarness(t, { config: { maxRangeCells: 3 } });
  const file_path = 'areas.xlsx';
  await writeFile(join(h.directory, file_path), makeXlsx());
  const ambiguous = await h.call('read', { query: readQuery(file_path, { range: 'A1' }) });
  assert.equal(ambiguous.isError, true);
  assert.match(ambiguous.error.message, /Sheet1.*Sheet2/u);
  const oversized = await h.call('read', {
    query: readQuery(file_path, { range: ['Sheet1!A1:B1', 'Sheet2!A1:B1'] }), limit: 1,
  });
  assert.equal(oversized.isError, true);
  assert.match(oversized.error.message, /budget/u);
  const selected = await h.call('read', {
    query: readQuery(file_path, { range: ['Sheet2!$A:$A', 'Sheet1!1:1', 'Sheet1!A1:B1'] }), limit: 1,
  });
  assert.equal(selected.isError, false, JSON.stringify(selected.error));
  assert.match(selected.value.groups[0].file_path, /sheets\/1\/ranges\/A1:B1\/reading.txt$/);
  assert.equal(selected.value.lines[0].text, 'A1=5 B1=10{=A1*4}');
  assert.equal(typeof selected.value.window.next.resume, 'string');
  const second = await h.call('read', { resume: selected.value.window.next.resume });
  assert.equal(second.isError, false, JSON.stringify(second.error));
  assert.match(second.value.groups[0].file_path, /sheets\/2\/ranges\/A1:A1\/reading.txt$/);
  assert.equal(second.value.lines[0].text, 'A1=99 [hidden]');
  assert.equal(second.value.window.next, null);
  const bound = 'docio://areas.xlsx/versions/1/sheets/1';
  const column = await h.call('read', {
    query: readQuery(bound, { range: 'B:B', find: { text: 'a1', field: 'formula' } }),
  });
  assert.equal(column.isError, false, JSON.stringify(column.error));
  assert.equal(column.value.lines[0].cell, 'B1');
  const named = await h.call('read', {
    query: readQuery('docio://areas.xlsx/versions/1/sheets/Sheet2', { range: 'A:A' }),
  });
  assert.equal(named.isError, false, JSON.stringify(named.error));
  assert.equal(named.value.lines[0].text, 'A1=99 [hidden]');
  const conflict = await h.call('read', { query: readQuery(bound, { range: 'Sheet2!A1' }) });
  assert.equal(conflict.isError, true);
  assert.match(conflict.error.message, /different worksheet/u);
  const implicit = 'one-visible.xlsx';
  await writeFile(join(h.directory, implicit), makeXlsx({ hiddenSheet: true }));
  const one = await h.call('read', { query: readQuery(implicit, { range: 'A1' }) });
  assert.equal(one.isError, false, JSON.stringify(one.error));
  assert.equal(one.value.lines[0].text, 'A1=5');
  const empty = await h.call('read', { query: readQuery(implicit, { range: 'XFD:XFD' }) });
  assert.equal(empty.isError, false, JSON.stringify(empty.error));
  assert.match(empty.content[0].text, /Empty range XFD1/u);
});

test('multi-sheet views respect workbook order, field boundaries, revisions and exact source addresses', async t => {
  const h = await hostHarness(t);
  const file_path = 'fields.xlsx';
  await writeFile(join(h.directory, file_path), makeXlsx({ hiddenSheet: true }));
  const range = ['Hidden!A1:B1', 'Sheet1!A1:B1', 'Sheet1!A1:B1'];
  const first = await h.call('read', { query: readQuery(file_path, { range }), limit: 1 });
  assert.equal(first.isError, false, JSON.stringify(first.error));
  const sheet = first.value.groups[0];
  assert.match(sheet.file_path, /\/versions\/1\/sheets\/1\/ranges\/A1:B1\/reading\.txt$/u);
  assert.equal(first.value.lines[0].text, 'A1=5 B1=10{=A1*4}');
  const formula = await h.call('read', {
    query: readQuery(file_path, { range, find: { regex: '^=A1', field: 'formula' } }),
  });
  assert.equal(formula.isError, false, JSON.stringify(formula.error));
  const hits = formula.value.lines;
  assert.deepEqual(hits.map(row => [row.cell, row.field]), [['B1', 'formula']]);
  assert.match(formula.content[0].text, /in formula/u);
  assert.match(formula.content[0].text, /\(B1\)/u);
  assert.doesNotMatch(formula.content[0].text, /hidden or unselected not searched/u);
  const value = await h.call('read', {
    query: readQuery(file_path, { range, find: { text: 'A1', field: 'value' } }),
  });
  assert.deepEqual(value.value.lines, []);
  const all = await h.call('read', {
    query: readQuery(file_path, { range: '*', find: { text: '99', field: 'value' } }),
  });
  assert.equal(all.isError, false, JSON.stringify(all.error));
  assert.equal(all.value.groups.length, 2);
  assert.match(all.value.groups[1].file_path, /sheets\/2\/reading.txt$/);
  assert.match(all.value.lines.find(row => row.group === 1).text, /A1=99/);
  const allBody = await h.call('read', { query: readQuery(file_path, { range: '*' }) });
  assert.equal(allBody.isError, false, JSON.stringify(allBody.error));
  assert.equal(allBody.value.groups.length, 2);
  assert.equal(allBody.value.groups[1].part.visibility, 'hidden');
  assert.match(allBody.content[0].text, /\(Source sheets\/2\)\n1: \[Sheet 2\/2 "Hidden" A1:A1; hidden; hidden rows 1\]/u);
  assert.match(allBody.content[0].text, /A1=99/u);
  const noCross = await h.call('read', { query: readQuery(file_path, { range, find: { regex: '5.*A1' } }) });
  assert.deepEqual(noCross.value.lines, []);
  assert.equal((await h.call('read', {
    query: readQuery(file_path, { range: ['Sheet1', 'Unknown'] }), limit: 1,
  })).isError, true);
  const old = await h.call('read', { resume: first.value.window.next.resume });
  assert.equal(old.isError, false, JSON.stringify(old.error));
  assert.equal(old.value.groups.length, 1);
  assert.match(old.value.groups[0].file_path, /\/versions\/1\/sheets\/2\//u);
  assert.match(old.value.groups[0].part.label, /Hidden/u);
  assert.match(old.content[0].text, /A1=99/u);
  await writeFile(join(h.directory, file_path), makeXlsx({ cachedB1: '10000' }));
  const current = await h.call('read', { query: readQuery(file_path, { range: 'Sheet1!B1' }) });
  assert.match(current.content[0].text, /B1=10000/u);
  const stale = await h.call('read', { resume: first.value.window.next.resume });
  assert.equal(stale.isError, true);
  assert.match(stale.error.message, /source changed|Repeat the original query/i);
  const priorRevision = await h.call('read', { query: 'docio://fields.xlsx/versions/1/sheets/2' });
  assert.match(priorRevision.content[0].text, /A1=99/u);
});

test('multi-page and whole-document PDF rendering returns ordered images, honors dpi, and enforces atomic budgets', async t => {
  const h = await hostHarness(t, { attachmentConfig: { maxImagesPerMessage: 4 } });
  await writeFile(join(h.directory, 'four.pdf'), await makePdf(['One', 'Two', 'Three', 'Four']));

  const all = await h.call('read_image', { query: 'four.pdf' });
  assert.equal(all.isError, false, JSON.stringify(all.error));
  assert.equal(all.value.kind, 'docio-image');
  assert.equal(all.value.images.length, 4);
  assert.equal(all.value.unitTotal, 4);
  assert.equal(all.value.dpi, 144);
  assert.equal(all.content.length, 9);
  assert.match(all.content[0].text, /pdf rendered 4 of 4 pages, \d+x\d+ px each at 144 DPI; root docio:\/\/four\.pdf/);
  assert.match(all.content[1].text, /\(page 1; pages\/1\)/);
  assert.equal(all.content[2].type, 'image');
  assert.match(all.content[7].text, /\(page 4; pages\/4\)/);
  assert.equal(all.content[8].type, 'image');
  assert.equal(all.meta.docio.imageCount, 4);
  assert.equal(readBaseSchema.oneOf.filter(branch => !validateJsonSchemaValue(branch, all.value).length).length, 1);
  assertDocioRead(all.value);

  const sparse = await h.call('read_image', { query: imageQuery('four.pdf', { pages: '-1,3-' }), dpi: 73 });
  assert.equal(sparse.isError, false, JSON.stringify(sparse.error));
  assert.deepEqual(sparse.value.images.map(item => item.label.index), [1, 3, 4]);
  const subsetLowDpi = await h.call('read_image', { query: imageQuery('four.pdf', { pages: '2,4' }), dpi: 72 });
  assert.equal(subsetLowDpi.isError, false, JSON.stringify(subsetLowDpi.error));
  assert.equal(subsetLowDpi.value.images.length, 2);
  assert.equal(subsetLowDpi.value.dpi, 72);
  assert.deepEqual(subsetLowDpi.value.images.map(item => item.label.index), [2, 4]);
  assert.ok(subsetLowDpi.value.images[0].image.width < all.value.images[1].image.width);

  const single = await h.call('read_image', { query: imageQuery('four.pdf', { pages: '3' }) });
  assert.equal(single.isError, false, JSON.stringify(single.error));
  assert.equal(single.value.images.length, 1);
  assert.equal(single.content.length, 2);
  assert.match(single.content[0].text, /pdf page 3 of 4, rendered page, \d+x\d+ px at 144 DPI; docio:\/\/four\.pdf\/versions\/1\/pages\/3\)/);

  const uriWithDpi = await h.call('read_image', { query: single.value.images[0].resourceUri, dpi: 72 });
  assert.equal(uriWithDpi.isError, false, JSON.stringify(uriWithDpi.error));
  assert.equal(uriWithDpi.value.dpi, 72);
  assert.equal(uriWithDpi.value.images[0].resourceUri, single.value.images[0].resourceUri);
  assert.ok(uriWithDpi.value.images[0].image.width < single.value.images[0].image.width);

  const tight = await hostHarness(t, { attachmentConfig: { maxImagesPerMessage: 2 } });
  await writeFile(join(tight.directory, 'four.pdf'), await makePdf(['One', 'Two', 'Three', 'Four']));
  const tooManyAll = await tight.call('read_image', { query: 'four.pdf' });
  assert.equal(tooManyAll.isError, true);
  assert.equal(tooManyAll.error.info.code, 'DOCUMENT_TOO_LARGE');
  assert.match(tooManyAll.error.message, /4 pages.*2-image.*"1-2"/);

  const tooManyExplicit = await tight.call('read_image', { query: imageQuery('four.pdf', { pages: '1-3' }) });
  assert.equal(tooManyExplicit.isError, true);
  assert.equal(tooManyExplicit.error.info.code, 'DOCUMENT_TOO_LARGE');

  const tinyBytes = await hostHarness(t, { attachmentConfig: { maxMessageImageBytes: 256 } });
  await writeFile(join(tinyBytes.directory, 'four.pdf'), await makePdf(['One', 'Two', 'Three', 'Four']));
  const overBudget = await tinyBytes.call('read_image', { query: imageQuery('four.pdf', { pages: '1-2' }) });
  assert.equal(overBudget.isError, true);
  assert.equal(overBudget.error.info.code, 'DOCUMENT_TOO_LARGE');
});

test('program images deliver the complete selection as one bounded overview, without changing single or native reads', async t => {
  const h = await hostHarness(t, { attachmentConfig: { maxImagesPerMessage: 3 } });
  const file_path = 'overview.pdf';
  await writeFile(join(h.directory, file_path), await makePdf(['First', 'Second', 'Third', 'Fourth']));
  const args = { query: imageQuery(file_path, { pages: '2,4' }), dpi: 72 };
  const native = await h.call('read_image', args);
  const result = await h.programCall('read_image', args);
  assert.equal(result.isError, false, JSON.stringify(result.error));
  assert.equal(native.content.filter(block => block.type === 'image').length, 2);
  assert.equal(result.content.filter(block => block.type === 'image').length, 1);
  assert.equal(result.value.images.length, 1);
  assert.equal(result.value.images[0].label.evidence, 'overview');
  assert.equal(result.value.dpi, undefined);
  assert.deepEqual(result.value.panels.map(p => p.caption), ['Page 2', 'Page 4']);
  assert.deepEqual(result.value.panels.map(p => p.resourceUri), native.value.images.map(item => item.resourceUri));
  const { data } = await h.attachments.readImage(result.content[1].attachment);
  const { info } = await sharp(data).raw().toBuffer({ resolveWithObject: true });
  assert.ok(info.width * info.height >= 2 * 360 * 200);
  assert.equal(result.value.images[0].image.width, info.width);
  const single = await h.programCall('read_image', { query: imageQuery(file_path, { pages: '2' }), dpi: 72 });
  assert.equal(single.value.panels, undefined);
  assert.equal(single.value.images[0].image.attachmentRef, native.value.images[0].image.attachmentRef);
  const big = await h.programCall('read_image', { query: imageQuery(file_path, { pages: '1-4' }) });
  assert.equal(big.error.info.code, 'DOCUMENT_TOO_LARGE');
});

test('multi-slide PPTX, multi-page DOCX, and worksheet areas batch-render with missing font notes', async t => {
  const slidePng = await makePng(64, 36);
  const sheetPngA = await makePng(80, 40);
  const sheetPngB = await makePng(80, 32);
  const wordPdf = await makePdf(['Word page 1', 'Word page 2', 'Word page 3']);
  const calls = [];
  const provider = {
    generation: 'gen-batch-1',
    async convert(request, signal) {
      calls.push(['convert', request.extension]);
      await request.source.read(signal, 10 * 1024 * 1024);
      return { pdf: wordPdf, cacheKey: `pdf-${request.extension}-${request.source.version}`, generation: 'gen-batch-1', missingFonts: ['Calibri'] };
    },
    async renderImages(request, signal) {
      assert.ok(request.maxPixels <= 16_777_216, `maxPixels exceeded OfficeKit protocol cap: ${request.maxPixels}`);
      assert.ok(request.maxDimension <= 16_777_216, `maxDimension exceeded OfficeKit protocol cap: ${request.maxDimension}`);
      assert.ok(request.maxImages <= 10_000, `maxImages exceeded OfficeKit protocol cap: ${request.maxImages}`);
      calls.push(['renderImages', request.extension, request.pages ?? null, request.sheet ?? null, request.range ?? null, request.dpi]);
      await request.source.read(signal, 10 * 1024 * 1024);
      if (request.extension === 'pptx') {
        const pages = request.pages ?? [1, 2, 3];
        return {
          dpi: request.dpi,
          pageCount: 3,
          missingFonts: ['Calibri', 'Arial Narrow'],
          images: pages.map(page => ({ page, png: slidePng, width: 64, height: 36 })),
        };
      }
      if (request.sheet === 'Sheet1' && !request.range) {
        return {
          dpi: request.dpi,
          pageCount: 2,
          missingFonts: ['Aptos'],
          images: [
            { sheet: 'Sheet1', range: 'A1:H20', png: sheetPngA, width: 80, height: 40 },
            { sheet: 'Sheet1', range: 'A21:H40', png: sheetPngB, width: 80, height: 32 },
          ],
        };
      }
      if (request.sheet === 'Hidden' && !request.range) {
        return {
          dpi: request.dpi,
          pageCount: 2,
          missingFonts: [],
          images: [{ sheet: 'Hidden', range: 'A1:B2', png: sheetPngA, width: 80, height: 40 }],
        };
      }
      if (request.sheet && request.range) {
        return { dpi: request.dpi, pageCount: 2, missingFonts: [],
          images: [{ sheet: request.sheet, range: request.range, png: sheetPngA, width: 80, height: 40 }] };
      }
      return {
        dpi: request.dpi,
        pageCount: 2,
        missingFonts: [],
        images: [
          { sheet: 'Sheet1', range: 'A1:B1', png: sheetPngA, width: 80, height: 40 },
          { sheet: 'Sheet2', range: 'A1:A1', png: sheetPngB, width: 80, height: 32 },
        ],
      };
    },
  };
  const h = await hostHarness(t, { provider });
  await writeFile(join(h.directory, 'deck.pptx'), makePptx([{ text: 'Slide 1' }, { text: 'Hidden slide', hidden: true }, { text: 'Slide 3' }]));
  await writeFile(join(h.directory, 'memo.docx'), makeDocx('Memo body'));
  await writeFile(join(h.directory, 'book.xlsx'), makeXlsx({ hiddenSheet: true }));

  const deck = await h.call('read_image', { query: 'deck.pptx' });
  assert.equal(deck.isError, false, JSON.stringify(deck.error));
  assert.equal(deck.value.images.length, 3);
  assert.equal(deck.value.unitTotal, 3);
  assert.equal(calls.filter(entry => entry[0] === 'renderImages' && entry[1] === 'pptx').length, 1);
  assert.ok(deck.value.notes.some(note => note.code === 'OFFICE_MISSING_FONTS'));
  assert.ok(deck.value.notes.some(note => note.code === 'SOURCE_SLIDE_HIDDEN'));
  assert.match(deck.content[0].text, /Fonts not installed and substituted: Calibri, Arial Narrow\)/);
  assert.match(deck.content[3].text, /\(slide 2; slides\/2\)/);

  const suffix = await h.call('read_image', { query: imageQuery('deck.pptx', { pages: '2-' }), dpi: 75 });
  assert.equal(suffix.isError, false, JSON.stringify(suffix.error));
  assert.deepEqual(suffix.value.images.map(item => item.label.index), [2, 3]);
  assert.deepEqual(calls.find(entry => entry[0] === 'renderImages' && entry[5] === 75)?.[2], [2, 3]);
  const memoAll = await h.call('read_image', { query: 'memo.docx' });
  assert.equal(memoAll.isError, false, JSON.stringify(memoAll.error));
  assert.equal(memoAll.value.images.length, 3);
  assert.equal(memoAll.value.unitTotal, 3);
  assert.match(memoAll.content[0].text, /docx rendered 3 of 3 pages, 720x400 px each at 144 DPI/);

  const conversions = calls.filter(([name]) => name === 'convert').length;
  const markers = await h.call('read', { query: readQuery('memo.docx', { pages: '1-', lines: '1' }) });
  assert.deepEqual(markers.value.lines.map(row => row.text), ['[page 1]', '[page 2]', '[page 3]']);
  assert.equal(markers.content[0].text.match(/source-object mapping unknown/giu).length, 1);
  assert.doesNotMatch(markers.content[0].text, /\.json/u);
  assert.doesNotMatch(markers.content[0].text, /diagnostics?: issues\.txt/u);
  const memoText = await h.call('read', {
    query: readQuery('memo.docx', { pages: '3,1', find: { regex: '^Word page' } }),
  });
  assert.equal(memoText.isError, false, JSON.stringify(memoText.error));
  assert.deepEqual(memoText.value.lines.map(row => row.text), ['Word page 1', 'Word page 3']);
  assert.match(memoText.value.groups[1].file_path, /\/layout\/pages\/3\/reading\.txt$/u);
  assert.match(memoText.content[0].text, /Derived Office layout/u);
  assert.equal(calls.filter(([name]) => name === 'convert').length, conversions);

  const memoLowDpi = await h.call('read_image', { query: imageQuery('memo.docx', { pages: '-1,3-' }), dpi: 72 });
  assert.equal(memoLowDpi.isError, false, JSON.stringify(memoLowDpi.error));
  assert.equal(memoLowDpi.value.images.length, 2);
  assert.ok(memoLowDpi.value.images[0].image.width < memoAll.value.images[0].image.width);

  const sheetFragments = await h.call('read_image', { query: imageQuery('book.xlsx', { range: 'Sheet1' }) });
  assert.equal(sheetFragments.isError, false, JSON.stringify(sheetFragments.error));
  assert.equal(sheetFragments.value.images.length, 2);
  assert.match(sheetFragments.content[0].text, /across 1 sheet at/);
  assert.deepEqual(sheetFragments.value.images.map(item => item.label.range), ['A1:H20', 'A21:H40']);
  assert.match(sheetFragments.content[0].text, /Fonts not installed and substituted: Aptos\)/);
  assert.match(sheetFragments.content[1].text, /sheet "Sheet1" range A1:H20/);

  const split = await h.programCall('read_image', { query: imageQuery('book.xlsx', { range: 'Sheet1' }) });
  assert.equal(split.isError, false, JSON.stringify(split.error));
  assert.deepEqual(split.value.panels.map(p => p.caption), ['Sheet1!A1:H20', 'Sheet1!A21:H40']);
  assert.equal(split.content.filter(block => block.type === 'image').length, 1);
  const hiddenSheet = await h.call('read_image', { query: imageQuery('book.xlsx', { range: 'Hidden' }) });
  assert.equal(hiddenSheet.isError, false, JSON.stringify(hiddenSheet.error));
  assert.equal(hiddenSheet.value.images.length, 1);
  assert.ok(hiddenSheet.value.notes.some(note => note.code === 'WORKSHEET_HIDDEN_CONTENT'));

  const allWithHidden = await h.call('read_image', { query: imageQuery('book.xlsx', { range: '*' }), dpi: 122 });
  assert.equal(allWithHidden.isError, false, JSON.stringify(allWithHidden.error));
  assert.deepEqual(allWithHidden.value.images.map(item => item.label.sheet), ['Sheet1', 'Sheet1', 'Hidden']);
  assert.ok(allWithHidden.value.notes.some(note => note.code === 'WORKSHEET_HIDDEN_CONTENT' && note.params.sheet === 'Hidden'));

  const regions = await h.call('read_image', {
    query: imageQuery('book.xlsx', { range: ['Hidden', 'Sheet1!B:B', 'Sheet1!A1'] }), dpi: 122,
  });
  assert.equal(regions.isError, false, JSON.stringify(regions.error));
  assert.deepEqual(regions.value.images.map(item => item.label.sheet), ['Sheet1', 'Sheet1', 'Hidden']);
  assert.match(regions.content[0].text, /3 images across 2 sheets at 122 DPI/);
  assert.ok(regions.value.notes.some(note => note.code === 'WORKSHEET_HIDDEN_CONTENT' && note.params.sheet === 'Hidden'));
  assert.match(regions.content[0].text, /Sheet "Hidden" is hidden in the source workbook/u);
  const scoped = await h.call('read_image', {
    query: imageQuery('docio://book.xlsx/sheets/1', { range: 'A:A' }), dpi: 122,
  });
  assert.equal(scoped.isError, false, JSON.stringify(scoped.error));
  assert.equal(scoped.value.images[0].resourceUri, regions.value.images[1].resourceUri);
  const named = await h.call('read_image', {
    query: imageQuery('docio://book.xlsx/sheets/Hidden', { range: 'A:A' }), dpi: 122,
  });
  assert.equal(named.isError, false, JSON.stringify(named.error));
  assert.equal(named.value.images[0].label.sheet, 'Hidden');

  const allSheets = await h.call('read_image', { query: 'book.xlsx' });
  assert.equal(allSheets.isError, false, JSON.stringify(allSheets.error));
  assert.equal(allSheets.value.images.length, 2);
  assert.match(allSheets.content[0].text, /across 2 sheets/);

  const printed = await h.call('read_image', { query: imageQuery('book.xlsx', { pages: '1-2' }) });
  assert.equal(printed.isError, false, JSON.stringify(printed.error));
  assert.equal(printed.value.images.length, 2);
  assert.equal(printed.value.images[0].label.evidence, 'printed page');
});

test('export converts Office documents, recalculates workbooks, validates outputs and preserves mutation-guard', async t => {
  const outputRoot = await mkdtemp(join(tmpdir(), 'dsh-office-out-'));
  t.after(() => rm(outputRoot, { recursive: true, force: true }));
  const convertedPdf = await makePdf(['Converted PDF output']);
  const recalculatedPdf = await makePdf(['Recalculated PDF output']);
  const convertedDocx = makeDocx('Converted DOCX');
  const convertedPptx = makePptx([{ text: 'Converted PPTX' }]);
  const recalculatedXlsx = makeXlsx({ cachedB1: '20' });
  const convertedOdt = makeOdf('odt', 'application/vnd.oasis.opendocument.text');
  const convertedOds = makeOdf('ods', 'application/vnd.oasis.opendocument.spreadsheet');
  const convertedOdp = makeOdf('odp', 'application/vnd.oasis.opendocument.presentation');
  const officeCalls = [];

  async function writeProviderOutput(output, bytes, extra = {}) {
    await mkdir(outputRoot, { recursive: true });
    const filePath = join(outputRoot, output.name);
    await writeFile(filePath, bytes);
    return { path: filePath, bytes: bytes.length, missingFonts: extra.missingFonts ?? [], ...(extra.pageCount !== undefined ? { pageCount: extra.pageCount } : {}) };
  }

  let corruptNext = false;
  const provider = {
    generation: 'gen-convert-1',
    outputDirectory: outputRoot,
    async convertTo(request, signal) {
      officeCalls.push(['convertTo', request.extension, request.format]);
      const input = await request.source.read(signal, 50 * 1024 * 1024);
      if (corruptNext) return writeProviderOutput(request.output, Buffer.from('not a valid archive'));
      if (request.format === 'pdf') {
        const isRecalc = createHash('sha256').update(input.bytes).digest('hex') === createHash('sha256').update(recalculatedXlsx).digest('hex');
        return writeProviderOutput(request.output, isRecalc ? recalculatedPdf : convertedPdf, { pageCount: 1, missingFonts: ['MissingFont'] });
      }
      if (request.format === 'docx') return writeProviderOutput(request.output, convertedDocx);
      if (request.format === 'xlsx') return writeProviderOutput(request.output, recalculatedXlsx);
      if (request.format === 'pptx') return writeProviderOutput(request.output, convertedPptx);
      if (request.format === 'odt') return writeProviderOutput(request.output, convertedOdt);
      if (request.format === 'ods') return writeProviderOutput(request.output, convertedOds);
      if (request.format === 'odp') return writeProviderOutput(request.output, convertedOdp);
      throw new Error(`Unexpected format ${request.format}`);
    },
    async recalculate(request, signal) {
      officeCalls.push(['recalculate', request.extension, request.format]);
      await request.source.read(signal, 50 * 1024 * 1024);
      return writeProviderOutput(request.output, request.format === 'ods' ? convertedOds : recalculatedXlsx, { missingFonts: [] });
    },
  };

  const h = await hostHarness(t, { provider });
  await writeFile(join(h.directory, 'report.docx'), makeDocx('Original Report'));
  await writeFile(join(h.directory, 'budget.xlsx'), makeXlsx({ cachedB1: '10' }));
  await writeFile(join(h.directory, 'slides.pptx'), makePptx([{ text: 'Deck' }]));
  await writeFile(join(h.directory, 'plain.pdf'), await makePdf(['Only PDF']));

  const exportTool = h.ctx.tools.get('export', h.agent);
  assert.equal(exportTool.isConcurrencySafe({}), false);
  assert.equal(exportTool.presentCall({ query: 'report.docx', format: 'pdf' }).title, 'Export report.docx as pdf');

  const docxToPdf = await h.call('export', { query: 'report.docx', format: 'pdf', output: 'report.pdf' });
  assert.equal(docxToPdf.isError, false, JSON.stringify(docxToPdf.error));
  assert.equal(docxToPdf.value.delivery, 'file');
  assert.equal(docxToPdf.value.format, 'pdf');
  assert.deepEqual(await readFile(docxToPdf.value.file.path), convertedPdf);
  assert.match(docxToPdf.value.file.path, /report\.pdf$/);
  assert.match(docxToPdf.content[0].text, /Fonts not installed and substituted: MissingFont\)/);
  assert.deepEqual(validateJsonSchemaValue(exportSchema, docxToPdf.value), []);

  const blockedTextWrite = await h.call('write', { file_path: docxToPdf.value.file.path, content: 'overwrite attempt' });
  assert.equal(blockedTextWrite.isError, true);
  assert.equal(blockedTextWrite.error.info.code, 'DOCUMENT_TEXT_WRITE_FORBIDDEN');
  assert.deepEqual(await readFile(docxToPdf.value.file.path), convertedPdf);

  const docxToOdt = await h.call('export', { query: 'report.docx', format: 'odt', output: 'out-docx-odt' });
  assert.equal(docxToOdt.isError, false, JSON.stringify(docxToOdt.error));
  assert.equal(docxToOdt.value.delivery, 'directory');
  assert.deepEqual(await readFile(docxToOdt.value.directory.mainFilePath), convertedOdt);

  const pptxToOdp = await h.call('export', { query: 'slides.pptx', format: 'odp', output: 'slides.odp' });
  assert.equal(pptxToOdp.isError, false, JSON.stringify(pptxToOdp.error));
  assert.equal(pptxToOdp.value.delivery, 'file');
  assert.deepEqual(await readFile(pptxToOdp.value.file.path), convertedOdp);

  const recalcQuery = exportQuery('budget.xlsx', { recalculate: true });
  const recalcXlsx = await h.call('export', { query: recalcQuery, format: 'xlsx', output: 'budget-recalc.xlsx' });
  assert.equal(recalcXlsx.isError, false, JSON.stringify(recalcXlsx.error));
  assert.equal(recalcXlsx.value.representation, 'office-recalculated-export');
  assert.equal(recalcXlsx.value.recalculated, true);
  assert.deepEqual(await readFile(recalcXlsx.value.file.path), recalculatedXlsx);

  const recalcOds = await h.call('export', { query: recalcQuery, format: 'ods', output: 'out-recalc-ods' });
  assert.equal(recalcOds.isError, false, JSON.stringify(recalcOds.error));
  assert.deepEqual(await readFile(recalcOds.value.directory.mainFilePath), convertedOds);

  const recalcPdf = await h.call('export', { query: recalcQuery, format: 'pdf', output: 'budget-recalc.pdf' });
  assert.equal(recalcPdf.isError, false, JSON.stringify(recalcPdf.error));
  assert.deepEqual(await readFile(recalcPdf.value.file.path), recalculatedPdf);

  const recalcCsv = await h.call('export', {
    query: exportQuery('budget.xlsx', { range: 'Sheet1', recalculate: true }), format: 'csv', output: 'budget.csv',
  });
  assert.equal(recalcCsv.isError, false, JSON.stringify(recalcCsv.error));
  assert.equal(recalcCsv.value.representation, 'delimited-recalculated-values');
  assert.match(recalcCsv.content[0].text, /Formula fields contain recalculated values/u);
  assert.doesNotMatch(recalcCsv.content[0].text, /Value\{=FORMULA\}/u);
  const csvBody = await readFile(recalcCsv.value.file.path, 'utf8');
  assert.match(csvBody, /(?:^|,)20(?:\r?\n|$)/);
  assert.doesNotMatch(csvBody, /=A1\*4/);
  const colCsv = await h.call('export', {
    query: exportQuery('budget.xlsx', { range: 'Sheet1!B:B' }), format: 'csv', output: 'budget-col.csv',
  });
  assert.equal(colCsv.isError, false, JSON.stringify(colCsv.error));
  assert.match(colCsv.content[0].text, /Formula fields contain stored expressions/u);
  assert.doesNotMatch(colCsv.content[0].text, /Value\{=FORMULA\}/u);
  assert.match(await readFile(colCsv.value.file.path, 'utf8'), /=A1\*4/);
  const wildExport = await h.call('export', {
    query: exportQuery('budget.xlsx', { range: '*' }), format: 'csv', output: 'budget-all.csv',
  });
  assert.equal(wildExport.isError, true);
  assert.equal(wildExport.error.info.code, 'INVALID_ARGS');

  const pdfDpiPng = await h.call('export', {
    query: exportQuery('plain.pdf', { pages: '1' }), format: 'png', dpi: 72, output: 'out-png-72',
  });
  assert.equal(pdfDpiPng.isError, false, JSON.stringify(pdfDpiPng.error));
  const png72Meta = await sharp(join(pdfDpiPng.value.directory.path, 'page-0001.png')).metadata();
  assert.equal(png72Meta.width, 360);

  const pdfToDocx = await h.call('export', { query: 'plain.pdf', format: 'docx' });
  assert.equal(pdfToDocx.isError, true);
  assert.equal(pdfToDocx.error.info.code, 'INVALID_ARGS');

  const docxToXlsx = await h.call('export', { query: 'report.docx', format: 'xlsx' });
  assert.equal(docxToXlsx.isError, true);
  assert.equal(docxToXlsx.error.info.code, 'INVALID_ARGS');

  const recalcOnDocx = await h.call('export', {
    query: exportQuery('report.docx', { recalculate: true }), format: 'pdf',
  });
  assert.equal(recalcOnDocx.isError, true);
  assert.equal(recalcOnDocx.error.info.code, 'INVALID_ARGS');

  const conversionWithPages = await h.call('export', {
    query: exportQuery('report.docx', { pages: '1' }), format: 'pdf',
  });
  assert.equal(conversionWithPages.isError, true);
  assert.equal(conversionWithPages.error.info.code, 'INVALID_ARGS');

  const firstRead = await h.call('read', { query: readQuery('slides.pptx', { pages: '1' }) });
  const leafConvert = await h.call('export', { query: firstRead.value.groups[0].file_path, format: 'pdf' });
  assert.equal(leafConvert.isError, true);
  assert.equal(leafConvert.error.info.code, 'DOCUMENT_INVALID_ARGUMENT');

  corruptNext = true;
  const corrupt = await h.call('export', { query: 'slides.pptx', format: 'pptx', output: 'out-corrupt' });
  assert.equal(corrupt.isError, true);
  assert.equal(corrupt.error.info.code, 'DOCUMENT_INVALID_OUTPUT');

  const badOdf = Buffer.from(zipSync({
    mimetype: [encoder.encode('application/vnd.oasis.opendocument.spreadsheet'), { level: 0 }],
    'content.xml': strToU8('<!DOCTYPE foo><doc/>'),
  }));
  await assert.rejects(validateOpenDocument(badOdf, 'ods'), { code: 'DOCUMENT_INVALID_OUTPUT' });
});

test('PDF outline and structured leaf searches bind to physical pages and ignore unrelated body text', async t => {
  const h = await hostHarness(t);
  const file_path = 'agenda.pdf';
  await writeFile(join(h.directory, file_path), await pdfWithStructure());
  const comments = await h.call('read', {
    query: readQuery(file_path, { find: { text: 'Tuesday', field: 'comment' }, context: 1 }),
  });
  assert.equal(comments.isError, false, JSON.stringify(comments.error));
  assert.match(comments.value.groups[0].file_path, /\/versions\/1\/comments\.txt$/);
  assert.match(comments.content[0].text, /Tuesday deadline/);
  assert.match(comments.content[0].text, /reply to .*Confirm time/);
  assert.doesNotMatch(comments.content[0].text, /Tuesday body|example\.org/);
  const root = comments.value.groups[0].file_path.replace(/comments\.txt$/, '');
  const forms = await h.call('read', { query: root + 'forms.txt' });
  assert.match(forms.content[0].text, /Complete = \[x\]/);
  assert.doesNotMatch(comments.content[0].text, /\d+ \d+ R\b| rect |D:20260602/u);
  assert.match(comments.content[0].text, /2026-06-02/);
  assert.doesNotMatch(forms.content[0].text, /\[x\] Yes/u);
  assert.match(forms.content[0].text, /Other = \[ \]/);
  assert.match(forms.content[0].text, /Party\.Name = 张三/);
  assert.match(forms.content[0].text, /Options = A, B/);
  assert.doesNotMatch(forms.content[0].text, /secret-value/);
  const links = await h.call('read', {
    query: readQuery(file_path, { pages: '1-2', find: { regex: '^https:', field: 'link' } }),
  });
  assert.equal(links.isError, false, JSON.stringify(links.error));
  assert.equal(links.value.lines.length, 1);
  assert.equal(links.value.lines[0].group, 0);
  assert.match(links.content[0].text, /example.org\/Tuesday/);
  const index = await h.call('read', { query: root + 'index.txt' });
  assert.match(index.content[0].text, /  - 讨论 — pages\/2/);
  const outline = await h.call('read', { query: readQuery(file_path, { view: 'outline' }) });
  assert.match(outline.content[0].text, /3: \[page 2\].*讨论/);
  assert.match(outline.content[0].text, /5: \[page 3\].*Conclusion/);
  const records = await h.call('read', { query: root + 'meta/ir.json' });
  assert.doesNotMatch(records.content[0].text, /no-script|secret-value/);
  assert.match(records.content[0].text, /"destination": 2/);
});

test('PDF field searches disclose incomplete inspection even when there are no matches', async t => {
  const h = await hostHarness(t);
  const file_path = 'unavailable.pdf';
  const original = (await pdfWithStructure({ compressed: false })).toString('latin1');
  const malformed = original.replace('00000 n', '65536 n');
  assert.notEqual(original, malformed);
  await writeFile(join(h.directory, file_path), Buffer.from(malformed, 'latin1'));
  const missing = await h.call('read', {
    query: readQuery(file_path, { find: { text: 'Tuesday', field: 'link' } }),
  });
  assert.equal(missing.isError, false, JSON.stringify(missing.error));
  assert.match(missing.content[0].text, /Some PDF bookmarks, fields or annotations could not be inspected/);
  assert.match(missing.content[0].text, /No matches/);
});

test('Word and presentation semantic searches read relationship and comment records only', async t => {
  const h = await hostHarness(t);
  const target = 'https://example.org/notes';
  const word = docx('<w:p><w:hyperlink r:id="web"><w:r><w:t>site</w:t></w:r></w:hyperlink>'
    + '<w:r><w:t>ordinary notes [link fake]</w:t><w:commentReference w:id="1"/></w:r></w:p>', {
    rels: [['web', R + 'hyperlink', target, true], ['comments', R + 'comments', 'comments.xml']],
    extra: { 'word/comments.xml': '<w:comments xmlns:w="' + W + '"><w:comment w:id="1" w:author="Ann"><w:p><w:r><w:t>check notes</w:t></w:r></w:p></w:comment></w:comments>' },
    contentTypes: { 'word/comments.xml': 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml' },
  });
  await writeFile(join(h.directory, 'sample.docx'), word);
  const ppt = unzipSync(makePptx([{ text: 'ordinary notes' }, { text: 'no link' }]));
  const slide = 'ppt/slides/slide1.xml';
  ppt[slide] = strToU8(new TextDecoder().decode(ppt[slide]).replace('<a:r>', '<a:r><a:rPr><a:hlinkClick xmlns:r="' + R.slice(0, -1) + '" r:id="web"/></a:rPr>'));
  ppt['ppt/slides/_rels/slide1.xml.rels'] = strToU8(relationships([
    ['web', R + 'hyperlink', target, true], ['comments', R + 'comments', '../comments/comment1.xml'],
  ]));
  ppt['ppt/comments/comment1.xml'] = strToU8('<p:cmLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cm idx="1"><p:text>check notes</p:text></p:cm>'
    + '<p:cm idx="2" dt="2025-09-15T13:48:57.854"><p:text/></p:cm></p:cmLst>');
  await writeFile(join(h.directory, 'sample.pptx'), zipSync(ppt));
  const metadata = await h.call('read', {
    query: readQuery('sample.pptx', { pages: '1', find: { text: '2025', field: 'comment' } }),
  });
  assert.match(metadata.content[0].text, /2025-09-15T13:48:57.854/);
  for (const source of ['sample.docx', 'sample.pptx | pages 1', 'sample.pptx']) {
    for (const field of ['comment', 'link']) {
      const response = await h.call('read', { query: `${source} | rg -Fi --field ${field} notes` });
      assert.equal(response.isError, false, JSON.stringify(response.error));
      const rows = response.value.lines;
      assert.equal(rows.length, 1, response.content[0].text);
      assert.ok(rows[0].text.includes(field === 'link' ? target : 'check notes'), rows[0].text);
      assert.doesNotMatch(rows[0].text, /ordinary/);
    }
  }
});

test('long PDF defaults resume at physical pages while explicit lines, search and outline retain global numbering', async t => {
  const h = await hostHarness(t, { config: { pdfFirstPageThreshold: 3, documentReadBytes: 50, pdfMaxWorkers: 1 } });
  const file_path = 'long.pdf';
  await writeFile(join(h.directory, file_path), await pdfWithStructure());
  const first = await h.call('read', { query: file_path });
  assert.equal(first.isError, false, JSON.stringify(first.error));
  assert.equal(first.value.groups.length, 1);
  assert.equal(typeof first.value.window.next.resume, 'string');
  assert.match(first.content[0].text, /bookmarks\.txt/);
  const second = await h.call('read', { resume: first.value.window.next.resume });
  assert.equal(second.value.groups[0].part.index, 2);
  assert.match(second.content[0].text, /Second page/);
  const end = await h.call('read', { resume: second.value.window.next.resume });
  assert.equal(end.value.groups[0].part.index, 3);
  assert.equal(end.value.window.next, null);
  const explicit = await h.call('read', { query: readQuery(file_path, { lines: '4-4' }) });
  assert.match(explicit.content[0].text, /4: Second page/);
  const find = await h.call('read', { query: readQuery(file_path, { find: 'Third' }) });
  assert.match(find.content[0].text, /6: Third page/);
  const outline = await h.call('read', { query: readQuery(file_path, { view: 'outline' }), limit: 20 });
  assert.match(outline.content[0].text, /5: \[page 3\].*Conclusion/);
});

test('PDF export copies native pages in canonical order and validates selectors and publication', async t => {
  const h = await hostHarness(t);
  const file_path = 'book.pdf';
  const bytes = await makePdf(['One', 'Two', 'Three', 'Four']);
  const source = join(h.directory, file_path);
  await writeFile(source, bytes);
  const input = { query: exportQuery(file_path, { pages: '4,2,4-' }), format: 'pdf', output: 'selected.pdf' };
  const exported = await h.call('export', input);
  assert.equal(exported.isError, false, JSON.stringify(exported.error));
  assert.equal(exported.value.pageCount, 2);
  assert.match(exported.content[0].text, /cross-page links/);
  const pdf = await PDFDocument.load(await readFile(exported.value.file.path));
  assert.equal(pdf.getPageCount(), 2);
  const read = await h.call('read', { query: 'selected.pdf' });
  assert.deepEqual(read.value.lines.map(row => row.text), ['[page 1]', 'Two', '[page 2]', 'Four']);
  const single = await h.call('export', {
    query: 'docio://book.pdf/versions/1/pages/2/reading.txt', format: 'pdf', output: 'one.pdf',
  });
  assert.equal(single.isError, false, JSON.stringify(single.error));
  assert.equal(single.value.pageCount, 1);
  for (const pages of ['0', '5', undefined]) {
    const result = await h.call('export', {
      query: pages === undefined ? file_path : exportQuery(file_path, { pages }), format: 'pdf', output: 'invalid.pdf',
    });
    assert.equal(result.isError, true);
  }
  const truncated = await h.call('export', {
    query: exportQuery(file_path, { pages: '1-5' }), format: 'pdf', output: 'truncated.pdf',
  });
  assert.equal(truncated.isError, false, JSON.stringify(truncated.error));
  assert.equal(truncated.value.pageCount, 4);
  assert.equal((await h.call('export', input)).isError, true);
  assert.deepEqual(await readFile(source), bytes);
});

test('PDF attachment navigation mounts supported payloads and reads inert XML on demand', async t => {
  const h = await hostHarness(t);
  const file_path = 'packet.pdf', base = 'docio://packet.pdf/versions/1/';
  await writeFile(join(h.directory, file_path), await pdfWithAssets());
  const page = await h.call('read', { query: readQuery(file_path, { pages: '1' }) });
  assert.match(page.content[0].text, /embedded \[attachments\]/);
  assert.doesNotMatch(page.content[0].text, /invoice|议程|Document inside/);
  const index = await h.call('read', { query: base + 'embedded/index.txt' });
  assert.equal(index.isError, false, JSON.stringify(index.error));
  const listing = index.content[0].text;
  assert.doesNotMatch(listing, /english\.pdf/);
  assert.match(listing, /unsupported\.bin.*\[unsupported or over budget\]/);
  assert.match(listing, /invalid\.txt.*\[unsupported or over budget\]/);
  for (const [file, expected] of [['memo.docx', /Document inside a PDF/], ['议程.pdf', /Second page/],
    ['invoice.xml', /2: <invoice>票据001<\/invoice>/]]) {
    const line = listing.split('\n').find(row => row.includes('"' + file + '"'));
    const uri = line?.match(/docio:\/\/\S+$/u)?.[0];
    assert.ok(uri, listing);
    assert.match(uri, /\/versions\/1(?:\/|$)/);
    if (file !== 'invoice.xml') assert.match(uri, /\/versions\/1$/);
    const response = await h.call('read', { query: uri });
    assert.equal(response.isError, false, JSON.stringify(response.error));
    assert.match(response.content[0].text, expected);
  }
  const records = await h.call('read', { query: base + 'meta/report.json' });
  assert.match(records.content[0].text, /"format": "xml"/);
  assert.match(records.content[0].text, /"sha256": "[a-f0-9]{64}"/);
  assert.equal((await h.call('read', { query: base + 'embedded/99/reading.txt' })).isError, true);
});

test('PDF figure resources preserve source pixel dimensions, content and extraction limits', async t => {
  const h = await hostHarness(t), file_path = 'image.pdf';
  const bytes = await pdfWithAssets();
  const base = 'docio://image.pdf/versions/1/', figures = base + 'pages/1/figures/';
  await writeFile(join(h.directory, file_path), bytes);
  const page = await h.call('read', { query: file_path });
  assert.match(page.content[0].text, /pages\/1\/figures\b/);
  const index = await h.call('read', { query: figures + 'index.txt' });
  assert.match(index.content[0].text, /pages\/1\/figures\/1 · bottom · 31×23 px/);
  assert.doesNotMatch(index.content[0].text, /image\.png/);
  const meta = await h.call('read', { query: base + 'meta/pages/1/figures/1/record.json' });
  assert.match(meta.content[0].text, /"clippedBounds"/);
  const asset = await h.call('read_image', { query: figures + '1' });
  assert.equal(asset.isError, false, JSON.stringify(asset.error));
  assert.match(asset.content[0].text, /embedded image, 31x23 px/);
  assert.equal(asset.content[1].type, 'image');
  const exported = await h.call('export', { query: figures + '1/image.png', format: 'png', output: 'figure.png' });
  assert.equal(exported.isError, false, JSON.stringify(exported.error));
  const { data, info } = await sharp(await readFile(exported.value.file.path)).removeAlpha().raw().toBuffer({ resolveWithObject: true });
  assert.deepEqual([info.width, info.height, ...data.subarray(0, 3)], [31, 23, 181, 35, 90]);
  assert.equal((await h.call('read_image', { query: figures + '2/image.png' })).isError, true);
  const small = await hostHarness(t, { config: { maxImagePixels: 100, maxEmbeddedDepth: 0 } });
  await writeFile(join(small.directory, file_path), bytes);
  await small.call('read', { query: readQuery(file_path, { pages: '1' }) });
  const limited = await small.call('read_image', { query: figures + '1/image.png' });
  assert.equal(limited.isError, true);
  assert.equal(limited.error.info.code, 'DOCUMENT_TOO_LARGE');
  const inventory = await small.call('read', { query: base + 'embedded/index.txt' });
  assert.match(inventory.content[0].text, /memo\.docx.*depth limit/);
  assert.doesNotMatch(inventory.content[0].text, /\/embedded\//);
});

test('workbook multi-cell line hits populate matches, pass assertView, and render all matched cells', () => {
  const frozen = {
    source: { displayPath: '/book.xlsx', format: 'xlsx', mount: 'book.xlsx', locationKind: 'worksheet', version: 1 },
    route: 'reading.txt',
    totalLines: 3,
    lines: [
      '[Sheet 1/1 "S" A1:D2]',
      'A1="alpha" B1="alpha" C1="beta" D1="alpha"',
      'A2="alpha" B2="gamma"',
    ],
    headingStarts: new Set(),
    alerts: [],
  };
  const hits = [...createSearch(frozen, 'alpha')(1)].filter(Boolean);
  assert.equal(hits.length, 2);
  assert.equal(hits[0].cell, 'A1');
  assert.equal(hits[0].field, 'value');
  assert.deepEqual(hits[0].matches, [
    { cell: 'A1', field: 'value' },
    { cell: 'B1', field: 'value' },
    { cell: 'D1', field: 'value' },
  ]);
  assert.equal(hits[1].cell, 'A2');
  assert.equal(hits[1].matches, undefined);

  const view = {
    kind: 'docio-view',
    path: '/book.xlsx',
    source: { ...frozen.source, versionRoot: 'docio://book.xlsx/versions/1' },
    mode: 'literal',
    find: 'alpha',
    groups: [{ file_path: 'docio://book.xlsx/versions/1/reading.txt', totalLines: 3, hints: [] }],
    notes: [],
    lines: [
      { group: 0, number: 2, text: frozen.lines[1], role: 'hit', cell: 'A1', field: 'value', matches: hits[0].matches },
      { group: 0, number: 3, text: frozen.lines[2], role: 'hit', cell: 'A2', field: 'value' },
    ],
    totalLines: 3,
    window: { stop: 'end', next: null },
  };
  assertView(view);
  const rendered = renderView(view);
  assert.match(rendered, /L2 A1 value, B1 value, D1 value, L3 A2 value/);
  assert.doesNotMatch(rendered, /A1:A2/);

  const mixed = { ...frozen, totalLines: 1, lines: ['A1=5{=5}[comment "5"][link "5"] B1=5{=5+5}'] };
  const [hit] = [...createSearch(mixed, '5')(1)];
  assert.deepEqual(hit.matches, [
    { cell: 'A1', field: 'value' }, { cell: 'A1', field: 'formula' },
    { cell: 'A1', field: 'comment' }, { cell: 'A1', field: 'link' },
    { cell: 'B1', field: 'value' }, { cell: 'B1', field: 'formula' },
  ]);
});

test('workbook literal, field and regex windows agree on multiple matches and deduplicate cell variants', async t => {
  const h = await hostHarness(t);
  const file_path = 'hits.xlsx';
  const range = 'Sheet1!A1:B1';
  await writeFile(join(h.directory, file_path), makeXlsx({ cachedB1: '55' }));
  for (const find of ['5', { text: '5', field: 'value' }, { regex: '5', normalize: true }]) {
    const result = await h.call('read', { query: readQuery(file_path, { range, find }) });
    assert.equal(result.isError, false, JSON.stringify(result.error));
    assertDocioRead(result.value);
    assert.equal(result.value.lines.length, 1);
    const [hit] = result.value.lines;
    assert.equal(hit.cell, 'A1');
    assert.deepEqual(hit.matches, [{ cell: 'A1', field: 'value' }, { cell: 'B1', field: 'value' }]);
    assert.match(result.content[0].text, /\(A1(?: value)?, B1(?: value)?\)/);
    for (const matches of [[hit.matches[0]], [hit.matches[0], hit.matches[0]], [...hit.matches].reverse()]) {
      const invalid = structuredClone(result.value);
      invalid.lines[0].matches = matches;
      assert.throws(() => assertDocioRead(invalid));
    }
  }
});
