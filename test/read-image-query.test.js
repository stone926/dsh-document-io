import assert from 'node:assert/strict';
import test from 'node:test';
import { readdir, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import sharp from 'sharp';
import { validateJsonSchemaValue } from '@deepseek-ai/dsh-tools';
import { assertDocioRead, readBaseSchema } from '../dist/contracts.js';
import { hostHarness, makePdf, makePptx, makeXlsx } from './host-document-fixture.js';

const imageCount = content => content.filter(block => block.type === 'image').length;
const basenameOf = value => value.replaceAll('\\', '/').split('/').pop();

async function countFiles(root) {
  let entries;
  try {
    entries = await readdir(root, { withFileTypes: true });
  } catch (error) {
    if (error.code === 'ENOENT') return 0;
    throw error;
  }
  let count = 0;
  for (const entry of entries) {
    count += entry.isDirectory() ? await countFiles(join(root, entry.name)) : 1;
  }
  return count;
}

function assertOnlyImageBranch(value) {
  assert.equal(readBaseSchema.oneOf.filter(branch => !validateJsonSchemaValue(branch, value).length).length, 1);
  assertDocioRead(value);
}

test('read_image accepts only query and dpi and points legacy arguments at the query', async t => {
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'a.pdf'), await makePdf(['One', 'Two']));
  for (const [args, pattern] of [
    [{ file_path: 'a.pdf', pages: '1' }, /"file_path" is not a declared argument.*query/u],
    [{ query: 'a.pdf | pages 1', pages: '1' }, /"pages" is not a declared argument.*query/u],
    [{ query: 'a.pdf | pages 1', range: 'A1:B2' }, /"range" is not a declared argument.*query/u],
    [{ query: 'a.pdf | pages 1', resume: 'token' }, /read_image has no resume/u],
    [{ query: 'a.pdf | pages 1', limit: 2 }, /"limit" is not a declared argument/u],
  ]) {
    const result = await h.call('read_image', args);
    assert.equal(result.isError, true, JSON.stringify(args));
    assert.equal(result.error.info.code, 'INVALID_ARGS');
    assert.match(result.error.message, pattern);
  }

  const empty = await h.call('read_image', { query: '   ' });
  assert.equal(empty.isError, true);
  assert.match(empty.error.message, /query must be a non-empty string/u);

  const badDpi = await h.call('read_image', { query: 'a.pdf | pages 1', dpi: 601 });
  assert.equal(badDpi.isError, true);
  assert.equal(badDpi.error.info.code, 'INVALID_ARGS');
  assert.match(badDpi.error.message, /dpi must be an integer from 24 to 600/u);
  const floatDpi = await h.call('read_image', { query: 'a.pdf | pages 1', dpi: 72.5 });
  assert.equal(floatDpi.isError, true);
  assert.equal(floatDpi.error.info.code, 'INVALID_ARGS');

  for (const [query, pattern] of [
    ['a.pdf | recalc', /read_image does not support recalc/u],
    ['a.pdf | hidden', /read_image does not support hidden/u],
    ['a.pdf | outline', /read_image does not support outline/u],
    ['a.pdf | lines 1', /read_image does not support lines/u],
    ['a.pdf | rg One', /read_image does not support rg/u],
  ]) {
    const result = await h.call('read_image', { query });
    assert.equal(result.isError, true, query);
    assert.equal(result.error.info.code, 'INVALID_ARGS');
    assert.match(result.error.message, pattern);
  }

  const tool = h.ctx.tools.get('read_image', h.agent);
  assert.deepEqual(Object.keys(tool.parameters.properties).sort(), ['dpi', 'query']);
  assert.deepEqual(tool.parameters.required, ['query']);
  assert.equal(tool.parameters.additionalProperties, false);
  assert.equal(tool.isConcurrencySafe({ query: 'a.pdf | pages 1' }), false);
  const present = tool.presentCall({ query: 'a.pdf | pages 1', dpi: 96 });
  assert.match(present.title, /a\.pdf \| pages 1/u);
  assert.match(present.title, /96 DPI/u);
});

test('read_image(query, dpi) renders one page and preserves the single-page result shape', async t => {
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'doc.pdf'), await makePdf(['One', 'Two', 'Three']));
  const single = await h.call('read_image', { query: 'doc.pdf | pages 2', dpi: 96 });
  assert.equal(single.isError, false, JSON.stringify(single.error));
  assert.equal(single.value.kind, 'docio-image');
  assert.equal(single.value.images.length, 1);
  assert.equal(single.value.images[0].label.index, 2);
  assert.equal(single.value.unitTotal, 3);
  assert.equal(single.value.dpi, 96);
  assert.equal(single.value.sources, undefined);
  assert.equal(basenameOf(single.value.source.displayPath), 'doc.pdf');
  assert.equal(single.value.root, 'docio://doc.pdf');
  assert.equal(single.content.length, 2);
  assert.match(single.content[0].text, /<path>[^\n]*doc\.pdf<\/path>/u);
  assert.match(single.content[0].text,
    /pdf page 2 of 3, rendered page, \d+x\d+ px at 96 DPI; docio:\/\/doc\.pdf\/versions\/\d+\/pages\/2\)/u);
  assert.equal(single.meta.docio.kind, 'docio-image');
  assert.equal(single.meta.docio.imageCount, 1);
  assertOnlyImageBranch(single.value);

  const atDefault = await h.call('read_image', { query: 'doc.pdf | pages 2' });
  assert.equal(atDefault.isError, false, JSON.stringify(atDefault.error));
  assert.equal(atDefault.value.dpi, 144);
  const low = await h.call('read_image', { query: 'doc.pdf | pages 2', dpi: 40 });
  assert.equal(low.isError, false, JSON.stringify(low.error));
  assert.ok(low.value.images[0].image.width < single.value.images[0].image.width);

  const missing = await h.call('read_image', { query: 'doc.pdf | pages 9' });
  assert.equal(missing.isError, true);
  assert.equal(missing.error.info.code, 'DOCUMENT_PAGE_OUT_OF_RANGE');
  assert.match(missing.error.message, /Page must be from 1 to 3/u);
});

test('explicit branches and globs produce one ordered batch in query order', async t => {
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'a.pdf'), await makePdf(['A1', 'A2']));
  await writeFile(join(h.directory, 'b.pdf'), await makePdf(['B1', 'B2', 'B3']));

  const repeated = await h.call('read_image', { query: 'a.pdf | pages 2; a.pdf | pages 1', dpi: 72 });
  assert.equal(repeated.isError, false, JSON.stringify(repeated.error));
  assert.deepEqual(repeated.value.images.map(item => item.label.index), [2, 1]);
  assert.equal(repeated.value.sources, undefined);
  assert.equal(repeated.value.unitTotal, 2);
  assert.equal(repeated.value.dpi, 72);
  assert.equal(imageCount(repeated.content), 2);
  assert.equal(repeated.content.length, 5);
  assert.match(repeated.content[0].text, /pdf rendered 2 of 2 pages/u);
  assert.match(repeated.content[1].text, /\(page 2; pages\/2\)/u);
  assert.match(repeated.content[3].text, /\(page 1; pages\/1\)/u);
  assert.match(repeated.value.images[0].resourceUri, /\/pages\/2\/image\.png$/u);
  assert.match(repeated.value.images[1].resourceUri, /\/pages\/1\/image\.png$/u);
  assertOnlyImageBranch(repeated.value);

  const glob = await h.call('read_image', { query: '*.pdf | pages 1' });
  assert.equal(glob.isError, false, JSON.stringify(glob.error));
  assert.equal(glob.value.images.length, 2);
  assert.deepEqual(glob.value.images.map(item => item.label.index), [1, 1]);
  assert.deepEqual(glob.value.sources.map(source => basenameOf(source.displayPath)), ['a.pdf', 'b.pdf']);
  assert.equal(glob.value.source.displayPath, glob.value.sources[0].displayPath);
  assert.match(glob.content[0].text, /<path>[^\n]*a\.pdf;[^\n]*b\.pdf<\/path>/u);
  assert.match(glob.meta.path, /a\.pdf;[^\n]*b\.pdf/u);
  assert.equal(glob.meta.docio.sources.length, 2);
  assert.match(glob.value.images[0].resourceUri, /a\.pdf\/(?:versions\/\d+\/)?pages\/1\/image\.png$/u);
  assert.match(glob.value.images[1].resourceUri, /b\.pdf\/(?:versions\/\d+\/)?pages\/1\/image\.png$/u);
  assertOnlyImageBranch(glob.value);

  const ordered = await h.call('read_image', { query: 'b.pdf | pages 2; a.pdf | pages 1' });
  assert.equal(ordered.isError, false, JSON.stringify(ordered.error));
  assert.deepEqual(ordered.value.images.map(item => item.label.index), [2, 1]);
  assert.deepEqual(ordered.value.sources.map(source => basenameOf(source.displayPath)), ['b.pdf', 'a.pdf']);
  assert.equal(basenameOf(ordered.value.source.displayPath), 'b.pdf');
  assert.match(ordered.content[0].text, /<path>[^\n]*b\.pdf;[^\n]*a\.pdf<\/path>/u);
  assert.equal(imageCount(ordered.content), 2);
  assert.equal(ordered.content.length, 5);
  assert.match(ordered.content[1].text, /pdf page 2 of 3/u);
  assert.match(ordered.content[1].text, /docio:\/\/b\.pdf\/versions\/\d+\/pages\/2/u);
  assert.match(ordered.content[3].text, /pdf page 1 of 2/u);
  assert.match(ordered.content[3].text, /docio:\/\/a\.pdf\/versions\/\d+\/pages\/1/u);
  assert.match(ordered.meta.path, /b\.pdf;[^\n]*a\.pdf/u);
  assert.deepEqual(ordered.meta.docio.sources.map(source => basenameOf(source.displayPath)), ['b.pdf', 'a.pdf']);
  assertOnlyImageBranch(ordered.value);
});

test('read_image filters excluded matches before batching and renders brace literals and sequences', async t => {
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'a.pdf'), await makePdf(['A1', 'A2']));
  await writeFile(join(h.directory, 'b.pdf'), await makePdf(['B1', 'B2']));
  await writeFile(join(h.directory, 'draft.pdf'), await makePdf(['Draft']));
  await writeFile(join(h.directory, '{file}1.pdf'), await makePdf(['Braced']));
  await writeFile(join(h.directory, 'page-01.pdf'), await makePdf(['P1']));
  await writeFile(join(h.directory, 'page-02.pdf'), await makePdf(['P2']));

  const filtered = await h.call('read_image', { query: '*.pdf !draft*.pdf | pages 1' });
  assert.equal(filtered.isError, false, JSON.stringify(filtered.error));
  assert.deepEqual(filtered.value.sources.map(source => basenameOf(source.displayPath)), [
    'a.pdf', 'b.pdf', 'page-01.pdf', 'page-02.pdf', '{file}1.pdf',
  ]);
  assert.equal(filtered.value.images.length, 5);
  assert.equal(imageCount(filtered.content), 5);
  assert.doesNotMatch(filtered.content[0].text, /draft\.pdf/u);
  assertOnlyImageBranch(filtered.value);

  const sequence = await h.call('read_image', { query: 'page-{01..02}.pdf | pages 1' });
  assert.equal(sequence.isError, false, JSON.stringify(sequence.error));
  assert.deepEqual(sequence.value.sources.map(source => basenameOf(source.displayPath)), ['page-01.pdf', 'page-02.pdf']);
  assert.equal(sequence.value.images.length, 2);
  assertOnlyImageBranch(sequence.value);

  const literalBrace = await h.call('read_image', { query: '{file}1.pdf | pages 1' });
  assert.equal(literalBrace.isError, false, JSON.stringify(literalBrace.error));
  assert.equal(literalBrace.value.source.displayPath.endsWith('{file}1.pdf'), true);
  assert.equal(literalBrace.value.images.length, 1);
  assertOnlyImageBranch(literalBrace.value);

  const literalWithExclusion = await h.call('read_image', { query: 'a.pdf !draft.pdf | pages 1' });
  assert.equal(literalWithExclusion.isError, false, JSON.stringify(literalWithExclusion.error));
  assert.equal(literalWithExclusion.value.source.displayPath.endsWith('a.pdf'), true);
  assert.equal(imageCount(literalWithExclusion.content), 1);
  assertOnlyImageBranch(literalWithExclusion.value);

  const allExcluded = await h.call('read_image', { query: '*.pdf !*.pdf | pages 1' });
  assert.equal(allExcluded.isError, true);
  assert.equal(allExcluded.error.info.code, 'DOCUMENT_NO_MATCHING_FILES');
  const literalExcluded = await h.call('read_image', { query: 'a.pdf !a.pdf | pages 1' });
  assert.equal(literalExcluded.isError, true);
  assert.equal(literalExcluded.error.info.code, 'DOCUMENT_NO_MATCHING_FILES');
  const onlyExclusion = await h.call('read_image', { query: '!*.pdf' });
  assert.equal(onlyExclusion.isError, true);
  assert.equal(onlyExclusion.error.info.code, 'INVALID_ARGS');

  const quoted = await h.call('read_image', { query: "'*.pdf' | pages 1" });
  assert.equal(quoted.isError, true);
  assert.match(quoted.error.message, /Quoted wildcard characters are literal/u);
});

test('program images use one ordered overview across sources and keep panel addresses', async t => {
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'a.pdf'), await makePdf(['A1', 'A2']));
  await writeFile(join(h.directory, 'b.pdf'), await makePdf(['B1', 'B2']));
  const native = await h.call('read_image', { query: 'a.pdf | pages 1; b.pdf | pages 2', dpi: 72 });
  assert.equal(native.isError, false, JSON.stringify(native.error));
  const overview = await h.programCall('read_image', { query: 'a.pdf | pages 1; b.pdf | pages 2', dpi: 72 });
  assert.equal(overview.isError, false, JSON.stringify(overview.error));
  assert.equal(overview.value.images.length, 1);
  assert.equal(overview.value.images[0].label.evidence, 'overview');
  assert.equal(overview.value.dpi, undefined);
  assert.equal(imageCount(overview.content), 1);
  assert.match(overview.content[0].text, /\(Overview: 2 panels in reading order/u);
  assert.equal(overview.value.sources.length, 2);
  assert.deepEqual(overview.value.panels.map(panel => panel.resourceUri), native.value.images.map(item => item.resourceUri));
  assert.match(overview.value.panels[0].caption, /a\.pdf · Page 1$/u);
  assert.match(overview.value.panels[1].caption, /b\.pdf · Page 2$/u);
  assertOnlyImageBranch(overview.value);

  const sameSource = await h.programCall('read_image', { query: 'a.pdf | pages 2; a.pdf | pages 1' });
  assert.equal(sameSource.isError, false, JSON.stringify(sameSource.error));
  assert.deepEqual(sameSource.value.panels.map(panel => panel.caption), ['Page 2', 'Page 1']);
  assert.equal(sameSource.value.sources, undefined);
  assert.equal(sameSource.value.images[0].label.evidence, 'overview');
  assertOnlyImageBranch(sameSource.value);
});

test('Excel range selections, hidden slides and docio containers render through the query path', async t => {
  const slidePng = await sharp({ create: { width: 64, height: 36, channels: 3, background: '#aaccee' } }).png().toBuffer();
  const sheetPng = await sharp({ create: { width: 80, height: 40, channels: 3, background: '#eebb44' } }).png().toBuffer();
  const sheetPngB = await sharp({ create: { width: 80, height: 32, channels: 3, background: '#eebb44' } }).png().toBuffer();
  const provider = {
    generation: 'image-query-1',
    async convert() { throw new Error('unexpected conversion'); },
    async renderImages(request, signal) {
      await request.source.read(signal, 10 * 1024 * 1024);
      if (request.extension === 'pptx') {
        const pages = request.pages ?? [1, 2, 3];
        return { dpi: request.dpi, pageCount: 3, missingFonts: [], images: pages.map(page => ({ page, png: slidePng, width: 64, height: 36 })) };
      }
      if (request.sheet && request.range) {
        return { dpi: request.dpi, pageCount: 2, missingFonts: [], images: [{ sheet: request.sheet, range: request.range, png: sheetPng, width: 80, height: 40 }] };
      }
      if (request.sheet === 'Sheet1') {
        return { dpi: request.dpi, pageCount: 2, missingFonts: [], images: [
          { sheet: 'Sheet1', range: 'A1:H20', png: sheetPng, width: 80, height: 40 },
          { sheet: 'Sheet1', range: 'A21:H40', png: sheetPngB, width: 80, height: 32 },
        ] };
      }
      if (request.sheet === 'Hidden') {
        return { dpi: request.dpi, pageCount: 2, missingFonts: [], images: [{ sheet: 'Hidden', range: 'A1:B2', png: sheetPng, width: 80, height: 40 }] };
      }
      return { dpi: request.dpi, pageCount: 2, missingFonts: [], images: [
        { sheet: 'Sheet1', range: 'A1:B1', png: sheetPng, width: 80, height: 40 },
        { sheet: 'Sheet2', range: 'A1:A1', png: sheetPng, width: 80, height: 32 },
      ] };
    },
  };
  const h = await hostHarness(t, { provider });
  await writeFile(join(h.directory, 'deck.pptx'), makePptx([
    { text: 'Slide 1' }, { text: 'Hidden slide', hidden: true }, { text: 'Slide 3' },
  ]));
  await writeFile(join(h.directory, 'book.xlsx'), makeXlsx({ hiddenSheet: true }));

  const area = await h.call('read_image', { query: "book.xlsx | range 'Sheet1'!A1:B1", dpi: 122 });
  assert.equal(area.isError, false, JSON.stringify(area.error));
  assert.equal(area.value.images.length, 1);
  assert.equal(area.value.images[0].label.sheet, 'Sheet1');
  assert.equal(area.value.images[0].label.range, 'A1:B1');
  assert.equal(area.value.unitTotal, 1);
  assert.equal(area.value.dpi, 122);

  const regions = await h.call('read_image', { query: 'book.xlsx | range Sheet1!A1:B1 Hidden!A1:A2' });
  assert.equal(regions.isError, false, JSON.stringify(regions.error));
  assert.deepEqual(regions.value.images.map(item => item.label.sheet), ['Sheet1', 'Hidden']);
  assert.deepEqual(regions.value.images.map(item => item.label.range), ['A1:B1', 'A1:A2']);

  const hiddenSheets = await h.call('read_image', { query: 'book.xlsx | range *' });
  assert.equal(hiddenSheets.isError, false, JSON.stringify(hiddenSheets.error));
  assert.deepEqual(hiddenSheets.value.images.map(item => item.label.sheet), ['Sheet1', 'Sheet1', 'Hidden']);

  const scoped = await h.call('read_image', { query: 'docio://book.xlsx/sheets/1 | range A1:B1', dpi: 122 });
  assert.equal(scoped.isError, false, JSON.stringify(scoped.error));
  assert.equal(scoped.value.images[0].label.sheet, 'Sheet1');
  assert.equal(scoped.value.images[0].label.range, 'A1:B1');
  assert.equal(scoped.value.images[0].resourceUri, area.value.images[0].resourceUri);

  const hiddenSlide = await h.call('read_image', { query: 'deck.pptx | pages 2' });
  assert.equal(hiddenSlide.isError, false, JSON.stringify(hiddenSlide.error));
  assert.equal(hiddenSlide.value.images.length, 1);
  assert.equal(hiddenSlide.value.images[0].label.index, 2);
  assert.equal(hiddenSlide.value.images[0].label.unitKind, 'slide');
});

test('a failing or over-limit branch rejects the whole batch before saving any attachment', async t => {
  const h = await hostHarness(t, { attachmentConfig: { maxImagesPerMessage: 2 } });
  await writeFile(join(h.directory, 'a.pdf'), await makePdf(['A1', 'A2', 'A3']));
  await writeFile(join(h.directory, 'b.pdf'), await makePdf(['B1', 'B2']));
  const attachmentRoot = join(h.directory, 'attachments');
  const before = await countFiles(attachmentRoot);

  const over = await h.call('read_image', { query: 'a.pdf | pages 1-2; b.pdf | pages 1' });
  assert.equal(over.isError, true);
  assert.equal(over.error.info.code, 'DOCUMENT_TOO_LARGE');
  assert.match(over.error.message, /Selected 3 pages, exceeding the 2-image limit/u);
  assert.equal(await countFiles(attachmentRoot), before, 'over-limit batch must not save attachments');

  const missing = await h.call('read_image', { query: 'a.pdf | pages 1; missing.pdf | pages 1' });
  assert.equal(missing.isError, true);
  assert.equal(missing.error.info.code, 'DOCUMENT_SOURCE_NOT_FOUND');
  assert.equal(await countFiles(attachmentRoot), before, 'missing literal must not save attachments');

  const outOfRange = await h.call('read_image', { query: 'a.pdf | pages 1; a.pdf | pages 99' });
  assert.equal(outOfRange.isError, true);
  assert.equal(outOfRange.error.info.code, 'DOCUMENT_PAGE_OUT_OF_RANGE');
  assert.equal(await countFiles(attachmentRoot), before, 'a later failing branch must not save earlier images');

  const unmatched = await h.call('read_image', { query: '*.nothing | pages 1' });
  assert.equal(unmatched.isError, true);
  assert.equal(unmatched.error.info.code, 'DOCUMENT_NO_MATCHING_FILES');
  assert.match(unmatched.error.message, /\*\.nothing/u);

  const partialGlob = await h.call('read_image', { query: 'a.pdf | pages 1; nope*.pdf | pages 1' });
  assert.equal(partialGlob.isError, true);
  assert.equal(partialGlob.error.info.code, 'DOCUMENT_NO_MATCHING_FILES');
  assert.match(partialGlob.error.message, /nope\*\.pdf/u);
  assert.equal(await countFiles(attachmentRoot), before, 'an unmatched pattern rejects the whole batch');

  const small = await h.call('read_image', { query: 'a.pdf | pages 1; b.pdf | pages 2' });
  assert.equal(small.isError, false, JSON.stringify(small.error));
  assert.equal(small.value.images.length, 2);
  assert.ok(await countFiles(attachmentRoot) > before, 'a valid batch stores its attachments only after every check');
});

test('content-layer URIs stay text-only and docio text leaves map to their sibling image', async t => {
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'doc.pdf'), await makePdf(['One', 'Two']));
  // Reading the file registers its docio mount alias for absolute resource URIs.
  const first = await h.call('read', { query: 'doc.pdf | pages 1' });
  assert.equal(first.isError, false, JSON.stringify(first.error));

  const hidden = await h.call('read_image', { query: 'docio://doc.pdf/hidden | pages 1' });
  assert.equal(hidden.isError, true);
  assert.equal(hidden.error.info.code, 'INVALID_ARGS');
  assert.match(hidden.error.message, /hidden\/ is a text content view and cannot be rendered as an image/u);
  assert.match(hidden.error.message, /"query":"docio:\/\/doc\.pdf \| pages 1"/u);

  const all = await h.call('read_image', { query: 'docio://doc.pdf/all' });
  assert.equal(all.isError, true);
  assert.match(all.error.message, /all\/ is a text content view/u);

  const history = await h.call('read_image', { query: 'docio://doc.pdf/versions' });
  assert.equal(history.isError, true);
  assert.equal(history.error.info.code, 'INVALID_ARGS');
  assert.match(history.error.message, /Version history cannot be rendered as an image/u);
  assert.match(history.error.message, /"query":"docio:\/\/doc\.pdf\/versions"/u);

  const textLeaf = await h.call('read_image', { query: 'docio://doc.pdf/versions/1/pages/1/reading.txt' });
  assert.equal(textLeaf.isError, false, JSON.stringify(textLeaf.error));
  assert.equal(textLeaf.value.images.length, 1);
  assert.equal(textLeaf.value.images[0].label.index, 1);
  assert.match(textLeaf.value.images[0].resourceUri, /\/versions\/1\/pages\/1\/image\.png$/u);

  const container = await h.call('read_image', { query: 'docio://doc.pdf/versions/1/pages/2' });
  assert.equal(container.isError, false, JSON.stringify(container.error));
  assert.equal(container.value.images[0].label.index, 2);
  const direct = await h.call('read_image', { query: 'docio://doc.pdf/versions/1/pages/2/image.png' });
  assert.equal(direct.isError, false, JSON.stringify(direct.error));
  assert.equal(direct.value.images[0].resourceUri, container.value.images[0].resourceUri);

  const conflict = await h.call('read_image', { query: 'docio://doc.pdf/versions/1/pages/1/reading.txt | pages 2' });
  assert.equal(conflict.isError, true);
  assert.equal(conflict.error.info.code, 'INVALID_ARGS');
  assert.match(conflict.error.message, /pages cannot be combined with a leaf URI/u);
  assert.match(conflict.error.message, /"query":"docio:\/\/doc\.pdf\/versions\/1 \| pages 2"/u);

  const rangeConflict = await h.call('read_image', { query: 'docio://doc.pdf/versions/1/pages/1/reading.txt | range A1:B2' });
  assert.equal(rangeConflict.isError, true);
  assert.match(rangeConflict.error.message, /range cannot be combined with a leaf URI/u);

  const textOnly = await h.call('read_image', { query: 'docio://doc.pdf/index.txt' });
  assert.equal(textOnly.isError, true);
  assert.equal(textOnly.error.info.code, 'INVALID_ARGS');
  assert.match(textOnly.error.message, /is a text resource, not an image/u);
});

test('ordinary image files use the host reader and cannot mix with rendered pages', async t => {
  const h = await hostHarness(t);
  const png = await sharp({ create: { width: 32, height: 24, channels: 4, background: { r: 20, g: 120, b: 220, alpha: 1 } } }).png().toBuffer();
  await writeFile(join(h.directory, 'photo.png'), png);
  await writeFile(join(h.directory, 'doc.pdf'), await makePdf(['One', 'Two']));

  const plain = await h.call('read_image', { query: 'photo.png' });
  assert.equal(plain.isError, false, JSON.stringify(plain.error));
  assert.match(plain.value.path, /photo\.png$/u);
  assert.equal(plain.value.image.mediaType, 'image/png');
  assert.match(plain.content[0].text, /<path>[^\n]*photo\.png<\/path>/u);
  assert.equal(imageCount(plain.content), 1);

  const withPage = await h.call('read_image', { query: 'photo.png | pages 1' });
  assert.equal(withPage.isError, false, JSON.stringify(withPage.error));
  assert.equal(withPage.value.image.mediaType, 'image/png');

  const badPage = await h.call('read_image', { query: 'photo.png | pages 2' });
  assert.equal(badPage.isError, true);
  assert.equal(badPage.error.info.code, 'DOCUMENT_PAGE_OUT_OF_RANGE');
  assert.match(badPage.error.message, /Page must be from 1 to 1/u);

  const badRange = await h.call('read_image', { query: 'photo.png | range Sheet1' });
  assert.equal(badRange.isError, true);
  assert.equal(badRange.error.info.code, 'INVALID_ARGS');
  assert.match(badRange.error.message, /range applies only to XLS and XLSX workbooks/u);

  const mixed = await h.call('read_image', { query: 'photo.png; doc.pdf | pages 1' });
  assert.equal(mixed.isError, true);
  assert.equal(mixed.error.info.code, 'INVALID_ARGS');
  assert.match(mixed.error.message, /cannot combine an ordinary image file with rendered document images/u);

  const several = await h.call('read_image', { query: 'photo.png; photo.png' });
  assert.equal(several.isError, true);
  assert.equal(several.error.info.code, 'INVALID_ARGS');
  assert.match(several.error.message, /cannot deliver several ordinary image files/u);
});

test('glob page rendering clips each source to its available pages before budgeting', async t => {
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'one.pdf'), await makePdf(['Only page']));
  await writeFile(join(h.directory, 'two.pdf'), await makePdf(['First page', 'Second page']));
  const result = await h.call('read_image', { query: '*.pdf | pages 1-4' });
  assert.equal(result.isError, false, JSON.stringify(result.error));
  assert.equal(result.value.images.length, 3);
  assert.equal(imageCount(result.content), 3);
  assert.deepEqual(result.value.images.map(item => item.label.index), [1, 1, 2]);
  assert.match(result.content[0].text, /one\.pdf; [^\n]*two\.pdf/u);

  await rm(join(h.directory, 'one.pdf'));
  await writeFile(join(h.directory, 'three.pdf'), await makePdf(['One', 'Two', 'Three']));
  const outside = await h.call('read_image', { query: '*.pdf | pages 3' });
  assert.equal(outside.isError, true);
  assert.equal(outside.error.info.code, 'DOCUMENT_PAGE_OUT_OF_RANGE');
  assert.match(outside.error.message, /Page must be from 1 to 2/u);
});
