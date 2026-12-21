import assert from 'node:assert/strict';
import { rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import test from 'node:test';
import { resolveAdapterCaps } from '../dist/config.js';
import { DocumentService } from '../dist/document-service.js';
import { exportArgumentsSchema, readArgumentsSchema } from '../dist/contracts.js';
import { parseImageQueryArgs } from '../dist/host/query-image.js';
import { compileQuery } from '../dist/query/compile.js';
import {
  EXPORT_PARAMETER_DESCRIPTIONS, IMAGE_PARAMETER_DESCRIPTIONS, READ_PARAMETER_DESCRIPTIONS,
  READ_TOOL_DESCRIPTION, SYSTEM_PROMPT_GUIDANCE,
} from '../dist/presentation/guidance.js';
import { DOCUMENT_EXTENSIONS } from '../dist/host/source.js';
import { renderNavigation } from '../dist/presentation/navigation.js';
import { planOutline } from '../dist/presentation/outline.js';
import { planSearch } from '../dist/presentation/search.js';
import { renderText } from '../dist/presentation/text.js';
import { buildPresentationIndex } from '../dist/resource-index.js';
import { planWindow } from '../dist/presentation/window.js';
import { isMetaRoute, isResourceRoute, parseResourceUri, resourceUri } from '../dist/resource-uri.js';
import { validateExportOptions } from '../dist/export/plan.js';
import { strToU8, zipSync } from 'fflate';
import { memorySource } from './core-facts-fixtures.js';
import { pdfDocumentBytes } from './pdf-native-fixture.js';
import { docx } from './word-docx-fixture.js';
import { workspaceTemporary } from './workspace-temporary.js';
import { hostHarness, makePdf } from './host-document-fixture.js';

function makeXlsx(sheets) {
  const rels = sheets.map((_, i) =>
    `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`,
  ).join('');
  const overrides = sheets.map((_, i) =>
    `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`,
  ).join('');
  const entries = {
    '[Content_Types].xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
      + overrides + '</Types>',
    ),
    '_rels/.rels': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
      + '</Relationships>',
    ),
    'xl/workbook.xml': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
      + '<sheets>'
      + sheets.map((s, i) => `<sheet name="${s.name}" sheetId="${i + 1}"${s.state ? ` state="${s.state}"` : ''} r:id="rId${i + 1}"/>`).join('')
      + '</sheets></workbook>',
    ),
    'xl/_rels/workbook.xml.rels': strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`,
    ),
  };
  for (let i = 0; i < sheets.length; i++) {
    const cellsXml = sheets[i].cells.map(c =>
      typeof c.value === 'number'
        ? `<c r="${c.address}"><v>${c.value}</v></c>`
        : `<c r="${c.address}" t="inlineStr"><is><t>${c.value}</t></is></c>`,
    ).join('');
    entries[`xl/worksheets/sheet${i + 1}.xml`] = strToU8(
      '<?xml version="1.0" encoding="UTF-8"?>'
      + `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">${cellsXml}</row></sheetData></worksheet>`,
    );
  }
  return Buffer.from(zipSync(entries));
}

async function createService(t, config = {}) {
  const workspace = await workspaceTemporary('docio-vrs-');
  const service = new DocumentService(config, { workspace });
  t.after(async () => {
    await service.close();
    await rm(workspace, { recursive: true, force: true });
  });
  return service;
}

function assertReadingIndex(text) {
  const headings = [...text.matchAll(/^\[([^\]]+)\]/gmu)].map(match => match[1]);
  assert.deepEqual(headings, ['Summary', 'Units', 'Sub-resources']);
  assert.doesNotMatch(text, /\.json\b|meta\//u);
}

test('read advertises every supported document extension without front-loading navigation', () => {
  const words = new Set(READ_TOOL_DESCRIPTION.toLowerCase().split(/[^a-z0-9]+/u));
  for (const ext of DOCUMENT_EXTENSIONS) assert.ok(words.has(ext.slice(1)), ext);
  assert.ok(words.has('text'));
  const intro = SYSTEM_PROMPT_GUIDANCE + READ_TOOL_DESCRIPTION;
  assert.doesNotMatch(intro, /raw\.json|\.txt|versions|embedded|repeats|\bNext\b/iu);
  assert.ok(intro.length < 500);
  assert.match(SYSTEM_PROMPT_GUIDANCE, /\bread for text, read_image for images, export for files/u);
  assert.match(SYSTEM_PROMPT_GUIDANCE, /Quote spaces and operators with '\.\.\.'/u);
  assert.match(SYSTEM_PROMPT_GUIDANCE, /Group with \(A; B\)/u);
  for (const descriptions of [READ_PARAMETER_DESCRIPTIONS, IMAGE_PARAMETER_DESCRIPTIONS, EXPORT_PARAMETER_DESCRIPTIONS]) {
    assert.ok(Object.values(descriptions).every(text => !text.endsWith('.')));
  }
  assert.deepEqual(Object.keys(readArgumentsSchema.properties).sort(), ['limit', 'query', 'resume']);
  assert.deepEqual(Object.keys(exportArgumentsSchema.properties).sort(), ['assets', 'dpi', 'evidence', 'format', 'output', 'query']);
  assert.deepEqual(Object.keys(readArgumentsSchema.properties).sort(), Object.keys(READ_PARAMETER_DESCRIPTIONS).sort());
  assert.deepEqual(Object.keys(IMAGE_PARAMETER_DESCRIPTIONS).sort(), ['dpi', 'query']);
  assert.deepEqual(Object.keys(EXPORT_PARAMETER_DESCRIPTIONS).sort(), Object.keys(exportArgumentsSchema.properties).sort());
  assert.deepEqual(readArgumentsSchema.oneOf.map(branch => branch.required), [['query'], ['resume']]);
  assert.deepEqual(exportArgumentsSchema.required, ['query', 'format']);
  assert.equal(readArgumentsSchema.additionalProperties, false);
  assert.equal(exportArgumentsSchema.additionalProperties, false);
});

test('URI normalization handles repeated slashes, mount punctuation and default container leaves', () => {
  const collapsed = parseResourceUri('docio://a.pdf//pages//2//image.png');
  assert.equal(collapsed.mount, 'a.pdf');
  assert.equal(collapsed.route, 'pages/2/image.png');
  assert.equal(collapsed.nodeLevel, 'C');
  assert.equal(collapsed.canonicalUri, 'docio://a.pdf/pages/2/image.png');

  const unencoded = parseResourceUri('docio://合同 (终版).docx/reading.txt');
  assert.equal(unencoded.mount, '合同 (终版).docx');
  assert.equal(unencoded.route, 'reading.txt');
  assert.equal(unencoded.canonicalUri, 'docio://合同%20%28终版%29.docx/reading.txt');

  const pageB = parseResourceUri('docio://a.pdf/pages/3');
  assert.equal(pageB.nodeLevel, 'B');
  assert.equal(pageB.route, 'pages/3/reading.txt');
  assert.equal(pageB.imageRoute, 'pages/3/image.png');

  const pageBImg = parseResourceUri('docio://a.pdf/pages/3', { preferImage: true });
  assert.equal(pageBImg.route, 'pages/3/image.png');
  assert.equal(pageBImg.canonicalUri, 'docio://a.pdf/pages/3/image.png');

  assert.equal(parseResourceUri('docio://book.xlsx/sheets/2').route, 'sheets/2/reading.txt');
  assert.equal(parseResourceUri('docio://book.xlsx/sheets/2', { preferImage: true }).route, 'sheets/2/image.png');
  assert.equal(parseResourceUri('docio://book.xlsx/sheets/2/ranges/A1:D10').route, 'sheets/2/ranges/A1:D10/reading.txt');
  assert.equal(parseResourceUri('docio://spec.docx/tables/1').route, 'tables/1/reading.txt');
  assert.equal(parseResourceUri('docio://spec.docx/equations/2').route, 'equations/2/latex.txt');
  assert.equal(parseResourceUri('docio://spec.docx/figures/1').route, 'figures/1/image.png');

  assert.throws(
    () => parseResourceUri('docio://a/embedded/b/embedded/c/embedded/d/embedded/e/embedded/f/reading.txt', { maxEmbeddedDepth: 4 }),
    { code: 'DOCUMENT_INVALID_URI', message: /exceeds the configured limit of 4/u },
  );
});

test('invalid selectors and URIs are rejected with actionable query guidance', async t => {
  const h = await hostHarness(t, { sessionId: 'vrs-selectors', prefix: 'vrs-selectors-' });
  await writeFile(join(h.directory, 'report.pdf'), await makePdf(['One', 'Two']));
  const registered = await h.call('read', { query: 'report.pdf | pages 1' });
  assert.equal(registered.isError, false, JSON.stringify(registered.error));

  const leaf = await h.call('read', { query: 'docio://report.pdf/versions/1/pages/2/reading.txt | pages 5' });
  assert.equal(leaf.isError, true);
  assert.equal(leaf.error.info.code, 'INVALID_ARGS');
  assert.match(leaf.error.message, /pages cannot be combined with a leaf URI/u);
  assert.match(leaf.error.message, /use the selector on the document root/u);

  const imageLeaf = await h.call('read_image', { query: 'docio://report.pdf/versions/1/pages/2/reading.txt | pages 5' });
  assert.equal(imageLeaf.isError, true);
  assert.equal(imageLeaf.error.info.code, 'INVALID_ARGS');
  assert.match(imageLeaf.error.message, /pages cannot be combined with a leaf URI/u);
  assert.match(imageLeaf.error.message, /"query":"docio:\/\/report\.pdf\/versions\/1 \| pages 5"/u);

  const badAlias = await h.call('read', { query: "'docio://报告 #1.pptx/slides/1/reading.txt'" });
  assert.equal(badAlias.isError, true);
  assert.equal(badAlias.error.info.code, 'INVALID_ARGS');
  assert.match(badAlias.error.message, /"#" and "\?"/u);
  assert.ok(badAlias.error.message.includes('docio://报告%20%231.pptx/slides/1/reading.txt'));

  const child = parseResourceUri('docio://deck.pptx/versions/2/embedded/Forecast.xlsx');
  assert.equal(child.canonicalUri, 'docio://deck.pptx/embedded/Forecast.xlsx');
  assert.equal(child.version, undefined);
  assert.equal(parseResourceUri(child.rootUri + '/versions/3').version, 3);
  assert.equal(parseResourceUri('docio://book.xlsx/sheets/Budget/ranges/A1-D10').route, 'sheets/Budget/ranges/A1:D10/reading.txt');
  assert.equal(parseResourceUri('docio://book.xlsx/sheets/Q1%20Sales', { preferImage: true }).route, 'sheets/Q1%20Sales/image.png');
  assert.throws(() => parseResourceUri('docio://book.xlsx/sheets/%2e%2e'), /worksheet name/);
  assert.throws(() => parseResourceUri('docio://book.xlsx/sheets/A%2FB'), /worksheet name/);
});

test('three-tier addressing matrix unlocks selectors and dpi on Level A roots for read, read_image and export', () => {
  const caps = resolveAdapterCaps({});

  const versionPages = compileQuery('docio://report.pdf/versions/1 | pages 1-3', { tool: 'read_image', caps });
  assert.deepEqual(versionPages.branches[0].pages, [{ start: 1, end: 3 }]);
  assert.equal(parseImageQueryArgs({ query: versionPages.query, dpi: 300 }).dpi, 300);

  const embeddedSheet = compileQuery("docio://deck.pptx/embedded/Model.xlsx | range 'Budget'!A1:C5", { tool: 'read', caps });
  assert.deepEqual(embeddedSheet.branches[0].rangeReferences, [{ sheet: 'Budget', range: 'A1:C5' }]);

  const recalcRead = compileQuery('book.xlsx | recalc | range Model', { tool: 'read', caps });
  assert.equal(recalcRead.branches[0].recalc, true);
  assert.deepEqual(recalcRead.branches[0].rangeReferences, [{ sheet: 'Model' }]);

  const unitImage = compileQuery('docio://report.pdf/pages/2', { tool: 'read_image', caps });
  assert.equal(unitImage.branches[0].pages, undefined);
  assert.equal(parseImageQueryArgs({ query: unitImage.query, dpi: 200 }).dpi, 200);

  const leafDpi = compileQuery('docio://report.pdf/pages/2/image.png', { tool: 'read_image', caps });
  assert.equal(parseImageQueryArgs({ query: leafDpi.query, dpi: 300 }).dpi, 300);

  const exportRoot = compileQuery('docio://deck.pptx/embedded/Model.xlsx | range Budget', { tool: 'export', caps, format: 'csv' });
  assert.deepEqual(exportRoot.branches[0].rangeReferences, [{ sheet: 'Budget' }]);

  const exportRootOptions = validateExportOptions({
    format: 'csv',
    range: 'Budget',
    isResourceUri: true,
    nodeLevel: 'A',
    rootUri: 'docio://deck.pptx/embedded/Model.xlsx',
    sourceFormat: 'xlsx',
  });
  assert.equal(exportRootOptions.format, 'csv');

  assert.throws(
    () => validateExportOptions({
      format: 'text',
      pages: '2',
      isResourceUri: true,
      nodeLevel: 'C',
      rootUri: 'docio://report.pdf/versions/1',
      sourceFormat: 'pdf',
    }),
    err => err.code === 'INVALID_ARGS'
      && err.message.includes('pages cannot be combined with a leaf URI')
      && err.message.includes('Try export {"query":"docio://report.pdf/versions/1 | pages 2","format":"text"}'),
  );
});

test('PDF reading navigation separates the index and issues from the report and source map', async t => {
  const service = await createService(t);
  const source = memorySource('paper.pdf', pdfDocumentBytes([['First page heading', 'Alpha paragraph'], ['Second page content', 'Beta paragraph']]));
  const candidate = await service.readResource({ source, format: 'pdf', modelRead: true });
  const planned = planWindow(candidate, { targetBytes: 16384, maxBytes: 51200 });
  const rendered = renderText(planned);
  assert.match(rendered, /\(Explore: index\.txt\)/u);
  assert.match(rendered, /\(Base docio:\/\/paper\.pdf\/versions\/1 · pdf/u);

  const jumped = await service.readResource({ source, format: 'pdf', resourceUri: candidate.root, offset: 3, limit: 2, modelRead: true });
  const jumpedFull = renderText(planWindow(jumped, { targetBytes: 16384, maxBytes: 51200 }));
  assert.match(jumpedFull, /\(Base docio:\/\/paper\.pdf\/versions\/1 · pdf · 2 pages\)/u);
  assert.match(jumpedFull, /\(Explore: index\.txt\)/u);
  const jumpedCompact = renderText(planWindow(jumped, { targetBytes: 16384, maxBytes: 51200, discloseDocument: false }));
  assert.doesNotMatch(jumpedCompact, /\(pdf document|\(Explore:/u);
  assert.ok(jumpedCompact.includes('Next: {"file_path":"docio://paper.pdf/versions/1/reading.txt","lines":"5-"}'));

  const frozen = await service.readNavigation({ source, format: 'pdf', modelRead: true });
  const outline = renderNavigation(await planOutline(frozen, { offset: 1, targetBytes: 16384, maxBytes: 51200 }));
  assert.match(outline, /\(Explore: index\.txt\)/u);

  const search = renderNavigation(await planSearch(frozen, { offset: 1, pattern: 'Beta', targetBytes: 16384, maxBytes: 51200 }));
  assert.doesNotMatch(search, /\(Explore: index\.txt\)/u);

  const index = await service.readResource({ source, format: 'pdf', resourceUri: `${candidate.root}/index.txt` });
  const indexText = index.lines.map(l => l.text).join('\n');
  assertReadingIndex(indexText);
  assert.match(indexText, /^\[Summary\] PDF document \| 2 physical pages/u);
  assert.match(indexText, /pages\/1 · root lines/u);
  assert.match(indexText, /pages\/2 · root lines/u);

  const issues = await service.readResource({ source, format: 'pdf', resourceUri: `${candidate.root}/issues.txt` });
  assert.equal(issues.lines[0].text, '[Actionable Gaps]');

  const diagnostics = await service.readResource({ source, format: 'pdf', resourceUri: `${candidate.root}/meta/report.json` });
  const parsedDiag = JSON.parse(diagnostics.lines.map(l => l.text).join('\n'));
  assert.equal(parsedDiag.diagnostics.pages.length, 2);

  const sourceMap = await service.readResource({ source, format: 'pdf', resourceUri: `${candidate.root}/meta/source-map.json` });
  const parsedMap = JSON.parse(sourceMap.lines.map(l => l.text).join('\n'));
  assert.ok(Array.isArray(parsedMap.entries));
  assert.ok(parsedMap.entries.length >= 4);
  for (let i = 1; i < parsedMap.entries.length; i++) {
    assert.ok(parsedMap.entries[i].lines[0] >= parsedMap.entries[i - 1].lines[0]);
  }
});

test('workbook indexes expose named sheet ranges and ordinal bindings report reordering', async t => {
  const service = await createService(t);
  const v1 = makeXlsx([
    { name: 'Summary', cells: [{ address: 'A1', value: 'Total' }, { address: 'B1', value: 100 }] },
    { name: 'Q3 Revenue', state: 'hidden', cells: [{ address: 'A1', value: 'Rev' }, { address: 'B1', value: 42 }] },
  ]);
  const source = memorySource('financials.xlsx', v1);
  const first = await service.readResource({ source, format: 'xlsx', modelRead: true });
  const renderedFirst = renderText(planWindow(first, { targetBytes: 16384, maxBytes: 51200 }));
  assert.match(renderedFirst, /\(Explore: index\.txt \[1 unread\/hidden\]\)/u);

  const index = await service.readResource({ source, format: 'xlsx', resourceUri: 'docio://financials.xlsx/index.txt' });
  const indexText = index.lines.map(l => l.text).join('\n');
  assertReadingIndex(indexText);
  assert.match(indexText, /\[Summary\] XLSX · 2 sheets · 1 hidden/u);
  assert.match(indexText, /sheets\/1 "Summary" · .*root lines/u);
  assert.match(indexText, /sheets\/2 "Q3 Revenue" · hidden · unexpanded/u);

  const sheet2 = await service.readResource({ source, format: 'xlsx', resourceUri: 'docio://financials.xlsx/sheets/2' });
  const named = await service.readResource({ source, format: 'xlsx', resourceUri: 'docio://financials.xlsx/sheets/Q3%20Revenue' });
  assert.equal(named.route, 'sheets/2/reading.txt');
  assert.equal(sheet2.part.index, 2);
  assert.equal(sheet2.part.label, 'Q3 Revenue');

  const audit = await service.readResource({ source, format: 'xlsx', resourceUri: 'docio://financials.xlsx/meta/sheets/2/report.json' });
  const auditJson = JSON.parse(audit.lines.map(l => l.text).join('\n'));
  assert.equal(auditJson.workbook.sheets[0].name, 'Q3 Revenue');

  const v2 = makeXlsx([
    { name: 'Cover', cells: [{ address: 'A1', value: 'Intro' }] },
    { name: 'Summary', cells: [{ address: 'A1', value: 'Total' }, { address: 'B1', value: 120 }] },
    { name: 'Q3 Revenue', cells: [{ address: 'A1', value: 'Rev' }, { address: 'B1', value: 55 }] },
  ]);
  source.replace(v2);
  const reordered = await service.readResource({ source, format: 'xlsx', resourceUri: 'docio://financials.xlsx/sheets/2/reading.txt', modelRead: true });
  assert.ok(reordered.sheetReorderedNote);
  assert.match(reordered.sheetReorderedNote, /Sheet 2 is now "Summary" \(was "Q3 Revenue" in version 1\)/u);
  const reorderedText = renderText(planWindow(reordered, { targetBytes: 16384, maxBytes: 51200 }));
  assert.match(reorderedText, /\(Note: Sheet 2 is now "Summary" \(was "Q3 Revenue" in version 1\)/u);
});

test('presentation index falls back to first non-marker body line when a slide has no heading placeholder', () => {
  const index = buildPresentationIndex(
    'pptx',
    { pages: { '1': {}, '2': {} }, pictures: [] },
    {
      type: 'text',
      lines: ['[Slide 1]', 'Opening body line', '[Slide 2]', '[figure slides/2/figures/1/image.png]'],
      blocks: [
        { startLine: 1, endLine: 2, label: 'text', locations: [{ page: 1 }] },
        { startLine: 3, endLine: 4, label: 'picture', locations: [{ page: 2 }] },
      ],
      units: { kind: 'slide', total: 2, spans: [{ unit: 1, startLine: 1, endLine: 2 }, { unit: 2, startLine: 3, endLine: 4 }] },
      references: [],
      alerts: [],
    },
    [],
    route => `docio://deck.pptx/${route}`,
    false,
  );
  const text = index.lines.join('\n');
  assertReadingIndex(text);
  assert.match(text, /- slides\/1: "Opening body line" · root lines 1-2/u);
  assert.match(text, /- slides\/2 · root lines 3-4/u);
  assert.doesNotMatch(text, /: \|/u);
});

test('Word headings have reading ranges and the object inventory lives under meta/objects', async t => {
  const service = await createService(t);
  const bytes = docx(
    '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>1. Definitions</w:t></w:r></w:p>'
    + '<w:p><w:r><w:t>Scope details here.</w:t></w:r></w:p>'
    + '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>2. Pricing</w:t></w:r></w:p>'
    + '<w:p><w:r><w:t>Fee schedule details.</w:t></w:r></w:p>',
    {
      styles: '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>',
    },
  );
  const source = memorySource('contract.docx', bytes);
  await service.readResource({ source, format: 'docx', modelRead: true });
  const index = await service.readResource({ source, format: 'docx', resourceUri: 'docio://contract.docx/index.txt' });
  const indexText = index.lines.map(l => l.text).join('\n');
  assertReadingIndex(indexText);
  assert.match(indexText, /^\[Summary\] DOCX · \d+ body lines/u);
  assert.match(indexText, /1\. Definitions — lines \d+-\d+/u);
  assert.match(indexText, /2\. Pricing — lines \d+-\d+/u);
  assert.doesNotMatch(indexText, /objects\/index\.txt/u);

  const objectsIndex = await service.readResource({ source, format: 'docx', resourceUri: 'docio://contract.docx/meta/objects/index.txt' });
  const objectsText = objectsIndex.lines.map(l => l.text).join('\n');
  assert.match(objectsText, /body\/paragraphs\/1\/record\.json/u);

  const diag = await service.readResource({ source, format: 'docx', resourceUri: 'docio://contract.docx/meta/report.json' });
  const diagJson = JSON.parse(diag.lines.map(l => l.text).join('\n'));
  assert.ok(diagJson.coverage);
});

test('Word root Explore surfaces external stories and layout/index.txt when visual objects are present', async t => {
  const service = await createService(t);
  const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGPgEpEDAABoAD1UCKP3AAAAAElFTkSuQmCC', 'base64');
  const bytes = docx(
    '<w:p><w:r><w:t>Body text</w:t></w:r></w:p>'
    + '<w:p><w:r><w:drawing><a:blipFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:blip r:embed="rImg"/></a:blipFill></w:drawing></w:r></w:p>'
    + '<w:sectPr><w:headerReference w:type="default" r:id="rHdr"/></w:sectPr>',
    {
      extra: {
        'word/media/pic.png': png,
        'word/header1.xml': '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Header note</w:t></w:r></w:p></w:hdr>',
      },
      rels: [
        ['rImg', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image', 'media/pic.png'],
        ['rHdr', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header', 'header1.xml'],
      ],
    },
  );
  const source = memorySource('visual-header.docx', bytes);
  const candidate = await service.readResource({ source, format: 'docx', modelRead: true });
  const rendered = renderText(planWindow(candidate, { targetBytes: 16384, maxBytes: 51200 }));
  assert.match(rendered, /\(Explore: index\.txt \[1 external story\]; layout \[page images\]\)/u);
});

test('reading containers expand to canonical leaves and reject unscoped evidence', () => {
  const mount = 'docio://sample.docx/versions/3/';
  for (const [path, leaf] of [
    ['figures/1', 'image.png'], ['tables/1', 'reading.txt'], ['equations/3', 'latex.txt'],
    ['stories/footnotes/4', 'reading.txt'], ['stories/headers/2/tables/3', 'reading.txt'],
    ['embedded', 'index.txt'], ['media', 'index.txt'],
    ['slides/1/embedded', 'index.txt'], ['pages/2/figures', 'index.txt'], ['layout', 'index.txt'],
    ['sections/5', 'reading.txt'], ['binary/fields', 'index.txt'], ['binary/fields/2', 'reading.txt'],
    ['sheets/Q3/charts/1', 'reading.txt'], ['recalculated/sheets/Q3/ranges/A1:B2', 'reading.txt'],
  ]) {
    for (const root of [mount, 'docio://sample.docx/']) {
      const parsed = parseResourceUri(root + path + '/');
      assert.equal(parsed.canonicalUri, root + path + '/' + leaf);
      assert.equal(parsed.nodeLevel, 'B');
      assert.equal(isMetaRoute(parsed.route), false);
    }
  }
  for (const route of ['equations/1', 'stories/textboxes/2/equations/1']) {
    assert.equal(parseResourceUri(mount + route).route, route + '/latex.txt');
    assert.equal(parseResourceUri(mount + route, { preferImage: true }).route, route + '/image.png');
  }
  for (const route of ['meta/ir.json', 'meta/source-map.json', 'meta/report.json',
    'meta/objects/body/paragraphs/1/record.json', 'meta/objects/binary/fields/1/record.json',
    'meta/objects/headers/2/tables/1/cells/r1c2/source.xml', 'meta/layout/pages/1/native.txt',
    'recalculated/meta/sheets/1/ranges/A1:B2/report.json', 'meta/sheets/Sales/cells/C3.json']) {
    const parsed = parseResourceUri(mount + route);
    assert.equal(parsed.route, route);
    assert.ok(isMetaRoute(route));
  }
  for (const path of ['data.json', 'source-map.json', 'provenance.json', 'structure.json', 'audit.json',
    'slides/1/media/index.txt', 'slides/1/media/1/original.mp4', 'tables/1/grid.txt', 'sheets/1/grid.txt', 'sheets/1/ranges/A1:B2/grid.txt', 'slides/1/tables/2/grid.txt',
    'binary/reading.txt', 'binary/index.txt', 'binary/figures/1/image.png', 'binary/meta/objects/body/paragraphs/1/record.json',
    'diagnostics.json', 'meta/diagnostics.json', 'body/reading.txt', 'body/tables/1/reading.txt',
    'objects/index.txt', 'headers/2/reading.txt', 'review/changes.json', 'tables/1/table.html',
    'tables/1/data.json', 'sheets/1/cells/A1.json', 'slides/2/diagnostics.json', 'embedded-documents/index.txt']) {
    assert.throws(() => parseResourceUri(mount + path), { code: 'DOCUMENT_INVALID_URI' }, path);
  }
});

test('worksheet routes accept only canonical audit and reading leaves and safe names', () => {
  for (const route of [
    'meta/sheets/Quarter%20%231/ranges/A1:B2/source-map.json', 'sheets/Plan/figures/1/image.png',
    'sheets/Q1/ranges/A1:B2/charts/3/reading.txt', 'recalculated/meta/sheets/1/figures/2/record.json',
  ]) assert.equal(isResourceRoute(route), true, route);
  for (const route of [
    'sheets/%2F/reading.txt', 'sheets/%5c/reading.txt', 'sheets/%/reading.txt', 'sheets/%2e%2e/reading.txt',
    'sheets/Plan/report.json', 'meta/sheets/Q1/charts/1/reading.txt', 'sheets/Plan/figures/1/record.json',
    'meta/sheets/Plan/figures/1/image.png', 'sheets/Plan/ranges/A1:B2/cells/A1.json',
  ]) assert.equal(isResourceRoute(route), false, route);
});

test('child versions remain independent and nesting limits include children after versions', () => {
  const path = 'docio://a.pptx/versions/7/embedded/a.docx/versions/5/embedded/child.xlsx';
  const child = parseResourceUri(path);
  assert.equal(child.mount, 'a.pptx/embedded/a.docx/embedded/child.xlsx');
  assert.equal(child.version, undefined);
  assert.equal(parseResourceUri(path + '/versions/9/sheets/A').version, 9);
  assert.throws(() => parseResourceUri(path, { maxEmbeddedDepth: 1 }), /nesting depth/);
  assert.throws(() => parseResourceUri(path.replace('/7/', '/0/')), /version/);
});

test('sheet name resolution pins a canonical ordinal on reads, audit and export', async t => {
  const service = await createService(t);
  const name = 'Q1 #财务';
  const source = memorySource('sheets.xlsx', makeXlsx([name, '1', '2025'].map((name, index) => ({
    name, cells: [{ address: 'A1', value: 30 + index }, { address: 'B1', value: 40 + index }],
  }))));
  const args = { source, format: 'xlsx' };
  const root = (await service.readResource(args)).root + '/';
  const read = path => service.readResource({ ...args, resourceUri: root + path });
  const encoded = encodeURIComponent(name);
  const range = await read(`sheets/${encoded}/ranges/A1-B1`);
  assert.equal(range.route, 'sheets/1/ranges/A1:B1/reading.txt');
  assert.match(range.resourceUri, /\/sheets\/1\/ranges\/A1:B1\/reading\.txt$/);
  assert.match((await read('sheets/1')).sheetReorderedNote, /named "1".*sheets\/2/);
  assert.equal((await read('sheets/2025')).route, 'sheets/3/reading.txt');
  const cell = await read(`meta/sheets/${encoded}/cells/A1.json`);
  assert.equal(cell.route, 'meta/sheets/1/cells/A1.json');
  const report = await read(`meta/sheets/${encoded}/ranges/A1:B1/report.json`);
  assert.equal(JSON.parse(report.lines.map(line => line.text).join('\n')).workbook.selection.sheet, name);
  const exported = await service.exportResource({ ...args, resourceUri: root + `meta/sheets/${encoded}/ranges/A1-B1/ir.json`, exportFormat: 'json' });
  assert.equal(JSON.parse(exported.mainFiles[0].data).selection.sheet, name);
  await assert.rejects(read('sheets/unknown'), /index\.txt/);
});

test('Word reading, review and form navigation retain business values and isolate evidence', async t => {
  const service = await createService(t);
  const body = '<w:p><w:bookmarkStart w:id="1" w:name="Intro"/><w:r><w:t>Heading</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>'
    + '<w:sdt><w:sdtPr><w:alias w:val="Status"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Pending</w:t></w:r></w:p></w:sdtContent></w:sdt>'
    + '<w:p><w:del w:id="2" w:author="Ada"><w:r><w:delText>Old price</w:delText></w:r></w:del>'
    + '<w:ins w:id="3" w:author="Ben"><w:r><w:t>New price</w:t></w:r></w:ins></w:p>';
  const args = { source: memorySource('review.docx', docx(body)), format: 'docx' };
  const reading = await service.readResource(args);
  const read = async path => (await service.readResource({ ...args, resourceUri: reading.root + '/' + path })).lines.map(l => l.text).join('\n');
  assert.equal(reading.explore[0].route, 'forms.txt');
  assert.ok(reading.explore.every(item => !item.summary?.includes('outline')), 'a bookmark is independent of heading styles');
  assert.match(reading.facts.hiddenSummary ?? '', /deleted revision|tracked insertion/);
  assert.ok(reading.explore.some(item => item.route === 'forms.txt'));
  const index = await read('index.txt');
  assertReadingIndex(index);
  assert.match(index, /Hidden & revisions .*· hidden/u);
  assert.match(await read('forms.txt'), /Pending/);
  assert.match(await read('bookmarks.txt'), /Intro/);
  const hiddenOnly = await read('hidden/reading.txt');
  assert.match(hiddenOnly, /del.*Ada.*Old price/);
  const allContent = await read('all/reading.txt');
  assert.match(allContent, /Old price/);
  assert.match(allContent, /New price/);
  assert.equal(JSON.parse(await read('meta/report.json')).source.format, 'docx');
});
