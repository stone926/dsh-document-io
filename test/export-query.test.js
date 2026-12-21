import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdir, mkdtemp, readdir, readFile, rm, stat, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { PDFDocument } from '@cantoo/pdf-lib';
import { validateJsonSchemaValue } from '@deepseek-ai/dsh-tools';
import { exportArgumentsSchema, exportSchema } from '../dist/contracts.js';
import { hostHarness, makePdf, makeXlsx } from './host-document-fixture.js';
import { docx } from './word-docx-fixture.js';

const createHost = (t, options = {}) => hostHarness(t, { sessionId: 'export-query-session', prefix: 'dsh-export-query-', ...options });

const HEADING = (level, text) => `<w:p><w:pPr><w:pStyle w:val="Heading${level}"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const PARA = text => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

const reportDocx = () => docx(
  HEADING(1, 'Report Title')
  + PARA('First paragraph body.')
  + HEADING(2, 'Second Section')
  + PARA('Closing paragraph body.'),
);

const simpleDocx = text => docx(PARA(text));

const hiddenDocx = () => docx(
  '<w:p><w:r><w:t>Public clause</w:t></w:r>'
  + '<w:r><w:rPr><w:vanish/></w:rPr><w:t>Vanish secret</w:t></w:r></w:p>'
  + '<w:p><w:del w:id="2" w:author="Ada"><w:r><w:delText>Deleted clause</w:delText></w:r></w:del></w:p>',
);

const readText = async path => readFile(path, 'utf8');
const exists = async path => stat(path).then(() => true, () => false);
const assertSchema = value => assert.deepEqual(validateJsonSchemaValue(exportSchema, value), []);

async function assertFailure(call, code, pattern) {
  const result = await call;
  assert.equal(result.isError, true, `expected failure, got ${JSON.stringify(result.value)}`);
  if (code) assert.equal(result.error.info.code, code, result.error.message);
  if (pattern) assert.match(result.error.message, pattern);
  return result;
}

test('export: single literal query exports text and markdown; legacy arguments are rejected', async t => {
  const h = await createHost(t);
  await writeFile(join(h.directory, 'report.docx'), reportDocx());

  // Argument schema only declares query/format/output/dpi/assets/evidence.
  assert.deepEqual(exportArgumentsSchema.required, ['query', 'format']);
  assert.ok(validateJsonSchemaValue(exportArgumentsSchema, { query: 'report.docx', format: 'text', file_path: 'report.docx' }).length > 0);

  const text = await h.call('export', { query: 'report.docx', format: 'text', output: 'out/report.txt' });
  assert.equal(text.isError, false, JSON.stringify(text.error));
  assertSchema(text.value);
  assert.equal(text.value.delivery, 'file');
  assert.equal(text.value.source.displayPath.endsWith('report.docx'), true);
  const textBody = await readText(join(h.directory, 'out/report.txt'));
  assert.match(textBody, /Report Title/);
  assert.match(textBody, /First paragraph body\./);
  assert.match(text.content[0].text, /Exported text/);
  assert.match(text.content[0].text, /report\.txt/);

  const markdown = await h.call('export', { query: 'report.docx', format: 'markdown', output: 'out/report.md' });
  assert.equal(markdown.isError, false, JSON.stringify(markdown.error));
  assertSchema(markdown.value);
  assert.equal(markdown.value.delivery, 'file');
  const markdownBody = await readText(join(h.directory, 'out/report.md'));
  assert.match(markdownBody, /^# Report Title$/m);
  assert.match(markdownBody, /^## Second Section$/m);
  assert.match(markdownBody, /Closing paragraph body\./);

  // Omitted output keeps the existing managed single-file behavior.
  const managed = await h.call('export', { query: 'report.docx', format: 'text' });
  assert.equal(managed.isError, false, JSON.stringify(managed.error));
  assertSchema(managed.value);
  assert.equal(managed.value.delivery, 'file');
  assert.match(managed.value.file.path.replaceAll('\\', '/'), /\.agents\/docio\/export\/report-.*\.txt$/);
  assert.ok(await exists(managed.value.file.path));

  // presentCall is query based.
  const definition = h.ctx.tools.get('export', h.agent);
  assert.equal(definition.isConcurrencySafe({}), false);
  assert.equal(definition.presentCall({ query: 'report.docx', format: 'text' }).title, 'Export report.docx as text');
  assert.match(definition.presentCall({ query: 'report.docx | pages 1', format: 'pdf', output: 'out/' }).title, /pages 1.*→ out\//);

  // Legacy fields point at query stages instead of silently being ignored.
  for (const legacy of [
    { file_path: 'report.docx', format: 'markdown' },
    { query: 'report.docx', format: 'markdown', pages: '1' },
    { query: 'report.docx', format: 'markdown', range: 'Sheet1' },
    { query: 'report.docx', format: 'markdown', content: 'all' },
    { query: 'report.docx', format: 'markdown', recalculate: true },
    { query: 'report.docx', format: 'markdown', view: 'outline' },
  ]) {
    const result = await assertFailure(h.call('export', legacy), 'INVALID_ARGS', /query|declared/i);
    assert.equal(result.error.info.code, 'INVALID_ARGS');
  }
  const unknown = await assertFailure(h.call('export', { query: 'report.docx', format: 'markdown', detail: true }), 'INVALID_ARGS', /not a declared/);
  assert.match(unknown.error.message, /query, format, output, dpi, assets and evidence/);

  // Unknown format and non-PNG dpi stay rejected before touching the filesystem.
  await assertFailure(h.call('export', { query: 'report.docx', format: 'source' }), 'INVALID_ARGS', /original/);
  await assertFailure(h.call('export', { query: 'report.docx', format: 'text', dpi: 144 }), 'INVALID_ARGS', /dpi applies only to png/);
  await assertFailure(h.call('export', { query: '', format: 'text' }), 'INVALID_ARGS', /non-empty/);
  // Syntax errors are reported with the query position.
  await assertFailure(h.call('export', { query: 'report.docx | ', format: 'text' }), 'INVALID_ARGS', /Invalid query at/);

  // Missing literal sources and unmatched glob expressions reject the call without creating output.
  await assertFailure(h.call('export', { query: 'missing.docx', format: 'text', output: 'missing.txt' }),
    'DOCUMENT_SOURCE_NOT_FOUND', /missing\.docx/);
  assert.equal(await exists(join(h.directory, 'missing.txt')), false);
  await assertFailure(h.call('export', { query: '*.pdf', format: 'text', output: 'no-match' }),
    'DOCUMENT_NO_MATCHING_FILES', /\*\.pdf/);
  assert.equal(await exists(join(h.directory, 'no-match')), false);

  // A docio:// literal is a single exact source and keeps its resource address.
  const read = await h.call('read', { query: 'report.docx' });
  assert.equal(read.isError, false, JSON.stringify(read.error));
  const uri = await h.call('export', { query: 'docio://report.docx/reading.txt', format: 'text', output: 'uri/report.txt' });
  assert.equal(uri.isError, false, JSON.stringify(uri.error));
  assertSchema(uri.value);
  assert.equal(uri.value.delivery, 'file');
  assert.match(await readText(join(h.directory, 'uri', 'report.txt')), /Report Title/);
});

test('export: brace, glob and multi-branch queries deliver ordered batch entries and a root manifest', async t => {
  const h = await createHost(t);
  await writeFile(join(h.directory, 'a.docx'), simpleDocx('Alpha content'));
  await writeFile(join(h.directory, 'b.docx'), simpleDocx('Beta content'));

  const batch = await h.call('export', { query: '{a,b}.docx', format: 'text', output: 'bundle' });
  assert.equal(batch.isError, false, JSON.stringify(batch.error));
  assertSchema(batch.value);
  assert.equal(batch.value.delivery, 'batch');
  assert.equal(batch.value.batch.count, 2);
  assert.equal(batch.value.batch.directory, join(h.directory, 'bundle'));
  assert.equal(batch.value.batch.manifestPath, join(h.directory, 'bundle', 'manifest.json'));
  assert.deepEqual(await readdir(join(h.directory, 'bundle')).then(names => names.sort()), ['0001-a', '0002-b', 'manifest.json']);
  assert.deepEqual(batch.value.batch.tasks.map(task => task.entry), ['0001-a', '0002-b']);
  assert.deepEqual(batch.value.batch.tasks.map(task => task.index), [1, 2]);
  assert.match(batch.content[0].text, /Exported text batch · 2 tasks/);
  assert.match(batch.content[0].text, /Manifest: .*manifest\.json/);
  assert.match(await readText(join(h.directory, 'bundle', '0001-a', 'a.txt')), /Alpha content/);
  assert.match(await readText(join(h.directory, 'bundle', '0002-b', 'b.txt')), /Beta content/);

  const manifest = JSON.parse(await readText(join(h.directory, 'bundle', 'manifest.json')));
  assert.equal(manifest.kind, 'docio-export-batch');
  assert.equal(manifest.schemaVersion, 1);
  assert.equal(manifest.query, '{a,b}.docx');
  assert.equal(manifest.format, 'text');
  assert.equal(manifest.directory, batch.value.batch.directory);
  assert.equal(manifest.count, 2);
  assert.deepEqual(manifest.tasks.map(task => task.entry), ['0001-a', '0002-b']);
  const first = manifest.tasks[0];
  assert.equal(first.index, 1);
  assert.ok(first.source.id.length > 0);
  assert.match(first.source.path, /a\.docx$/);
  assert.match(first.source.displayPath, /a\.docx$/);
  assert.match(first.source.queryPath, /a\.docx$/);
  assert.equal(first.source.format, 'docx');
  assert.equal(typeof first.source.version, 'number');
  assert.equal(typeof first.source.hostVersion, 'string');
  assert.deepEqual(first.presentation, { content: 'visible', recalc: false, outline: false });
  assert.ok(first.selection.length > 0);
  assert.deepEqual(first.mainFiles, ['a.txt']);
  assert.deepEqual(first.files, ['a.txt']);
  assert.equal(first.status, 'complete');
  assert.deepEqual(first.options, { assets: false, evidence: false });

  // Glob ordering is code-point sorted regardless of creation order.
  const glob = await h.call('export', { query: '*.docx', format: 'text', output: 'glob' });
  assert.equal(glob.isError, false, JSON.stringify(glob.error));
  assert.deepEqual(glob.value.batch.tasks.map(task => task.entry), ['0001-a', '0002-b']);

  // Explicit same-file branches stay separate tasks with distinct presentations.
  await writeFile(join(h.directory, 'multi.docx'), reportDocx());
  const branches = await h.call('export', { query: 'multi.docx | (outline; all)', format: 'markdown', output: 'branches' });
  assert.equal(branches.isError, false, JSON.stringify(branches.error));
  assertSchema(branches.value);
  assert.equal(branches.value.batch.count, 2);
  assert.deepEqual(branches.value.batch.tasks.map(task => task.entry), ['0001-multi', '0002-multi']);
  const branchManifest = JSON.parse(await readText(join(h.directory, 'branches', 'manifest.json')));
  assert.equal(branchManifest.tasks[0].presentation.outline, true);
  assert.equal(branchManifest.tasks[0].presentation.content, 'visible');
  assert.equal(branchManifest.tasks[1].presentation.outline, false);
  assert.equal(branchManifest.tasks[1].presentation.content, 'all');
  assert.match(await readText(join(h.directory, 'branches', '0001-multi', 'multi.md')), /^# Report Title$/m);
  assert.match(await readText(join(h.directory, 'branches', '0002-multi', 'multi.md')), /First paragraph body\./);

  // Omitted output creates a fresh managed batch directory under .agents/docio/export.
  const managed = await h.call('export', { query: 'a.docx b.docx', format: 'text' });
  assert.equal(managed.isError, false, JSON.stringify(managed.error));
  assert.equal(managed.value.delivery, 'batch');
  assert.ok(managed.value.batch.directory.startsWith(join(h.directory, '.agents', 'docio', 'export')));
  assert.ok(await exists(managed.value.batch.manifestPath));
  assert.equal(managed.value.batch.count, 2);
});

test('export: exclusions filter batch sources and all-excluded queries fail without publishing', async t => {
  const h = await createHost(t);
  for (const name of ['report-a.docx', 'report-b.docx', 'report-draft.docx', 'other.docx']) {
    await writeFile(join(h.directory, name), simpleDocx(name));
  }

  const filtered = await h.call('export', {
    query: 'report-*.docx !report-draft*.docx',
    format: 'text',
    output: 'filtered',
  });
  assert.equal(filtered.isError, false, JSON.stringify(filtered.error));
  assertSchema(filtered.value);
  assert.equal(filtered.value.delivery, 'batch');
  assert.equal(filtered.value.batch.count, 2);
  assert.deepEqual(filtered.value.batch.tasks.map(task => task.entry), ['0001-report-a', '0002-report-b']);
  assert.deepEqual(
    await readdir(join(h.directory, 'filtered')).then(names => names.sort()),
    ['0001-report-a', '0002-report-b', 'manifest.json'],
  );
  assert.match(await readText(join(h.directory, 'filtered', '0001-report-a', 'report-a.txt')), /report-a\.docx/);
  assert.match(await readText(join(h.directory, 'filtered', '0002-report-b', 'report-b.txt')), /report-b\.docx/);
  const manifest = JSON.parse(await readText(join(h.directory, 'filtered', 'manifest.json')));
  assert.equal(manifest.query, 'report-*.docx !report-draft*.docx');
  assert.deepEqual(manifest.tasks.map(task => task.entry), ['0001-report-a', '0002-report-b']);
  assert.ok(manifest.tasks.every(task => !task.source.displayPath.includes('draft')));
  const single = await h.call('export', {
    query: 'report-a.docx !report-draft.docx',
    format: 'text',
    output: 'single-report.txt',
  });
  assert.equal(single.isError, false, JSON.stringify(single.error));
  assert.equal(single.value.delivery, 'file');
  assert.equal(single.value.source.displayPath.endsWith('report-a.docx'), true);

  const scoped = await h.call('export', {
    query: '(report-*.docx !report-draft*.docx; report-draft.docx)',
    format: 'text',
    output: 'scoped',
  });
  assert.equal(scoped.isError, false, JSON.stringify(scoped.error));
  assert.equal(scoped.value.batch.count, 3);
  assert.deepEqual(scoped.value.batch.tasks.map(task => task.entry), ['0001-report-a', '0002-report-b', '0003-report-draft']);

  const allPattern = await assertFailure(
    h.call('export', { query: '*.docx !*.docx', format: 'text', output: 'none-pattern' }),
    'DOCUMENT_NO_MATCHING_FILES',
    /No files matched the source expression/,
  );
  assert.equal(await exists(join(h.directory, 'none-pattern')), false);
  assert.ok(allPattern.error.message.includes('*.docx'));
  await assertFailure(
    h.call('export', { query: 'report-a.docx !report-a.docx', format: 'text', output: 'none-literal' }),
    'DOCUMENT_NO_MATCHING_FILES',
    /No files matched the query/,
  );
  await assertFailure(
    h.call('export', { query: '!*.docx', format: 'text', output: 'none-only' }),
    'INVALID_ARGS',
    /exclusion needs at least one positive path expression/i,
  );
  await assertFailure(
    h.call('export', { query: "'report-*.docx'", format: 'text', output: 'none-quoted' }),
    'DOCUMENT_SOURCE_NOT_FOUND',
    /Quoted wildcard characters are literal/u,
  );
});

test('export: multi-area ranges and range * become separate CSV tasks', async t => {
  const h = await createHost(t);
  await writeFile(join(h.directory, 'book.xlsx'), makeXlsx());

  const areas = await h.call('export', {
    query: 'book.xlsx | all | range Sheet1!A1:B1 Sheet2!A1',
    format: 'csv',
    output: 'cells',
  });
  assert.equal(areas.isError, false, JSON.stringify(areas.error));
  assertSchema(areas.value);
  assert.equal(areas.value.delivery, 'batch');
  assert.equal(areas.value.batch.count, 2);
  assert.deepEqual(areas.value.batch.tasks.map(task => task.entry), ['0001-book', '0002-book']);
  assert.equal(areas.value.batch.tasks[0].mainFile, 'book.csv');
  assert.match(await readText(join(h.directory, 'cells', '0001-book', 'book.csv')), /5,=A1\*4/);
  assert.match(await readText(join(h.directory, 'cells', '0002-book', 'book.csv')), /99/);
  const areaManifest = JSON.parse(await readText(join(h.directory, 'cells', 'manifest.json')));
  assert.deepEqual(areaManifest.tasks.map(task => task.presentation.range), ['Sheet1!A1:B1', 'Sheet2!A1']);
  assert.deepEqual(areaManifest.tasks.map(task => task.selection).length, 2);
  assert.ok(areaManifest.tasks.every(task => task.presentation.content === 'all'));

  // range * enumerates every worksheet (including a hidden/row-hidden second sheet) as its own task.
  const everySheet = await h.call('export', {
    query: 'book.xlsx | all | range *',
    format: 'csv',
    output: 'sheets',
  });
  assert.equal(everySheet.isError, false, JSON.stringify(everySheet.error));
  assertSchema(everySheet.value);
  assert.equal(everySheet.value.batch.count, 2);
  assert.deepEqual(everySheet.value.batch.tasks.map(task => task.entry), ['0001-book', '0002-book']);
  const sheetManifest = JSON.parse(await readText(join(h.directory, 'sheets', 'manifest.json')));
  assert.deepEqual(sheetManifest.tasks.map(task => task.presentation.range), ['Sheet1', 'Sheet2']);
  assert.match(await readText(join(h.directory, 'sheets', '0001-book', 'book.csv')), /5,=A1\*4/);
  assert.match(await readText(join(h.directory, 'sheets', '0002-book', 'book.csv')), /99/);

  // A partially matched query still rejects the whole batch when one glob pattern is empty.
  const partialMiss = await h.call('export', { query: 'book.xlsx *.png', format: 'text', output: 'partial-miss' });
  assert.equal(partialMiss.isError, true);
  assert.equal(partialMiss.error.info.code, 'DOCUMENT_NO_MATCHING_FILES');
  assert.match(partialMiss.error.message, /\*\.png/);
  assert.equal(await exists(join(h.directory, 'partial-miss')), false);

  // A single explicit area on a literal source keeps the single-file path.
  const single = await h.call('export', { query: 'book.xlsx | all | range Sheet1!A1:B1', format: 'csv', output: 'one.csv' });
  assert.equal(single.isError, false, JSON.stringify(single.error));
  assert.equal(single.value.delivery, 'file');
  assert.match(await readText(join(h.directory, 'one.csv')), /5,=A1\*4/);

  // range * is workbook-only and root-only.
  await writeFile(join(h.directory, 'note.docx'), simpleDocx('Not a workbook'));
  await assertFailure(h.call('export', { query: 'note.docx | range *', format: 'csv' }), 'INVALID_ARGS', /range applies only to XLS and XLSX/);
});

test('export: outline queries write the full untruncated outline projection for text, markdown, html and json', async t => {
  const h = await createHost(t);
  await writeFile(join(h.directory, 'outline.docx'), docx(
    HEADING(1, 'Report Title')
    + PARA('Intro paragraph body that is not part of the outline.')
    + HEADING(2, 'Second Section')
    + PARA('Closing paragraph body.'),
  ));

  const markdown = await h.call('export', { query: 'outline.docx | outline', format: 'markdown', output: 'toc/outline.md' });
  assert.equal(markdown.isError, false, JSON.stringify(markdown.error));
  assertSchema(markdown.value);
  assert.equal(markdown.value.delivery, 'file');
  const md = await readText(join(h.directory, 'toc', 'outline.md'));
  assert.match(md, /^# Report Title$/m);
  assert.match(md, /^## Second Section$/m);
  assert.match(md, /<a id="L\d+"><\/a>/);
  assert.doesNotMatch(md, /Intro paragraph body/);
  assert.doesNotMatch(md, /Next:/);

  const json = await h.call('export', { query: 'outline.docx | outline', format: 'json', output: 'toc/outline.json' });
  assert.equal(json.isError, false, JSON.stringify(json.error));
  const outline = JSON.parse(await readText(join(h.directory, 'toc', 'outline.json')));
  assert.equal(outline.kind, 'docio-outline');
  assert.equal(outline.entries.length, 2);
  assert.deepEqual(outline.entries.map(entry => entry.level), [1, 2]);
  assert.match(outline.entries[0].text, /Report Title/);
  assert.match(outline.entries[1].text, /Second Section/);
  assert.equal(outline.entries[0].anchor, 'L' + outline.entries[0].line);
  assert.ok(outline.entries[0].line < outline.entries[1].line);
  assert.doesNotMatch(JSON.stringify(outline), /Intro paragraph body/);

  const html = await h.call('export', { query: 'outline.docx | outline', format: 'html', output: 'toc/outline.html' });
  assert.equal(html.isError, false, JSON.stringify(html.error));
  const htmlBody = await readText(join(h.directory, 'toc', 'outline.html'));
  assert.match(htmlBody, /<h1 id="L\d+" data-line="\d+">Report Title<\/h1>/);
  assert.match(htmlBody, /<h2 id="L\d+" data-line="\d+">Second Section<\/h2>/);
  assert.match(htmlBody, /^<!doctype html>/);

  const text = await h.call('export', { query: 'outline.docx | outline', format: 'text', output: 'toc/outline.txt' });
  assert.equal(text.isError, false, JSON.stringify(text.error));
  const outlineText = await readText(join(h.directory, 'toc', 'outline.txt'));
  assert.match(outlineText, /^\d+: # Report Title$/m);
  assert.match(outlineText, /^\d+: ## Second Section$/m);
  assert.doesNotMatch(outlineText, /Intro paragraph body/);
  assert.doesNotMatch(outlineText, /Back to outline|No headings|Next:/);

  // Paged outline projection keeps the selected page's entries only.
  await writeFile(join(h.directory, 'outline-pages.pdf'), await makePdf(['Page One', 'Page Two']));
  const paged = await h.call('export', { query: 'outline-pages.pdf | outline | pages 2', format: 'text', output: 'toc/page2.txt' });
  assert.equal(paged.isError, false, JSON.stringify(paged.error));
  const pagedText = await readText(join(h.directory, 'toc', 'page2.txt'));
  assert.match(pagedText, /Page Two/);
  assert.doesNotMatch(pagedText, /Page One/);

  // assets cannot be enabled for outline output.
  await assertFailure(h.call('export', { query: 'outline.docx | outline', format: 'markdown', assets: true }), 'INVALID_ARGS', /outline/);

  // Outline in a batch keeps its own entry and can be mixed with a full reading of another file.
  await writeFile(join(h.directory, 'plain.docx'), simpleDocx('Plain body only.'));
  await assertFailure(h.call('export', {
    query: 'outline.docx | outline; plain.docx | all', format: 'markdown', output: 'mixed-assets', assets: true,
  }), 'INVALID_ARGS', /outline/);
  const mixed = await h.call('export', { query: 'outline.docx | outline; plain.docx | all', format: 'markdown', output: 'mixed' });
  assert.equal(mixed.isError, false, JSON.stringify(mixed.error));
  assertSchema(mixed.value);
  assert.equal(mixed.value.batch.count, 2);
  const mixedManifest = JSON.parse(await readText(join(h.directory, 'mixed', 'manifest.json')));
  assert.deepEqual(mixedManifest.tasks.map(task => task.entry), ['0001-outline', '0002-plain']);
  assert.equal(mixedManifest.tasks[0].presentation.outline, true);
  assert.equal(mixedManifest.tasks[1].presentation.outline, false);
  assert.match(await readText(join(h.directory, 'mixed', '0001-outline', 'outline.md')), /^# Report Title$/m);
  assert.match(await readText(join(h.directory, 'mixed', '0002-plain', 'plain.md')), /Plain body only\./);
  assert.equal(await exists(join(h.directory, 'mixed', '0001-outline', 'assets')), false);
});

test('export: content layers, pages PDF copy, recalc CSV and batch evidence/assets options', async t => {
  const h = await createHost(t);
  await writeFile(join(h.directory, 'contract.docx'), hiddenDocx());
  await writeFile(join(h.directory, 'two-pages.pdf'), await makePdf(['Page One', 'Page Two']));

  const all = await h.call('export', { query: 'contract.docx | all', format: 'markdown', output: 'layers/all/' });
  assert.equal(all.isError, false, JSON.stringify(all.error));
  assertSchema(all.value);
  assert.equal(all.value.delivery, 'directory');
  const allBody = await readText(all.value.directory.mainFilePath);
  assert.match(allBody, /Public clause/);
  assert.match(allBody, /Vanish secret/);
  assert.match(allBody, /Deleted clause/);

  const hidden = await h.call('export', { query: 'contract.docx | hidden', format: 'text', output: 'layers/hidden.txt' });
  assert.equal(hidden.isError, false, JSON.stringify(hidden.error));
  const hiddenBody = await readText(join(h.directory, 'layers', 'hidden.txt'));
  assert.match(hiddenBody, /Vanish secret/);
  assert.doesNotMatch(hiddenBody, /Public clause/);

  const visible = await h.call('export', { query: 'contract.docx | visible', format: 'text', output: 'layers/visible.txt' });
  assert.equal(visible.isError, false, JSON.stringify(visible.error));
  const visibleBody = await readText(join(h.directory, 'layers', 'visible.txt'));
  assert.match(visibleBody, /Public clause/);
  assert.doesNotMatch(visibleBody, /Vanish secret/);

  // A hidden/ resource URI carries its content basis and conflicts with an explicit visible stage.
  const hiddenUri = await h.call('export', { query: 'docio://contract.docx/hidden', format: 'text', output: 'layers/hidden-uri.txt' });
  assert.equal(hiddenUri.isError, false, JSON.stringify(hiddenUri.error));
  assert.match(await readText(join(h.directory, 'layers', 'hidden-uri.txt')), /Vanish secret/);
  await assertFailure(h.call('export', { query: 'docio://contract.docx/hidden | visible', format: 'text' }), 'INVALID_ARGS', /conflicts with a hidden\//);

  // PDF sources copy the explicitly selected physical pages into one PDF.
  const page = await h.call('export', { query: 'two-pages.pdf | pages 1', format: 'pdf', output: 'copies/page1.pdf' });
  assert.equal(page.isError, false, JSON.stringify(page.error));
  assertSchema(page.value);
  assert.equal(page.value.delivery, 'file');
  assert.equal((await PDFDocument.load(await readFile(join(h.directory, 'copies', 'page1.pdf')))).getPageCount(), 1);
  const both = await h.call('export', { query: 'two-pages.pdf | pages 1-2', format: 'pdf', output: 'copies/both.pdf' });
  assert.equal(both.isError, false, JSON.stringify(both.error));
  assert.equal((await PDFDocument.load(await readFile(join(h.directory, 'copies', 'both.pdf')))).getPageCount(), 2);

  // Batch evidence stays inside each entry; path strings are rejected for batches.
  await writeFile(join(h.directory, 'a.docx'), simpleDocx('Alpha body'));
  await writeFile(join(h.directory, 'b.docx'), simpleDocx('Beta body'));
  await assertFailure(h.call('export', {
    query: '{a,b}.docx', format: 'markdown', output: 'bad-assets', assets: 'shared-assets',
  }), 'INVALID_ARGS', /assets.*boolean/);
  await assertFailure(h.call('export', {
    query: '{a,b}.docx', format: 'markdown', output: 'bad-evidence', evidence: 'shared-evidence',
  }), 'INVALID_ARGS', /evidence.*boolean/);
  const withEvidence = await h.call('export', {
    query: '{a,b}.docx', format: 'markdown', output: 'evidence-batch', evidence: true,
  });
  assert.equal(withEvidence.isError, false, JSON.stringify(withEvidence.error));
  assertSchema(withEvidence.value);
  assert.deepEqual(await readdir(join(h.directory, 'evidence-batch')).then(names => names.sort()), ['0001-a', '0002-b', 'manifest.json']);
  const evidenceManifest = JSON.parse(await readText(join(h.directory, 'evidence-batch', '0001-a', 'evidence', 'manifest.json')));
  assert.equal(evidenceManifest.delivery, 'directory');
  assert.ok(evidenceManifest.files.some(file => file.relativePath === 'a.md'));
  const batchManifest = JSON.parse(await readText(join(h.directory, 'evidence-batch', 'manifest.json')));
  assert.deepEqual(batchManifest.tasks[0].mainFiles, ['a.md']);
  assert.ok(batchManifest.tasks[0].files.includes('evidence/manifest.json'));
  assert.equal(batchManifest.tasks[0].options.evidence, true);
  assert.equal(batchManifest.tasks[0].options.assets, true);
  assert.equal(await exists(join(h.directory, 'evidence-batch', 'assets')), false);
});

test('export: recalc CSV exports recalculated values and distinguishes the stored baseline', async t => {
  const officeRoot = await mkdtemp(join(tmpdir(), 'dsh-export-query-office-'));
  t.after(() => rm(officeRoot, { recursive: true, force: true }));
  const recalculatedXlsx = makeXlsx({ cachedB1: '20' });
  const provider = {
    generation: 'export-query-office',
    outputDirectory: officeRoot,
    async convertTo(request, signal) {
      await request.source.read(signal, 50 * 1024 * 1024);
      const outPath = join(officeRoot, request.output.name);
      await writeFile(outPath, recalculatedXlsx);
      return { path: outPath, bytes: recalculatedXlsx.length, missingFonts: [] };
    },
    async recalculate(request, signal) {
      await request.source.read(signal, 50 * 1024 * 1024);
      const outPath = join(officeRoot, request.output.name);
      await writeFile(outPath, recalculatedXlsx);
      return { path: outPath, bytes: recalculatedXlsx.length, missingFonts: [] };
    },
  };
  const h = await createHost(t, { provider });
  await writeFile(join(h.directory, 'book.xlsx'), makeXlsx({ cachedB1: '10' }));

  const stored = await h.call('export', { query: 'book.xlsx | range Sheet1!A1:B1', format: 'csv', output: 'stored.csv' });
  assert.equal(stored.isError, false, JSON.stringify(stored.error));
  assert.match(await readText(join(h.directory, 'stored.csv')), /5,=A1\*4/);
  assert.equal(stored.value.recalculated, undefined);

  const recalculated = await h.call('export', { query: 'book.xlsx | recalc | range Sheet1!A1:B1', format: 'csv', output: 'recalc.csv' });
  assert.equal(recalculated.isError, false, JSON.stringify(recalculated.error));
  assertSchema(recalculated.value);
  assert.equal(recalculated.value.delivery, 'file');
  assert.equal(recalculated.value.recalculated, true);
  assert.equal(recalculated.value.representation, 'delimited-recalculated-values');
  const body = await readText(join(h.directory, 'recalc.csv'));
  assert.match(body, /5,20/);
  assert.doesNotMatch(body, /5,10/);

  // Recalc on a non-workbook source is rejected at binding, still before any output.
  await writeFile(join(h.directory, 'note.docx'), simpleDocx('No formulas here'));
  await assertFailure(h.call('export', { query: 'note.docx | recalc', format: 'markdown', output: 'recalc-note' }), 'INVALID_ARGS', /recalc|recalculate/i);
  assert.equal(await exists(join(h.directory, 'recalc-note')), false);
});

test('export: conflicts fail before publishing, prepare failures leave nothing, and publish failures roll back', async t => {
  const h = await createHost(t);
  await writeFile(join(h.directory, 'a.docx'), simpleDocx('Alpha body'));
  await writeFile(join(h.directory, 'b.docx'), simpleDocx('Beta body'));

  // Existing single file: no overwrite.
  await writeFile(join(h.directory, 'taken.txt'), 'keep me');
  await assertFailure(h.call('export', { query: 'a.docx', format: 'text', output: 'taken.txt' }), 'FS_NOT_OBSERVED', /already exists/);
  assert.equal(await readText(join(h.directory, 'taken.txt')), 'keep me');

  // Existing directory: no overwrite, no manifest added.
  await mkdir(join(h.directory, 'taken-batch'));
  await writeFile(join(h.directory, 'taken-batch', 'existing.txt'), 'existing');
  await assertFailure(h.call('export', { query: '{a,b}.docx', format: 'text', output: 'taken-batch' }), 'FS_NOT_OBSERVED', /already exists/);
  assert.deepEqual(await readdir(join(h.directory, 'taken-batch')), ['existing.txt']);

  // A batch never writes into a single-file output path.
  await assertFailure(h.call('export', { query: '{a,b}.docx', format: 'text', output: 'bundle.txt' }), 'INVALID_ARGS', /directory/);
  assert.equal(await exists(join(h.directory, 'bundle.txt')), false);

  // A task that fails while preparing rejects the whole batch before any directory is created.
  await writeFile(join(h.directory, 'broken.docx'), Buffer.from('this is not a docx archive'));
  const failedPrepare = await h.call('export', { query: '{a,broken}.docx', format: 'text', output: 'prepare-failed' });
  assert.equal(failedPrepare.isError, true);
  assert.equal(await exists(join(h.directory, 'prepare-failed')), false);

  // A publish-time failure rolls back already published entries and the batch directory.
  const dispose = h.ctx.on('fs/write-intent', async (target, _actor, next) => {
    if (typeof target.displayPath === 'string' && target.displayPath.includes('0002-b')) {
      throw new Error('simulated publish failure');
    }
    return next();
  }, true);
  try {
    const rolledBack = await h.call('export', { query: '{a,b}.docx', format: 'text', output: 'publish-failed' });
    assert.equal(rolledBack.isError, true);
    assert.equal(await exists(join(h.directory, 'publish-failed')), false);
  } finally {
    dispose();
  }
  // The workspace is still usable after rollback, and a fresh output path succeeds.
  const retried = await h.call('export', { query: '{a,b}.docx', format: 'text', output: 'publish-ok' });
  assert.equal(retried.isError, false, JSON.stringify(retried.error));
  assert.equal(retried.value.delivery, 'batch');
  assert.equal(await exists(join(h.directory, 'publish-ok', 'manifest.json')), true);
});

test('export clips finite page ranges to each source before preparing batch entries', async t => {
  const h = await createHost(t);
  await writeFile(join(h.directory, 'one.pdf'), await makePdf(['Only page']));
  await writeFile(join(h.directory, 'two.pdf'), await makePdf(['First page', 'Second page']));
  const batch = await h.call('export', { query: '*.pdf | pages 1-4', format: 'text', output: 'clipped-pages' });
  assert.equal(batch.isError, false, JSON.stringify(batch.error));
  assert.equal(batch.value.delivery, 'batch');
  assert.equal(batch.value.batch.count, 2);
  const entries = batch.value.batch.tasks.map(task => task.entry);
  assert.deepEqual(entries, ['0001-one', '0002-two']);
  const oneDirectory = join(batch.value.batch.directory, entries[0]);
  const twoDirectory = join(batch.value.batch.directory, entries[1]);
  const oneFiles = (await readdir(oneDirectory)).filter(name => name.endsWith('.txt'));
  const twoFiles = (await readdir(twoDirectory)).filter(name => name.endsWith('.txt'));
  assert.match(await readText(join(oneDirectory, oneFiles[0])), /Only page/);
  assert.match(await readText(join(twoDirectory, twoFiles[0])), /First page[\s\S]*Second page/);

  const outside = await h.call('export', { query: '*.pdf | pages 3', format: 'text', output: 'outside-pages' });
  assert.equal(outside.isError, true);
  assert.equal(outside.error.info.code, 'DOCUMENT_PAGE_OUT_OF_RANGE');
  assert.equal(await exists(join(h.directory, 'outside-pages')), false);
});
