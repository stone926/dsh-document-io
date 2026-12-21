import assert from 'node:assert/strict';
import test from 'node:test';
import { DEFAULT_HOST_MAX_READ_IMAGES, resolveConfig } from '../dist/config.js';
import { assertDocioRead } from '../dist/contracts.js';
import { diagnosticText, diagnosticWriter } from '../dist/diagnostic-text.js';
import { compactSeenFigures } from '../dist/presentation/related.js';
import { notesInWindow } from '../dist/presentation/notes.js';
import { SessionDisclosureTracker } from '../dist/host/session-disclosure.js';
import { renderExportText } from '../dist/presentation/export.js';
import {
  EXPORT_PARAMETER_DESCRIPTIONS,
  EXPORT_TOOL_DESCRIPTION,
  IMAGE_PARAMETER_DESCRIPTIONS,
  imageToolDescription, readLimitDescription,
  READ_PARAMETER_DESCRIPTIONS,
  READ_TOOL_DESCRIPTION,
  SYSTEM_PROMPT_GUIDANCE,
} from '../dist/presentation/guidance.js';
import { docioImageContent } from '../dist/presentation/image.js';
import { formatNoteLines } from '../dist/presentation/note-lines.js';
import { POLICIES } from '../dist/presentation/note-policy.js';
import { noteText, resultNotes } from '../dist/presentation/notes.js';
import { planViewWindow } from '../dist/presentation/view-window.js';
import { renderView } from '../dist/presentation/view.js';
import { compileQuery } from '../dist/query/compile.js';
import { parseResourceUri } from '../dist/resource-uri.js';
import { planView } from '../dist/view/plan.js';
import { documentResources } from '../dist/view/resources.js';

const source = { displayPath: '/test.pdf', mount: 'test.pdf', version: 2, format: 'pdf', locationKind: 'pdf-page' };
const root = 'docio://test.pdf/versions/2';
const caps = resolveConfig();
const sparse = 'PDF_SPARSE_TEXT_OVER_IMAGE', graphic = 'PDF_VISUAL_GRAPHICS_PRESENT';
const alert = (code, index, params, count) => ({
  code, unit: { kind: 'page', index }, severity: 'warning', message: 'Diagnostic.', params, count,
});
const selectors = text => [...text.matchAll(/read_image\(query="[^"]*\| pages ([^"]+)"\)/gu)].map(match => match[1]);

async function pages(alarms, args, disclosure, entries = () => ({})) {
  const access = {
    source, pageCount: 80,
    async read({ page }, offset, limit) {
      const route = 'pages/' + page + '/reading.txt';
      return {
        source, root, resourceUri: root + '/' + route, route, offset, totalLines: 2,
        part: { kind: 'page', index: page, total: 80 }, facts: { quality: 'not-verified' },
        lines: [{ number: 1, text: '[page ' + page + ']' }, { number: 2, text: 'U.S. 1.05. 原文。' }]
          .slice(offset - 1, offset - 1 + limit),
        alerts: alarms.filter(a => a.unit.index === page), references: [], ...entries(page),
      };
    },
  };
  const plan = planView(args, caps);
  const resources = documentResources(access, plan, undefined, caps);
  const value = await planViewWindow(resources, plan, { ...args, disclosure, caps, signal: new AbortController().signal });
  assertDocioRead(value);
  return { value, text: renderView(value) };
}

test('sparse scans retain measured ranges and share one executable selector with other image reasons', async () => {
  const scans = [[22, 83], [32, 71], [33, 81], [35, 78], [59, 83]].map(([n, percent]) => alert(sparse, n, { percent }));
  const summary = resultNotes(scans, 'pdf');
  assert.equal(summary.length, 1);
  assert.deepEqual(summary[0].units, { kind: 'page', indices: [22, 32, 33, 35, 59] });
  assert.deepEqual(summary[0].params, { minPercent: 71, maxPercent: 83 });
  assert.deepEqual(resultNotes([scans[0], scans[4]], 'pdf')[0].params, { percent: 83 });
  assert.equal(resultNotes([...scans, alert(sparse, 60)], 'pdf')[0].params, undefined);
  const alerts = [...scans, alert(graphic, 21), alert(graphic, 33), alert('PDF_PUA_UNMAPPED', 33, {}, 2)];
  const args = { pages: '21-22,32-33,35,59' };
  const { text } = await pages(alerts, args);
  assert.equal(text.match(/sparse text/gu).length, 1);
  assert.match(text, /pages 22,32-33,35,59: sparse text over images \(71–83% coverage\)/u);
  assert.match(text, /page 33: 2 unreadable symbols/u);
  assert.match(text, /pages 21,33: graphics/u);
  assert.deepEqual(selectors(text), [args.pages]);
  assert.equal(text.match(/2: U\.S\. 1\.05\. 原文。/gu).length, 6);
  const limited = await pages(alerts, args, { imageLimit: 2, visibleImageUnits: new Set(['page:22', 'page:33']) });
  assert.deepEqual(selectors(limited.text), ['21,32']);
  assert.match(limited.text, /first batch/u);
  const visibleImageUnits = new Set([21,22,32,33,35,59].map(n => 'page:' + n));
  const seen = await pages(alerts, args, { visibleImageUnits });
  assert.doesNotMatch(seen.text, /already in context/u);
  assert.deepEqual(selectors(seen.text), []);
  const single = await pages(scans, { pages: '22,32-33' }, { imageLimit: 2 });
  assert.deepEqual(selectors(single.text), ['22,32']);
  assert.match(single.text, /pages 22,32-33:.*first batch/u);
  const partial = await pages(scans, { pages: '22,32-33' }, { imageLimit: 2, visibleImageUnits: new Set(['page:22']) });
  assert.deepEqual(selectors(partial.text), ['32-33']);
  assert.doesNotMatch(partial.text, /first batch/u);
  const disabled = await pages(scans, args, { imageLimit: 0 });
  assert.deepEqual(selectors(disabled.text), []);
  assert.match(disabled.text, /71–83%/u);
  const hidden = await pages(alerts, args, { allowImageGuidance: false });
  assert.deepEqual(selectors(hidden.text), []);
  assert.doesNotMatch(hidden.text, /read_image/u);
  assert.match(hidden.text, /71–83%/u);
});

test('a long location summary never enters a selector, including root summaries of pages without text', () => {
  const indices = Array.from({ length: 70 }, (_, n) => 10001 + n * 2);
  const alerts = indices.map(n => alert('PDF_NO_NATIVE_TEXT', n));
  const text = formatNoteLines(resultNotes(alerts, 'pdf')).join('\n');
  assert.match(text, /\+\d+ more.*first batch/u);
  const [selector] = selectors(text);
  assert.deepEqual(selector.split(',').map(Number), indices.slice(0, DEFAULT_HOST_MAX_READ_IMAGES));
  const compiled = compileQuery(`${root} | pages ${selector}`, { tool: 'read_image', caps });
  const pageCount = compiled.branches[0].pages.reduce((sum, interval) => sum + interval.end - interval.start + 1, 0);
  assert.equal(pageCount, DEFAULT_HOST_MAX_READ_IMAGES);
});

test('real indexed routes share an exact list only inside the window. Delivery covers subsets and expires by version', async () => {
  const entries = n => {
    const path = 'pages/' + n + '/';
    const route = path + 'figures/index.txt';
    return { diagnosticsRoute: 'issues.txt', explore: [{ route, summary: '', uri: root + '/' + route }] };
  };
  const alarms = [2, 4, 5, 8].map(n => alert('PDF_DIRECTION_CONTROLS', n));
  alarms.push(alert('PDF_DIRECTION_CONTROLS', 5), alert(sparse, 8, { percent: 92 }));
  const args = { pages: '2,4-5,8', limit: 6 };
  const { text, value } = await pages(alarms, args, undefined, entries);
  assert.match(text, /Explore: pages\/<N>\/figures \(N=2,4-5\)/u);
  assert.doesNotMatch(text, /diagnostic[s]?: issues\.txt/u);
  assert.ok(value.groups.some(group => group.omitted?.diagnostics > 0));
  assert.doesNotMatch(text, /92%|pages\/8\//u);
  assert.match(text, /\(Source pages\/4\)/u);
  assert.equal(parseResourceUri(root + '/pages/4').canonicalUri, value.groups[1].file_path);
  const next = await pages(alarms, value.window.next, undefined, entries);
  assert.match(next.text, /92%/u);
  assert.match(next.text, /Explore: pages\/8\/figures\b/u);
  assert.deepEqual(selectors(next.text), ['8']);

  const tracker = new SessionDisclosureTracker();
  const plan = (content, version = 2) => {
    const agent = { session: { deriveMessages: () => [{ role: 'tool', content: [{ type: 'text', text: content }] }] } };
    return tracker.planDisclosure(agent, source.mount, version, 'pages/4/reading.txt',
      { isDocumentReading: false });
  };
  assert.equal(plan(text).coveredLines('pages/4/reading.txt', 2, 2), true);
  const subset = { pages: '2,4-5' };
  const delivered = await pages(alarms, subset, plan(text), entries);
  assert.doesNotMatch(delivered.text, /issues\.txt|Explore:.*figures/u);
  const filtered = text.replace(/^\(Explore: .+\)$/mu, line => '2: ' + line);
  assert.match((await pages(alarms, subset, plan(filtered), entries)).text, /Explore: pages\/<N>\/figures/u);
  assert.match((await pages(alarms, subset, plan(text, 3), entries)).text, /Explore:/u);
  const unlisted = await pages([alert('PDF_DIRECTION_CONTROLS', 3)], { pages: '3' }, plan(text), entries);
  assert.doesNotMatch(unlisted.text, /issues\.txt/u); // The ledger is shared across pages.
});

test('hidden slides share their actual positions, while sheet notices retain separate names and scopes', () => {
  const slides = resultNotes([2,3,4,6,7,8,9,10].map(index => ({
    code: 'SOURCE_SLIDE_HIDDEN', unit: { kind: 'slide', index }, severity: 'info', message: 'Hidden',
  })), 'pptx');
  assert.deepEqual(formatNoteLines(slides), ['(Note: slides 2-4,6-10: hidden in the source presentation)']);
  const sheets = resultNotes(['A', 'B'].map(sheet => ({
    code: 'WORKSHEET_HIDDEN_CONTENT', severity: 'info', message: 'Hidden', params: { visibility: 'hidden', sheet },
  })), 'xlsx');
  assert.equal(sheets.length, 2);
  assert.match(formatNoteLines(sheets)[1], /Sheet "B" is hidden/u);
});

test('batch captions share only equal facts and keep the resource next to each image', () => {
  const images = [1, 2].map(index => ({
    label: { unitKind: 'page', index, total: 5, evidence: 'rendered page', format: 'pdf' },
    resourceUri: root + '/pages/' + index + '/image.png',
    image: { width: 800, height: 600, bytes: 100, attachmentRef: 'sample-' + index, mimeType: 'image/png' },
  }));
  const value = { source, root, unitTotal: 5, dpi: 144, images, notes: resultNotes([alert(graphic, 1)], 'pdf') };
  const body = docioImageContent(value);
  assert.deepEqual(body.map(b => b.type), ['text', 'text', 'image', 'text', 'image']);
  assert.match(body[0].text, /rendered 2 of 5 pages, 800x600 px each at 144 DPI/u);
  assert.match(body[0].text, /page 1: graphics outside the text layer/u);
  assert.doesNotMatch(body[0].text, /view="image"/u);
  assert.equal(body[1].text, '(page 1; pages/1)');
  assert.equal(body[3].text, '(page 2; pages/2)');
  images[1].image.width = 804;
  const mixed = docioImageContent(value);
  assert.doesNotMatch(mixed[0].text, /px each/u);
  assert.match(mixed[1].text, /800x600 px/u);
  assert.match(mixed[3].text, /804x600 px/u);
  images[1].label.evidence = 'page crop';
  assert.match(docioImageContent(value)[3].text, /page crop/u);
});

test('cell hints compress only straight runs with consistent fields and a one-to-one row mapping', () => {
  const render = (cells, fields = [], numbers = []) => renderView({
    mode: 'regex', find: { regex: '^=', field: 'formula' }, source: { ...source, format: 'xlsx' },
    path: '/sample.xlsx', window: { next: null, stop: 'end' },
    groups: [{ file_path: root + '/reading.txt', hints: [], totalLines: 10 }],
    lines: cells.map((cell, i) =>
      ({ group: 0, text: 'original.', role: 'hit', cell, field: fields[i] ?? 'formula', number: numbers[i] ?? i + 1 })),
  });
  assert.match(render(['AB36', 'AB37', 'AB38', 'AB39']), /\(Hits 1-4, AB36:AB39\)/u);
  assert.match(render(['Z4', 'AA4', 'AB4']), /\(Hits 1-3, Z4:AB4\)/u);
  for (const args of [[['Z4', 'AA5']], [['B4', 'B5', 'B7']], [['C4', 'C3']], [['A1', 'B1'], ['value', 'formula']],
    [['A1:B1', 'A2:B2']], [['B2', 'B3', 'B4'], [], [1, 2, 4]]]) {
    const text = render(...args);
    assert.doesNotMatch(text, /Hits 1-3, B2:B4/u);
    assert.equal(text.match(/: original\./gu).length, args[0].length);
    if (!args[2]) assert.match(text, /L1 .* L2 /u);
  }
});

test('export keeps warnings and limits image suggestions to unseen pages at the requested version and DPI', async t => {
  const { hostHarness } = await import('./host-document-fixture.js');
  const { pdfDocumentBytes } = await import('./pdf-native-fixture.js');
  const { join } = await import('node:path');
  const { writeFile } = await import('node:fs/promises');
  const h = await hostHarness(t, { attachmentConfig: { maxImagesPerMessage: 1 } });
  const file_path = 'scan.pdf';
  const file = join(h.directory, file_path);
  await writeFile(file, pdfDocumentBytes([[], [], ['Body']]));
  const output = async () => {
    const result = await h.call('export', { query: file_path, format: 'text' });
    assert.equal(result.isError, false, JSON.stringify(result.error));
    assert.match(result.content[0].text, /No extractable text on pages 1-2/u);
    return result.content[0].text;
  };
  assert.deepEqual(selectors(await output()), ['1']);
  assert.equal((await h.call('read_image', { query: file_path + ' | pages 1', dpi: 72 })).isError, false);
  assert.deepEqual(selectors(await output()), ['1']);
  assert.equal((await h.call('read_image', { query: file_path + ' | pages 1' })).isError, false);
  assert.deepEqual(selectors(await output()), ['2']);
  assert.equal((await h.call('read_image', { query: file_path + ' | pages 2' })).isError, false);
  const seen = await output();
  assert.deepEqual(selectors(seen), []);
  assert.doesNotMatch(seen, /already in context/u);
  await writeFile(file, pdfDocumentBytes([[], [], ['Changed body']]));
  assert.deepEqual(selectors(await output()), ['1']);
});

test('asset and evidence hints follow the input target, including managed single-file delivery', () => {
  const notes = ['ASSETS_OMITTED', 'WORD_EVIDENCE_EXPORT_FAILED', 'WORD_EMBEDDED_SOURCE_EXPORT_FAILED',
    'WORD_PREVIEW_EXPORT_FAILED'].map(code => ({ code, scope: 'document', count: 1 }));
  const file = { format: 'markdown', delivery: 'file', file: { bytes: 32, path: 'report.md' }, notes };
  const explicit = renderExportText(file);
  assert.match(explicit, /Set assets to a new directory path/u);
  assert.match(explicit, /Set evidence to a new directory path for issues\.json, assets\.json/u);
  assert.equal(explicit.match(/issues\.json/gu).length, 1);
  assert.doesNotMatch(explicit, /assets=true|evidence=true|\.\)$/mu);
  const directory = { ...file, delivery: 'directory', directory: { path: 'out', fileCount: 1, payloadBytes: 32, files: [] } };
  for (const output of [renderExportText(file, 'managed'), renderExportText(directory)]) {
    assert.equal(output.match(/assets=true/gu).length, 1);
    assert.equal(output.match(/evidence=true/gu).length, 1);
    assert.doesNotMatch(output, /directory path/u);
  }
  const withEvidence = renderExportText({ ...file, evidence: {
    directory: 'logs', manifestPath: 'logs/manifest.json', fileCount: 3,
  } });
  assert.match(withEvidence, /See issues\.json, assets\.json in evidence/u);
  assert.doesNotMatch(withEvidence, /Set evidence/u);
});

test('read and export corrections are single, copyable, version-pinned and never truncated mid-JSON', async t => {
  const { hostHarness, makePdf } = await import('./host-document-fixture.js');
  const { writeFile } = await import('node:fs/promises');
  const { join } = await import('node:path');
  const h = await hostHarness(t);
  const failure = async run => {
    const result = await run();
    assert.equal(result.isError, true);
    const message = result.error.message;
    assert.doesNotMatch(message, /\.$/u);
    return message;
  };
  for (const container of ['pages/7', 'slides/7', 'sheets/3']) {
    const path = root + '/' + container + '/figures/2';
    const message = await failure(() => h.call('read_image', {
      query: root + '/meta/' + container + '/figures/2/record.json', dpi: 90,
    }));
    const marker = 'use read_image with ';
    assert.equal(message.split(marker).length, 2);
    const suggested = JSON.parse(message.slice(message.indexOf(marker) + marker.length));
    assert.deepEqual(suggested, { query: path + '/image.png', dpi: 90 });
    assert.equal(compileQuery(suggested.query, { tool: 'read_image', caps }).branches[0].path.text, path + '/image.png');
  }
  await writeFile(join(h.directory, 'test.pdf'), await makePdf(['Page one']));
  assert.equal((await h.call('read', { query: 'test.pdf | pages 1' })).isError, false);
  const leaf = 'docio://test.pdf/versions/1/pages/1/reading.txt';
  const long = await failure(() => h.call('read', {
    query: leaf + ' | pages 3 | lines ' + Array(350).fill('1').join(','),
  }));
  assert.doesNotMatch(long, /Try read/u);
  assert.match(long, /document root/u);
  const short = await failure(() => h.call('read', { query: leaf + ' | pages 3' }));
  assert.doesNotMatch(short, /Try read/u);
  assert.match(short, /document root/u);
  const book = 'docio://report.xlsx/versions/9';
  const name = "2025 sales' \u{e0001}";
  const sheet = parseResourceUri(book + '/sheets/' + encodeURIComponent(name) + '/reading.txt');
  assert.equal(decodeURIComponent(sheet.route.split('/')[1]), name);
  const request = { query: leaf + ' | pages 3', format: 'png', output: 'out.png', dpi: 144, evidence: 'logs' };
  const exportMessage = await failure(() => h.call('export', request));
  assert.equal(exportMessage.match(/Try export /gu)?.length, 1);
  const [, json = '', ...extra] = exportMessage.split('Try export ');
  assert.deepEqual(extra, []);
  assert.deepEqual(JSON.parse(json), {
    query: 'docio://test.pdf/versions/1 | pages 3', format: 'png', dpi: 144, output: 'out.png', evidence: 'logs',
  });
  assert.equal(compileQuery('docio://test.pdf/versions/1 | pages 3', { tool: 'export', caps, format: 'png' }).branches.length, 1);
  const huge = await failure(() => h.call('export', { ...request, output: 'a'.repeat(700) + '.png' }));
  assert.doesNotMatch(huge, /Try export/u);
  assert.match(huge, /document root/u);
});

test('prose loses only the terminal full stop. Internal punctuation and source data survive', () => {
  for (const [code, policy] of POLICIES) {
    if (policy.audience !== 'reader') continue;
    const text = noteText({ code, scope: 'document', count: 1 });
    assert.doesNotMatch(text, /[.,。，]$/u, code);
  }
  assert.equal(diagnosticText('First. Next.'), 'First. Next');
  assert.equal(diagnosticText('First, next,  '), 'First, next');
  assert.equal(diagnosticText('甲，乙，'), '甲，乙');
  assert.equal(diagnosticText('甲。乙。'), '甲。乙');
  assert.equal(diagnosticText('Wait...'), 'Wait...');
  assert.equal(diagnosticText('Read pages/12/image.png'), 'Read pages/12/image.png');
  assert.equal(noteText({ code: 'OFFICE_MISSING_FONTS', params: { fonts: 'Test Inc.' } }),
    'Fonts not installed and substituted: Test Inc.');
  const lines = [];
  const write = diagnosticWriter(lines);
  write('p1', 'A', 'First. Next.');
  write('p2', 'A', 'First. Next.');
  assert.deepEqual(lines, ['p1: First. Next', 'p2: see line 1']);
});

test('tool output guidance descriptions omit terminal punctuation', () => {
  const strings = [
    SYSTEM_PROMPT_GUIDANCE, imageToolDescription('Read one image.'), readLimitDescription(7),
    READ_TOOL_DESCRIPTION,
    EXPORT_TOOL_DESCRIPTION,
    ...Object.values(READ_PARAMETER_DESCRIPTIONS),
    ...Object.values(IMAGE_PARAMETER_DESCRIPTIONS),
    ...Object.values(EXPORT_PARAMETER_DESCRIPTIONS),
  ];
  for (const text of strings) {
    assert.doesNotMatch(text, /[.,，。]$/u);
  }
});

test('an isolated Word drawing identifies its own scope without unrelated layout guidance', () => {
  const item = {
    label: { format: 'docx', evidence: 'isolated drawing' },
    resourceUri: 'docio://sample.docx/figures/1/image.png',
    image: { width: 800, height: 600, bytes: 100, attachmentRef: 'drawing', mimeType: 'image/png' },
  };
  const [header] = docioImageContent({ source: { format: 'docx', displayPath: 'sample.docx', mount: 'sample.docx', version: 1 },
    root: 'docio://sample.docx', images: [item], notes: [] });
  assert.match(header.text, /isolated drawing.*versions\/1\/figures\/1\)/);
  assert.doesNotMatch(header.text, /layout\/index/);
  assert.doesNotMatch(header.text, /rendered page/);
});

test('a range preview belongs to one drawing line and remains conditional on the exact delivered image', () => {
  const route = 'sheets/1/ranges/E17:N32/image.png';
  const alert = { code: 'WORKSHEET_DRAWING_PREVIEW', severity: 'info', lines: [{ start: 4, end: 4 }],
    params: { route, estimated: true }, unit: { kind: 'sheet', index: 1 } };
  const pool = { groups: [{ alert, scope: 'unit' }], diagnostics: 0 };
  const show = overrides => notesInWindow(pool, { first: 4, last: 4, showDocument: true,
    units: { kind: 'sheet', spans: [{ unit: 1, startLine: 1, endLine: 10 }] }, ...overrides }).map(noteText);
  assert.deepEqual(show({ first: 5, last: 6 }), []);
  assert.deepEqual(show({ allowImageGuidance: false }), []);
  assert.deepEqual(show({ visibleImageRoutes: new Set([route]) }), []);
  assert.match(show({ visibleImageRoutes: new Set(['sheets/1/ranges/E17:E17/image.png']) })[0],
    /Estimated drawing area · read_image sheets\/1\/ranges\/E17:N32$/u);
});

test('visible image compaction preserves literal text, other occurrences, other versions and embedded ownership', () => {
  const owner = { mount: 'a.epub', version: 3 };
  const visible = new Set(['figures/1/image.png']);
  const input = ['[figure figures/1]', '[figure figures/1]', 'author [figure figures/1]']
    .map((text, i) => ({ number: i + 1, text }));
  const show = base => compactSeenFigures(input, [{ kind: 'image', status: 'available', inline: true,
    uri: base + '/figures/1/image.png', lines: [{ start: 2, end: 3 }] }], visible, owner);
  assert.deepEqual(show('docio://a.epub/versions/3').map(row => row.text), [input[0].text, '[figure 1]', input[2].text]);
  assert.deepEqual(show('docio://a.epub/versions/2'), input);
  assert.deepEqual(show('docio://a.epub/embedded/part/versions/3'), input);
  assert.equal(input[1].text, '[figure figures/1]');
});
