import test, { suite } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, writeFile, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { zipSync, strToU8 } from 'fflate';
import sharp from 'sharp';
import { DEFAULTS, DocumentService } from '../dist/document-service.js';
import { extractEbookImages } from '../dist/ebook/ebook-images.js';
import { loadEbookAssets } from '../dist/ebook/ebook-assets.js';
import { planWindow } from '../dist/presentation/window.js';
import { planSearch } from '../dist/presentation/search.js';
import { planOutline } from '../dist/presentation/outline.js';
import { renderText } from '../dist/presentation/text.js';
import { assertDocioRead } from '../dist/contracts.js';
import { projectEbookResources } from '../dist/ebook/ebook-projection.js';
import { buildEbookHtmlExport } from '../dist/ebook/ebook-export.js';
import { traceEvidenceReads } from './ebook-fixtures.js';
import { sharedWorkers, suiteConcurrency } from './helpers/worker-pool.js';

suite('ebook integration', { concurrency: suiteConcurrency(4) }, () => {

test('selected Kindle chapter HTML retains its verified aid destination instead of linking to chapter top', async () => {
  const href = 'kindle:pos:fid:0001:off:0000';
  const section = { id: 'one', href: 'kindle:section:0', title: 'One', order: 1, sourceHtml: `<a href="${href}">Jump</a><p aid="ExactCase">Target</p>`, blocks: ['a', 'b'], anchors: [], formulas: [],
    links: [{ href, text: 'Jump', blockId: 'a', target: { kind: 'internal', section: 1, blockId: 'b' } }] };
  const raw = { schema: 'ebook-document', metadata: {}, sections: [section], texts: [], pictures: [], tables: [], linkTargets: { [href]: { href: section.href, attribute: 'aid', value: 'ExactCase' } } };
  const view = { type: 'text', lines: ['Jump', 'Target'], blocks: ['a', 'b'].map((blockId, i) => ({ blockId, startLine: i + 1, endLine: i + 1, locations: [{ section: 1 }] })), references: [], alerts: [] };
  const projected = projectEbookResources(raw, view, [], route => `docio://book/${route}`).find(([route]) => route === 'sections/1/reading.txt')[1];
  const output = await buildEbookHtmlExport(projected.raw, undefined, {}, DEFAULTS);
  const html = output.files.find(file => file.name === 'chapters/00001.html').bytes.toString('utf8');
  const fragment = /href="00001\.html#([^"]+)"/.exec(html)?.[1];
  assert.ok(fragment); assert.ok(html.includes(`id="${decodeURIComponent(fragment)}"`));
  assert.deepEqual(output.issues, []);
});

function book(chapters, assets = {}) {
  const items = chapters.map((_, i) => `<item id="c${i + 1}" href="${i + 1}.xhtml" media-type="application/xhtml+xml"/>`).join('');
  const spine = chapters.map((_, i) => `<itemref idref="c${i + 1}"/>`).join('');
  return Buffer.from(zipSync({
    mimetype: [strToU8('application/epub+zip'), { level: 0 }],
    'META-INF/container.xml': strToU8('<container><rootfiles><rootfile full-path="OPS/book.opf" media-type="application/oebps-package+xml"/></rootfiles></container>'),
    'OPS/book.opf': strToU8(`<package version="3.0"><metadata><title>Integration</title></metadata><manifest>${items}</manifest><spine>${spine}</spine></package>`),
    ...Object.fromEntries(chapters.map((html, i) => [`OPS/${i + 1}.xhtml`, strToU8(`<html xmlns="http://www.w3.org/1999/xhtml"><body>${html}</body></html>`)])),
    ...assets,
  }));
}

async function directory(t) {
  const dir = await mkdtemp(join(tmpdir(), 'docio-ebook-integration-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  return dir;
}

async function setup(t, chapters, assets, config = {}) {
  const workspace = await mkdtemp(join(tmpdir(), 'docio-ebook-integration-')), bytes = book(chapters, assets);
  const worker = { request: async () => { throw new Error('Unexpected Office worker request from ebook reading'); }, dispose: async () => {} };
  const service = new DocumentService({ parseTimeoutMs: 30000, ...config }, { workspace, officeWorker: worker, ebookThread: sharedWorkers.ebookThread() });
  const services = [service];
  t.after(async () => { for (const current of services) await current.close(); await rm(workspace, { recursive: true, force: true }); });
  const source = { path: 'integration.epub', identity: 'integration.epub', version: 'v1', world: 'ebook-integration', scope: 'test',
    stat: async () => ({ kind: 'file', version: 'v1', size: bytes.length }), open: async function* () { yield bytes; } };
  const args = { source, format: 'epub', workspace };
  const root = await service.readResource({ ...args, limit: 2000 });
  const route = path => root.resourceUri.replace(/reading\.txt$/, path);
  const read = (resourceUri, options = {}) => service.readResource({ ...args, resourceUri, limit: 2000, ...options });
  return { service, services, workspace, worker, args, root, route, read };
}

test('missing stylesheet images stay in diagnostics without marking a reading loss', async t => {
  const { root, route, read } = await setup(t, [
    '<style>.cover { background-image: url(missing.png) }</style><p>First chapter.</p>',
    '<p>Second chapter.</p>',
  ]);
  const diagnostics = await read(route('meta/report.json'));
  const chapter = await read(route('sections/1/reading.txt'));
  assert.equal(root.facts.quality, 'not-verified');
  assert.equal(root.facts.visualOnlyObjectCount, undefined);
  assert.equal(chapter.facts.quality, 'not-verified');
  const diagnosticsText = diagnostics.lines.map(({ text }) => text).join('\n');
  assert.ok(diagnosticsText.includes('EBOOK_STYLESHEET_IMAGE_UNAVAILABLE:'));
  assert.ok(!diagnosticsText.includes('EBOOK_IMAGE_UNAVAILABLE:'));
});

test('known ebook reading losses follow their source chapter', async t => {
  const { root, route, read } = await setup(t, [
    '<p>First chapter <img src="missing.png" alt="Figure"/></p>',
    '<p>Second chapter.</p>',
  ]);
  const affected = await read(route('sections/1/reading.txt'));
  const clean = await read(route('sections/2/reading.txt'));
  assert.equal(root.facts.quality, 'known-loss');
  assert.equal(affected.facts.quality, 'known-loss');
  assert.equal(clean.facts.quality, 'not-verified');
});

test('a deep book window reads only its intersecting body chunks and chapters reuse those chunks', async t => {
  const paragraph = n => `Paragraph ${n} ${'文章 '.repeat(42)}end`;
  const chapter = (start, count) => Array.from({ length: count }, (_, i) => `<p>${paragraph(start + i)}</p>`).join('');
  const { service, args, root, route, read } = await setup(t, [chapter(1, 800), '<h1>Second</h1>' + chapter(801, 800)]);
  const registry = service.resources.registry;
  const state = await registry.load(root.source.mount);
  const body = state.resources['reading.txt'].storedLines;
  const section = state.resources['sections/2/reading.txt'].storedLines;
  assert.ok(body.chunks.length > 1);
  assert.ok(section.chunks.every(part => body.chunks.some(chunk => chunk.file === part.file)));
  const original = registry.bytes.bind(registry);
  const loaded = [];
  registry.bytes = async (...params) => {
    if (params[1].endsWith('.lines')) loaded.push(params[1]);
    return original(...params);
  };
  const part = await read(root.resourceUri, { offset: root.totalLines, limit: 1 });
  assert.equal(part.lines[0].text, paragraph(1600));
  assert.deepEqual(loaded, [body.chunks.at(-1).file]);
  const local = await read(route('sections/2/reading.txt'), { offset: section.total, limit: 1 });
  assert.deepEqual(local.lines, [{ number: section.total, text: paragraph(1600) }]);
  const empty = await read(root.resourceUri, { offset: root.totalLines + 1, limit: 1 });
  assert.deepEqual(empty.lines, []);
  await assert.rejects(read(root.resourceUri, { offset: root.totalLines + 2, limit: 1 }), { code: 'DOCUMENT_OFFSET_OUT_OF_RANGE' });
  const whole = await service.readNavigation(args);
  assert.equal(whole.lines.length, root.totalLines);
  assert.equal(whole.lines.at(-1), paragraph(1600));
  assert.ok([...whole.headingStarts].some(number => whole.lines[number - 1].includes('Second')));
});

test('internal links sharing a section retain their individual positions in section evidence', async t => {
  const { root, route, read } = await setup(t, ['<p><a href="#note-one">First link</a></p><p><a href="#note-two">Second link</a></p><p id="note-one">First note</p><p id="note-two">Second note</p>']);
  const section = await read(route('sections/1/reading.txt'));
  const evidence = await read(route('meta/sections/1/report.json'));
  const metadata = JSON.parse(evidence.lines.map(line => line.text).join('\n'));
  for (const [label, destination] of [['First link', 'First note'], ['Second link', 'Second note']]) {
    const sourceLine = root.lines.find(line => line.text === label).number;
    const targetLine = section.lines.find(line => line.text === destination).number;
    const window = await read(root.resourceUri, { offset: sourceLine, limit: 1 });
    assert.equal(window.references.some(reference => reference.uri === route('sections/1/reading.txt')), false);
    const link = metadata.diagnostics.links.find(item => item.text === label);
    assert.deepEqual(link.reading, { resourceUri: `docio://${root.source.mount}/sections/1/reading.txt`, offset: targetLine });
    const destinationWindow = await read(link.reading.resourceUri, { offset: link.reading.offset, limit: 1 });
    assert.equal(destinationWindow.lines[0].text, destination);
  }
});

test('navigation scans a frozen ebook leaf beyond its bounded reading window', async t => {
  const { service, args, root, route, read } = await setup(t, [
    '<h1>First chapter</h1><p>Unique opening result.</p>',
    '<h1>Second chapter</h1><p>Unique later result.</p>',
  ]);
  const bounded = await service.readResource({ ...args, limit: 1 });
  const frozen = await service.readNavigation({ ...args, limit: 1 });
  assert.equal(bounded.source.version, frozen.source.version);
  assert.deepEqual(frozen.lines, root.lines.map(({ text }) => text));
  assert.ok(frozen.lines.length > bounded.lines.length);
  const leafUri = route('sections/2/reading.txt');
  const chapter = await service.readNavigation({ ...args, resourceUri: leafUri, limit: 1 });
  const result = await planSearch(chapter, { offset: 1, targetBytes: 16384, maxBytes: 51200, args: {}, pattern: 'later result' });
  assert.equal(result.lines.length, 1);
  const window = await read(leafUri, { offset: result.lines[0].number, limit: 1 });
  assert.equal(result.lines[0].role, 'hit');
  assert.deepEqual(result.lines.map(({ number, text }) => ({ number, text })), window.lines);
  assert.notEqual(chapter.resourceUri, frozen.resourceUri);
  assert.equal(chapter.source.version, frozen.source.version);
});

test('an offset inside a projected ebook table retains its local marker and source headers', async t => {
  const html = '<p>Preface</p><table><tr><th>Name</th><th>Count</th></tr>'
    + '<tr><td>Item</td><td>2</td></tr></table><p>After table</p>';
  const { root, route, read } = await setup(t, [html]);
  for (const uri of [root.resourceUri, route('sections/1/reading.txt'), route('tables/1/reading.txt')]) {
    const all = await read(uri);
    const item = all.lines.find(line => line.text.includes('| Item |'));
    const header = all.lines.find(line => line.text.includes('| Name |'));
    const marker = all.lines.find(line => line.text.startsWith('[table '));
    const middle = await read(uri, { offset: item.number, limit: 1 });
    assert.deepEqual(middle.context.lines, marker ? [marker, header] : [header]);
    assert.deepEqual(middle.lines, [item]);
  }
  const after = root.lines.find(line => line.text === 'After table');
  assert.equal((await read(root.resourceUri, { offset: after.number })).context, undefined);
});

test('section reads share root boundaries for long atomic annotations, anchor offsets and headings', async t => {
  const note = 'detail '.repeat(35);
  const html = '<p><a href="#next">Next target</a></p><p>Intro <span epub:type="footnote">' + note
    + '</span></p><h2 id="next">Destination</h2>';
  const { root, route, read, service, args } = await setup(t, [html], {}, { readMaxLineLength: 100 });
  const sectionUri = route('sections/1/reading.txt');
  const section = await read(sectionUri);
  assert.ok(root.lines.some(line => line.text.includes('[note:') && line.text.length > 100));
  assert.deepEqual(section.lines, root.lines);
  const frozen = await service.readNavigation({ ...args, resourceUri: sectionUri });
  const outline = await planOutline(frozen, { offset: 1, targetBytes: 16384, maxBytes: 51200, args: {} });
  const heading = outline.lines.find(line => line.number === section.lines.find(item => item.text.startsWith('## Destination'))?.number);
  assert.ok(heading);
  assert.match(section.lines[heading.number - 1].text, /Destination/);
});

test('ebook outline locates internal anchors that are neither headings nor section starts', async t => {
  const { service, args, route, read } = await setup(t, [
    '<h1>Opening</h1><p><a href="2.xhtml#data">Appendix evidence</a></p>',
    '<h1>Appendix</h1><p>Earlier text</p><p id="data">Exact internal target</p>',
  ]);
  const caps = { offset: 1, targetBytes: 16384, maxBytes: 51200, args: {} };
  for (const resourceUri of [undefined, route('sections/2/reading.txt')]) {
    const frozen = await service.readNavigation({ ...args, resourceUri });
    const outline = await planOutline(frozen, caps);
    const entry = outline.lines.find(line => line.text.includes('"Appendix evidence"'));
    assert.ok(entry);
    assert.match(entry.text, /Exact internal target/u);
    assert.deepEqual(entry.unit, { kind: 'section', index: 2, label: 'Appendix' });
    const jumped = await read(frozen.resourceUri, { offset: entry.number, limit: 1 });
    assert.equal(jumped.lines[0].text, 'Exact internal target');
  }
});

test('note references and cross-references in running text are no outline entries; a contents page is', async t => {
  const story = 'A paragraph of running text that is long enough to be the larger part of its section. ';
  const { service, args } = await setup(t, [
    '<h1>Contents</h1><p><a href="2.xhtml#start">Part one</a></p><p><a href="2.xhtml#turn">The turn</a></p>',
    `<h1>Story</h1><p id="start">${story}<a id="r1" href="3.xhtml#n1">[1]</a></p><p id="turn">${story}`
      + `as <a href="#start">said before</a>.<a id="r2" href="3.xhtml#n2">note</a></p>`,
    `<h1>Notes</h1><p id="n1"><a href="2.xhtml#r1">↩</a> ${story}</p><p id="n2"><a href="2.xhtml#r2">back</a> ${story}</p>`,
  ]);
  const frozen = await service.readNavigation({ ...args });
  const outline = await planOutline(frozen, { offset: 1, targetBytes: 16384, maxBytes: 51200, args: {} });
  const entries = outline.lines.map(line => line.text);
  assert.ok(entries.some(text => text.includes('"Part one"')));
  assert.ok(entries.some(text => text.includes('"The turn"')));
  for (const label of ['"[1]"', '"note"', '"↩"', '"back"', '"said before"']) {
    assert.ok(!entries.some(text => text.includes(label)), label);
  }
  assert.equal(entries.length, 5, entries.join('\n'));
  const story2 = frozen.lines.findIndex(line => line.includes('said before')) + 1;
  assert.ok(story2 > 0);
});

test('nested ebook tables retain parent-cell order, independent grids, child images and selected HTML structure', async t => {
  const png = await sharp({ create: { width: 3, height: 2, channels: 3, background: '#123456' } }).png().toBuffer();
  const { service, args, root, route, read } = await setup(t, ['<table id="outer"><tr><td>before [Nested table 2]<table id="inner"><tr><td>child A</td><td>child B<img src="pixel.png" alt="pixel"/></td></tr></table>after</td></tr></table>'], { 'OPS/pixel.png': png });
  assert.ok(!root.alerts.some(alert => /NESTED_TABLE_FLATTENED|TABLE_IMAGES_OMITTED/.test(alert.code)));
  const parent = await read(route('tables/1/reading.txt'));
  const childRef = parent.references.find(reference => reference.uri === route('tables/2/reading.txt'));
  assert.ok(childRef);
  const child = await read(childRef.uri);
  assert.match(child.lines.map(line => line.text).join('\n'), /child A/);
  assert.match(child.lines.map(line => line.text).join('\n'), /child B/);
  const image = child.references.find(reference => reference.kind === 'image' && reference.status === 'available');
  assert.ok(image); const rendered = await service.renderResource({ ...args, resourceUri: image.uri });
  assert.equal(rendered.width, 3); assert.equal(rendered.height, 2);
  const exported = await service.exportResource({ ...args, resourceUri: route('tables/1/reading.txt'), exportFormat: 'html' });
  const html = exported.mainFiles.find(file => file.name === exported.main).data.toString('utf8');
  assert.equal((html.match(/<table>/g) ?? []).length, 2);
  assert.ok(html.indexOf('before [Nested table 2]') < html.indexOf('child A'));
  assert.ok(html.indexOf('child B') < html.indexOf('after'));
  for (const exportFormat of ['html', 'markdown']) {
    const withAssets = await service.exportResource({ ...args, resourceUri: route('tables/1/reading.txt'), exportFormat, include_assets: true });
    const text = withAssets.mainFiles.find(file => file.name === withAssets.main).data.toString('utf8');
    assert.match(text, /child B<img src="assets\/image-001.png" alt="Image: pixel"><\/td>/u);
    assert.equal(withAssets.assetFiles.length, 1);
    assert.doesNotMatch(text, /figure figures\/|<figure>/u);
  }
});

test('unavailable book images retain searchable alternatives without rewriting literal text or nested cells', async t => {
  const body = '<p>[figure figures/1] <span role="doc-footnote">see <img src="missing.png" alt="Side view"/></span>'
    + '<ruby>猫<rt>ねこ</rt></ruby><img src="other.png" alt="Profile"/></p>'
    + '<table><tr><td>[figure figures/3]<img src="3.png" alt="Third"/>'
    + '<table><tr><td>Nested image <img src="4.png" alt="Fourth"/></td></tr></table>'
    + '<img src="5.png" alt="Fifth"/><math><mi>x</mi></math></td></tr></table>';
  const { root, route, read, service, args } = await setup(t, [body]);
  const main = root.lines[0].text;
  assert.ok(main.includes('\\[figure figures/1]'));
  assert.ok(main.includes('[note: see [image unavailable · alt "Side view"]]'));
  assert.ok(main.includes('[image unavailable · alt "Profile"]'));
  assert.doesNotMatch(root.lines.map(row => row.text).join('\n'), /figures\/[245]/u);
  assert.equal((await read(route('sections/1/reading.txt'))).lines[0].text, main);
  const evidence = await service.exportResource({ ...args, resourceUri: route('meta/tables/1/record.json'), exportFormat: 'json' });
  const table = JSON.parse(evidence.mainFiles.find(file => file.name === evidence.main).data);
  const cell = table.data.table_cells[0];
  assert.equal(cell.contentParts[0].text, '[figure figures/3][image unavailable · alt "Third"]');
  assert.equal(cell.contentParts[2].text, '[image unavailable · alt "Fifth"]$x$');
  assert.deepEqual(cell.readingAtoms.map(({ start, end }) => cell.text.slice(start, end)), [
    '[image unavailable · alt "Third"]', '[table tables/2]', '[image unavailable · alt "Fifth"]', '$x$',
  ]);
  assert.ok(table.nestedTableData[0].data.table_cells[0].text.endsWith('[image unavailable · alt "Fourth"]'));
});

test('the first symbol identifies its asset and later inline uses retain text and the same reference', async t => {
  const png = await sharp({ create: { width: 16, height: 16, channels: 3, background: 'red' } }).png().toBuffer();
  const icon = '<img src="icon.png" style="height:1em" alt="甲戌本"/>';
  const { root, route, read } = await setup(t, [
    '<p>正文' + icon + '（甲戌本）</p><p>甲' + icon + '第一批</p><p>乙' + icon + '第二批</p>',
    '<p>丙' + icon + '第三批</p><p>丁<img src="other.png" style="height:1em" alt="甲戌本"/></p>',
  ], { 'OPS/icon.png': png, 'OPS/other.png': png });
  assert.deepEqual(root.lines.map(line => line.text), [
    '正文[figure figures/1]（甲戌本）', '甲〔甲戌本〕第一批', '乙〔甲戌本〕第二批',
    '丙〔甲戌本〕第三批', '丁[figure figures/5 · alt "甲戌本"]',
  ]);
  const first = route('figures/1/image.png');
  assert.deepEqual(root.references.filter(r => r.kind === 'image').map(r => r.uri), [first, route('figures/5/image.png')]);
  const fragment = await read(route('sections/2/reading.txt'), { limit: 1 });
  assert.deepEqual(fragment.references.filter(r => r.kind === 'image').map(r => r.uri), [first]);
  assert.equal(root.facts.visualOnlyObjectCount, 5);
  assert.equal(root.facts.uniqueVisualObjectCount, 1);
});

test('Markdown renders nested tables once and preserves generated emphasis beside literal tags', async t => {
  const { service, args } = await setup(t, [
    '<p><i>East<br/>West</i> &lt;i&gt;source&lt;/i&gt;</p>'
      + '<table><tr><td>Before<table><tr><td>Inner</td></tr></table>After</td></tr></table>',
  ]);
  const result = await service.exportResource({ ...args, exportFormat: 'markdown' });
  const md = result.mainFiles.find(file => file.name === result.main).data.toString();
  assert.equal((md.match(/<table>/gu) ?? []).length, 2);
  assert.equal((md.match(/Inner/gu) ?? []).length, 1);
  assert.match(md, /<i>East<\/i>\n<i>West<\/i>.*&lt;i&gt;source/u);
});

test('links to omitted source anchors do not invent a readable destination at the start of the chapter', async t => {
  const { service, args, root } = await setup(t, ['<p><a href="#ignored">Omitted destination</a></p><p>Reading body</p><script id="ignored">source-only()</script>']);
  assert.ok(!root.references.some(reference => reference.status === 'available' && reference.label.startsWith('Omitted destination')));
  const exported = await service.exportResource({ ...args, resourceUri: root.resourceUri, exportFormat: 'json' });
  const raw = JSON.parse(exported.mainFiles.find(file => file.name === exported.main).data.toString('utf8'));
  const link = raw.sections[0].links[0];
  assert.equal(link.target.position.kind, 'omitted');
  assert.equal(link.reading, undefined);
});

test('unavailable images remain associated with their own source windows and sections', async t => {
  const { root, route, read } = await setup(t, ['<p>First <img src="missing-one.png" alt="one"/></p>', '<p>Second <img src="missing-two.png" alt="two"/></p>']);
  for (const [index, name] of [[1, 'First'], [2, 'Second']]) {
    const sourceLine = root.lines.find(line => line.text.startsWith(name)).number;
    const window = await read(root.resourceUri, { offset: sourceLine, limit: 1 });
    assert.deepEqual(window.references.filter(reference => reference.kind === 'image').map(reference => reference.label), [`Image ${index}`]);
    assert.match(window.references.find(reference => reference.kind === 'image').reason, /EBOOK_IMAGE_MISSING/);
    const section = await read(route(`sections/${index}/reading.txt`));
    assert.deepEqual(section.references.filter(reference => reference.kind === 'image').map(reference => reference.label), [`Image ${index}`]);
  }
  const evidence = await read(route('meta/ir.json'));
  assert.match(evidence.lines.map(line => line.text).join('\n'), /EBOOK_IMAGE_MISSING/);
});

test('empty sections advertised by the index retain source evidence without inheriting other section references', async t => {
  const { route, read } = await setup(t, ['<p>Image <img src="missing.png" alt="one"/></p>', '<script>source-only()</script>']);
  const index = await read(route('index.txt'));
  assert.ok(index.references.some(reference => reference.uri === route('sections/2/reading.txt') && reference.status === 'available'));
  const empty = await read(route('sections/2/reading.txt'));
  assert.match(empty.lines.map(line => line.text).join('\n'), /No static reading blocks/);
  assert.equal(empty.references.filter(reference => reference.kind === 'image').length, 0);
  const metadata = await read(route('meta/sections/2/report.json'));
  assert.match(metadata.lines.map(line => line.text).join('\n'), /source-only\(\)/);
});

test('table grid references remain discoverable in root and section readings after ebook projection', async t => {
  const chapter = '<p>Table follows</p><table><tr><th>Key</th><th>Value</th></tr><tr><td colspan="2">A</td></tr></table>';
  const { root, route, read } = await setup(t, [chapter]);
  const table = root.lines.find(line => line.text.startsWith('[table tables/1;'));
  const window = await read(root.resourceUri, { offset: table.number, limit: 1 });
  assert.ok(window.references.some(reference => reference.uri === route('tables/1/reading.txt')));
  const section = await read(route('sections/1/reading.txt'));
  assert.ok(section.references.some(reference => reference.uri === route('tables/1/reading.txt')));
});

test('ebook tables use coordinate records for data rows and preserve declared header roles', async t => {
  const contents = '<table><tbody><tr><td>One</td><td>September</td></tr><tr><td>Two</td><td>Blue</td></tr></tbody></table>';
  const columns = '<table><thead><tr><th scope="col">Key</th><th>Value</th></tr></thead><tbody><tr><td>A</td><td>B</td></tr></tbody></table>';
  const mixed = '<table><tr><td>Row</td><th scope="col">Amount</th></tr><tr><th scope="row">Second</th><td>22</td></tr></table>';
  const { args, root, route, read, service } = await setup(t, [contents + columns + mixed]);
  const grid = number => route(`tables/${number}/reading.txt`);
  const dataLines = ['r1c1="One" r1c2="September"', 'r2c1="Two" r2c2="Blue"'];
  assert.deepEqual((await read(grid(1))).lines.map(line => line.text), dataLines);
  assert.deepEqual((await read(grid(2))).lines.map(line => line.text), ['| Key | Value |', '| --- | --- |', '| A | B |']);
  assert.deepEqual((await read(grid(3))).lines.map(line => line.text),
    ['r1c1="Row" r1c2[th:col]="Amount"', 'r2c1[th:row]="Second" r2c2="22"']);
  const section = await read(route('sections/1/reading.txt'));
  for (const view of [root, section]) {
    assert.ok(dataLines.every(text => view.lines.some(line => line.text === text)));
    assert.ok(view.references.some(ref => ref.uri === grid(1)));
  }
  const markdown = await service.exportResource({ ...args, resourceUri: grid(1), exportFormat: 'markdown' });
  const body = markdown.mainFiles.find(file => file.name === markdown.main).data.toString('utf8');
  assert.match(body, /<td[^>]+>One<\/td>/u);
  assert.doesNotMatch(body, /<th|\| --- \|/u);
  const html = await read(route('meta/tables/3/table.html'));
  assert.match(html.lines.map(line => line.text).join('\n'), /<th scope="row"[^>]+>Second<\/th>/u);
  const evidence = await service.exportResource({ ...args, resourceUri: route('meta/tables/3/record.json'), exportFormat: 'json' });
  const table = JSON.parse(evidence.mainFiles.find(file => file.name === evidence.main).data);
  assert.equal(table.projection.sourceHeader, true);
  assert.deepEqual(table.data.table_cells.map(cell => cell.headerScope), [undefined, 'col', 'row', undefined]);
});

test('semantic annotation tables expose their cell text and table resource in public reading', async t => {
  const { root, route, read } = await setup(t, ['<p>Body</p><table epub:type="footnote"><tr><td>Footnote table content</td></tr></table>']);
  assert.ok(root.lines.some(line => line.text.includes('Footnote table content')));
  assert.ok(root.lines.some(line => line.text.includes('[note')));
  assert.ok(root.references.some(reference => reference.uri === route('tables/1/reading.txt')));
  const table = await read(route('tables/1/reading.txt'));
  assert.ok(table.lines.some(line => line.text.includes('Footnote table content')));
});

test('ebook table rows preserve explicit breaks and cut whole picture and annotation markers', async t => {
  const prefix = 'x'.repeat(1940);
  const picture = '[image unavailable · alt "Description of a butterfly wing"]';
  const note = '[note: seasonal pattern in the wings]';
  const chapter = '<table><tr><td>North<br/>South<br/></td><td>A &lt;br&gt; B</td></tr></table>'
    + '<table><tr><td>' + prefix + '<img src="wing.png" alt="Description of a butterfly wing"/> trailing text</td>'
    + '<td>Image</td></tr><tr><td>' + prefix
    + '<span role="doc-footnote">seasonal pattern in the wings</span> trailing text</td><td>Note</td></tr></table>';
  const { root, route, read, args, service } = await setup(t, [chapter]);
  const grid = await read(route('tables/2/reading.txt'));
  const simple = 'r1c1="North\\nSouth\\n" r1c2="A <br> B"';
  assert.ok(root.lines.some(line => line.text === simple));
  assert.equal((await read(route('tables/1/reading.txt'))).lines[0].text, simple);
  for (const line of grid.lines) {
    assert.match(line.text, /…\[\+\d+ chars meta\/tables\/2\/record\.json\]/u);
    assert.ok(!line.text.includes('[figure') && !line.text.includes('[note'));
    assert.ok(root.lines.some(item => item.text === line.text));
  }
  const full = await service.exportResource({
    ...args, resourceUri: route('meta/tables/2/record.json'), exportFormat: 'json',
  });
  const table = JSON.parse(full.mainFiles.find(file => file.name === full.main).data);
  const [first, second] = table.data.table_cells.filter(cell => cell.start_col_offset_idx === 0);
  for (const [cell, marker] of [[first, picture], [second, note]]) {
    assert.equal(cell.text, prefix + marker + ' trailing text');
    assert.deepEqual(cell.readingAtoms.map(({ start, end }) => cell.text.slice(start, end)), [marker]);
  }
});

test('pictures hidden by cell previews remain related to their own row and resolve from table data', async t => {
  const png = await sharp({ create: { width: 3, height: 2, channels: 3, background: '#123456' } }).png().toBuffer();
  const img = alt => '<img src="wing.png" alt="' + alt + '"/>';
  const row = cells => '<tr>' + cells.map(value => '<td>' + value + '</td>').join('') + '</tr>';
  const pictures = img('visible') + 'x'.repeat(140)
    + '<span role="doc-footnote">See ' + img('cut') + '</span>';
  const chapter = '<table>' + row(['Key', 'Description']) + row([pictures, 'Specimen']) + row(['End', 'Tail'])
    + '</table><table>' + row(['First line<br/>' + img('below break')])
    + row(['Next']).repeat(40) + row([img('beyond table preview')]) + '</table>';
  const { root, route, read, service, args } = await setup(t, [chapter], { 'OPS/wing.png': png },
    { readMaxLineLength: 160 });
  const aliases = [1, 2, 3, 4].map(index => route('figures/' + index + '/image.png'));
  for (const resource of [root.resourceUri, route('sections/1/reading.txt'), route('tables/1/reading.txt')]) {
    const full = await read(resource);
    const record = full.lines.find(line => line.text.startsWith('r2c1='));
    assert.ok(record.text.includes('[figure figures/1 · ') && !record.text.includes('[figure figures/2') && !record.text.includes('[note'));
    const window = await read(resource, { offset: record.number, limit: 1 });
    assert.deepEqual(window.references.filter(ref => ref.kind === 'image').map(ref => [ref.uri, ref.inline]),
      [[aliases[0], true], [aliases[1], false]]);
    const value = planWindow(window, { explicitLimit: 1, targetBytes: 16384, maxBytes: 32768, args: {} });
    assert.deepEqual(value.related.filter(ref => ref.kind === 'image').map(ref => ref.uri), [aliases[1]]);
    assert.ok(!(await read(resource, { offset: record.number + 1, limit: 1 })).references
      .some(ref => aliases.slice(0, 2).includes(ref.uri)));
  }
  const evidence = await service.exportResource({
    ...args, resourceUri: route('meta/tables/1/record.json'), exportFormat: 'json',
  });
  const table = JSON.parse(evidence.mainFiles.find(file => file.name === evidence.main).data);
  assert.deepEqual(table.pictureResources, [1, 2].map(occurrence => ({
    occurrence, resourceUri: `docio://${root.source.mount}/figures/${occurrence}/image.png`,
  })));
  assert.equal((await service.renderResource({ ...args, resourceUri: table.pictureResources[1].resourceUri })).width, 3);
  const grid = route('tables/2/reading.txt');
  assert.deepEqual((await read(grid, { offset: 1, limit: 1 })).references.filter(ref => ref.kind === 'image'), []);
  assert.ok((await read(grid, { offset: 2, limit: 1 })).references.some(ref => ref.inline && ref.uri === aliases[2]));
  assert.ok(!root.references.some(ref => ref.uri === aliases[3]));
  assert.ok((await read(grid)).references.some(ref => ref.inline && ref.uri === aliases[3]));
});

test('ebook byte fitting includes only retained image references and omits ebook navigation', async t => {
  const image = background => sharp({ create: { width: 3, height: 5, channels: 3, background } }).png().toBuffer();
  const assets = { 'OPS/one.png': await image('red'), 'OPS/two.png': await image('blue') };
  const chapter = `<p><a href="#note-one">First link</a><img src="one.png" alt="one"/></p><p><a href="#note-two">Second link</a><img src="two.png" alt="two"/>${'x'.repeat(1400)}</p><p id="note-one">First note</p><p id="note-two">Second note</p><p><img src="one.png" alt="one"/><img src="two.png" alt="two"/></p>`;
  const { root, read, service, args } = await setup(t, [chapter], assets);
  const single = await read(root.resourceUri, { offset: 1, limit: 1 });
  const window = await service.readResource({ ...args, resourceUri: root.resourceUri, offset: 1, limit: 2 });
  assert.ok(window.references.every(reference => typeof reference.inline === 'boolean'));
  assert.ok(window.references.every(reference => reference.role !== 'navigation'));
  assert.deepEqual(window.references.filter(reference => reference.kind === 'image' && reference.inline)
    .map(reference => reference.label), ['Image: one', 'Image: two']);
  const source = await service.renderResource({ ...args, resourceUri: root.root + '/figures/1/image.png' });
  const repeated = await service.renderResource({ ...args, resourceUri: root.root + '/figures/3/image.png' });
  assert.notEqual(source.resourceUri, repeated.resourceUri);
  assert.deepEqual(source.image, repeated.image);
  const options = { targetBytes: 16384, maxBytes: 51200, args: {} };
  const first = planWindow(single, { ...options, explicitLimit: 1 });
  const maxBytes = Buffer.byteLength(renderText(first)) + 128;
  const fitted = assertDocioRead(planWindow(window, { ...options, explicitLimit: 2, maxBytes }));
  assert.equal(fitted.lines.length, 1);
  assert.deepEqual(fitted.related, []);
  assert.equal(fitted.window.stop, 'cap');
  assert.equal(fitted.window.next.lines, '2-');
});

test('default image dimension policy does not turn a valid long image into a worker protocol failure', async t => {
  const png = await sharp({ create: { width: 9000, height: 1, channels: 3, background: '#123456' } }).png().toBuffer();
  const { root } = await setup(t, ['<p>Text survives <img src="long.png" alt="long image"/></p>'], { 'OPS/long.png': png });
  assert.ok(root.lines.some(line => line.text.includes('Text survives')));
  assert.equal(root.references.filter(reference => reference.kind === 'image').length, 1);
});

test('package stylesheets use the XML budget independently of a smaller image byte budget', async t => {
  const css = `/* ${'retained stylesheet comment '.repeat(80)} */ p {color: red}`;
  const assets = {
    'OPS/style.css': strToU8(css),
    'OPS/book.opf': strToU8('<package version="3.0"><manifest><item id="c1" href="1.xhtml" media-type="application/xhtml+xml"/><item id="css" href="style.css" media-type="text/css"/></manifest><spine><itemref idref="c1"/></spine></package>'),
  };
  const { root } = await setup(t, ['<link rel="stylesheet" href="style.css"/><p>Body with a retained stylesheet</p>'], assets, { maxImageBytes: 1024, maxXmlBytes: 8192 });
  assert.ok(root.lines.some(line => line.text.includes('Body with a retained stylesheet')));
});

test('repeated asset occurrences load each file once and still reject conflicting digest claims', async t => {
  const assetDir = await directory(t);
  const png = await sharp({ create: { width: 3, height: 5, channels: 3, background: '#654321' } }).png().toBuffer();
  const bytes = Buffer.from(zipSync({ 'OPS/image.png': png }));
  const references = Array.from({ length: 20 }, (_, i) => ({ key: String(i), source: 'image.png', href: 'OPS/1.xhtml', section: 1 }));
  const manifest = await extractEbookImages({ bytes, format: 'epub', assetDir, references, config: DEFAULTS });
  const reads = new Map();
  const load = async name => { reads.set(name, (reads.get(name) ?? 0) + 1); return readFile(join(assetDir, name)); };
  await loadEbookAssets(Buffer.from(JSON.stringify(manifest)), load, DEFAULTS);
  assert.equal(reads.size, manifest.files.length);
  assert.ok([...reads.values()].every(count => count === 1));
  const corrupt = structuredClone(manifest);
  corrupt.assets.at(-1).sourceSha256 = '0'.repeat(64);
  await assert.rejects(loadEbookAssets(Buffer.from(JSON.stringify(corrupt)), name => readFile(join(assetDir, name)), DEFAULTS), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  for (const change of [{ offset: bytes.length }, { size: 0 }, { method: 99 }, { crc: -1 }, { kind: 'mobi' }]) {
    const malformed = structuredClone(manifest);
    Object.assign(malformed.files[0].sourceRange, change);
    await assert.rejects(loadEbookAssets(Buffer.from(JSON.stringify(malformed)), load, DEFAULTS, { size: bytes.length, format: 'epub' }),
      { code: 'DOCUMENT_WORKER_PROTOCOL' });
  }
});

test('lazy source evidence remains readable and exportable without loading JSON for ordinary continuation', async t => {
  const chapter = '<style>.note {color: red}</style><p>First paragraph</p><p class="note">Second paragraph</p>';
  const { service, args, root, route, read } = await setup(t, [chapter]);
  const evidenceReads = traceEvidenceReads(t);
  const continued = await read(root.resourceUri, { offset: 2, limit: 1 });
  assert.equal(continued.lines[0].text, 'Second paragraph');
  assert.equal(evidenceReads.size, 0);
  const metadata = await read(route('meta/sections/1/report.json'));
  assert.match(metadata.lines.map(line => line.text).join('\n'), /\.note \{color: red\}/);
  assert.equal(evidenceReads.size, 1);
  for (const resourceUri of [root.resourceUri, route('meta/ir.json'), route('sections/1/reading.txt'), route('meta/sections/1/report.json')]) {
    const exported = await service.exportResource({ ...args, resourceUri, exportFormat: 'json' });
    const raw = JSON.parse(exported.mainFiles.find(file => file.name === exported.main).data.toString('utf8'));
    const section = resourceUri.endsWith('/report.json') ? raw.diagnostics : raw.sections[0];
    assert.match(section.sourceHtml, /Second paragraph/);
    assert.equal(section.stylesheets[0].source, '.note {color: red}');
  }
});

test('tampered lazy evidence is rejected when selected and does not force unrelated text windows to hydrate it', async t => {
  const { service, args, root, route, read } = await setup(t, ['<p>First paragraph</p><p>Second paragraph</p>']);
  const registry = service.resources.registry, state = await registry.load(root.source.mount);
  const artifact = state.resources['meta/ir.json'].ebookEvidence.bytes.chunks[0].file;
  assert.match(artifact, /^[a-f\d]{64}\.ebjson$/);
  const path = join(await registry.directory(state.mount), artifact), original = await readFile(path);
  await writeFile(path, Buffer.from('tampered JSON evidence'));
  const continued = await read(root.resourceUri, { offset: 2, limit: 1 });
  assert.equal(continued.lines[0].text, 'Second paragraph');
  await assert.rejects(read(route('meta/ir.json')), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  await assert.rejects(service.exportResource({ ...args, resourceUri: root.resourceUri, exportFormat: 'json' }), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  await writeFile(path, original);
  const recovered = await read(route('meta/ir.json'));
  assert.match(recovered.lines.map(line => line.text).join('\n'), /Second paragraph/);
});

test('lazy metadata continuation keeps its published line width when the service configuration changes', async t => {
  const { services, workspace, worker, args, route, read } = await setup(t, [`<p>${'long source text '.repeat(40)}</p>`]);
  const metadataUri = route('meta/sections/1/report.json'), before = await read(metadataUri);
  const reopened = new DocumentService({ parseTimeoutMs: 30000, readMaxLineLength: 128 }, { workspace, officeWorker: worker });
  services.push(reopened);
  const after = await reopened.readResource({ ...args, resourceUri: metadataUri, limit: 2000 });
  assert.equal(after.totalLines, before.totalLines);
  assert.deepEqual(after.lines, before.lines);
});

});
