import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { zipSync, strToU8 } from 'fflate';
import { DocumentService } from '../dist/document-service.js';
import { exportEbookEvidence } from '../dist/ebook-evidence.js';
import { readEvidence } from '../dist/ebook-evidence-store.js';
import { safeLines } from '../dist/resource-projection-utils.js';

async function setup(t, { repeats = 80, paragraphs = 0, extraHtml = '' } = {}) {
  const extra = Array.from({ length: paragraphs }, (_, index) => `<p>Source paragraph ${index} with quotation &quot; and 雪.</p>`).join('');
  const first = `<html><body><h1 id="top">第一章</h1><p>First paragraph</p><p>Second paragraph</p><p title="${'long 😀 evidence '.repeat(repeats)}">Attribute paragraph</p><a href="two.xhtml#note">Internal note</a>${extra}${extraHtml}</body></html>`;
  const bytes = Buffer.from(zipSync({
    mimetype: strToU8('application/epub+zip'),
    'META-INF/container.xml': strToU8('<container><rootfiles><rootfile full-path="OPS/book.opf"/></rootfiles></container>'),
    'OPS/book.opf': strToU8('<package><metadata><title>Compact evidence</title></metadata><manifest><item id="one" href="one.xhtml" media-type="application/xhtml+xml"/><item id="two" href="two.xhtml" media-type="application/xhtml+xml"/></manifest><spine><itemref idref="one"/><itemref idref="two"/></spine></package>'),
    'OPS/one.xhtml': strToU8(first),
    'OPS/two.xhtml': strToU8('<html><body><h2 id="note">第二章</h2><p>Final reading</p></body></html>'),
  }));
  const workspace = await mkdtemp(join(tmpdir(), 'ebook-compact-evidence-'));
  const worker = { request: async () => { throw Error('Unexpected Office worker request'); }, dispose: async () => {} };
  const service = new DocumentService({ maxLineChars: 160, parseTimeoutMs: 30_000 }, { workspace, officeWorker: worker }), services = [service];
  t.after(async () => { for (const current of services) await current.close(); await rm(workspace, { recursive: true, force: true }); });
  const source = { path: 'compact.epub', identity: 'compact-evidence', scope: 'test', world: 'compact-test', version: 'v1',
    stat: async () => ({ kind: 'file', version: 'v1', size: bytes.length }), open: async function* () { yield bytes; } };
  const args = { source, format: 'epub', workspace }, root = await service.readResource({ ...args, limit: 2000 });
  return { service, services, worker, workspace, args, root, uri: route => root.resourceUri.replace(/reading\.txt$/, route) };
}

test('public compact ebook evidence preserves complete windows, frozen line width, selection and source-map lines', async t => {
  const { service, services, worker, workspace, args, root, uri } = await setup(t);
  assert.ok(root.lines.some(line => line.text === 'First paragraph'));
  assert.ok(root.lines.some(line => line.text === 'Final reading'));
  const reopened = new DocumentService({ maxLineChars: 512, parseTimeoutMs: 30_000 }, { workspace, officeWorker: worker }); services.push(reopened);
  for (const route of ['reading.txt', 'data.json', 'source-map.json', 'sections/1/reading.txt', 'sections/1/meta.json']) {
    const resourceUri = uri(route), full = await service.readResource({ ...args, resourceUri, limit: 2000 });
    let part = await service.readResource({ ...args, resourceUri, limit: 7 }); const lines = [...part.lines];
    while (lines.length < part.totalLines) {
      part = await service.readResource({ ...args, resourceUri, offset: lines.length + 1, limit: 7, cursor: part.cursor });
      lines.push(...part.lines);
    }
    assert.deepEqual(lines, full.lines, `${route}: continuation neither drops nor repeats lines`);
    const after = await reopened.readResource({ ...args, resourceUri, limit: 2000 });
    assert.deepEqual(after.lines, full.lines, `${route}: a later line-width setting does not change frozen offsets`);
    assert.equal(after.totalLines, full.totalLines);
    const exported = await service.exportResource({ ...args, resourceUri, exportFormat: 'json' });
    assert.equal(full.route, route);
    const state = await service.resources.registry.load(full.source.mount);
    assert.equal(exported.selection, state.resources[route].selection);
    assert.equal(exported.representation, state.resources[route].representation);
    const evidence = JSON.parse(exported.files.find(file => file.name === exported.main).data.toString('utf8'));
    if (route === 'source-map.json') {
      assert.equal(evidence.serializerVersion, 'ebook-reading-v13');
      assert.equal(evidence.totalLines, root.totalLines);
      assert.ok(evidence.blocks.some(block => block.locations.some(location => location.section === 2 && location.href === 'OPS/two.xhtml')));
      assert.ok(evidence.blocks.every(block => block.startLine >= 1 && block.endLine <= root.totalLines));
    } else {
      const section = route.endsWith('/meta.json') ? evidence : evidence.sections[0];
      assert.match(section.sourceHtml, /long 😀 evidence/);
    }
  }
});

test('tampered compact source-map evidence is rejected without breaking independent body continuation', async t => {
  const { service, args, root, uri } = await setup(t), registry = service.resources.registry;
  const state = await registry.load(root.source.mount), map = state.resources['source-map.json'];
  const path = join(await registry.directory(state.mount), map.ebookEvidence.bytes.chunks[0]), original = await readFile(path);
  const corrupted = Buffer.from(original); corrupted[corrupted.length - 1] ^= 1; await writeFile(path, corrupted);
  await assert.rejects(service.readResource({ ...args, resourceUri: uri('source-map.json') }), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  await assert.rejects(service.exportResource({ ...args, resourceUri: uri('source-map.json'), exportFormat: 'json' }), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  const body = await service.readResource({ ...args, resourceUri: root.resourceUri, offset: 2, limit: 2 });
  assert.deepEqual(body.lines, root.lines.slice(1, 3));
});

test('ebook JSON windows use bounded byte chunks and reproduce the complete compact source evidence', async t => {
  const { service, args, root, uri } = await setup(t, { repeats: 30_000, paragraphs: 1800 });
  const registry = service.resources.registry, state = await registry.load(root.source.mount);
  const readBytes = registry.bytes.bind(registry), accessed = new Set();
  registry.bytes = async (current, name) => {
    if (name.endsWith('.ebjson')) accessed.add(name);
    return readBytes(current, name);
  };
  const leaves = state.resources;
  assert.equal(leaves['reading.txt'].ebookEvidence.kind, 'book');
  assert.equal(leaves['sections/1/reading.txt'].ebookEvidence.kind, 'section');
  assert.equal(leaves['sections/1/reading.txt'].rawArtifact, undefined);
  assert.equal(leaves['sections/1/meta.json'].ebookEvidence.kind, 'section-meta');
  assert.equal(leaves['sections/1/meta.json'].rawArtifact, undefined);
  const exportBytes = async route => {
    const bundle = await service.exportResource({ ...args, resourceUri: uri(route), exportFormat: 'json' });
    return bundle.files.find(file => file.name === bundle.main).data;
  };
  const data = await exportBytes('data.json');
  assert.deepEqual(await exportBytes('reading.txt'), data);
  const raw = JSON.parse(data);
  const sectionBytes = await exportBytes('sections/1/reading.txt'), chapter = JSON.parse(sectionBytes);
  assert.deepEqual(await exportEbookEvidence(registry, state, leaves['sections/1/reading.txt'].ebookEvidence, undefined, sectionBytes.length), sectionBytes);
  await assert.rejects(exportEbookEvidence(registry, state, leaves['sections/1/reading.txt'].ebookEvidence, undefined, sectionBytes.length - 1), { code: 'DOCUMENT_TOO_LARGE' });
  assert.deepEqual(chapter, {
    schema: raw.schema, metadata: raw.metadata, sections: [raw.sections[0]],
    texts: raw.texts.filter(item => item.locations.some(location => location.section === 1)),
    pictures: [], tables: [],
    ...(raw.linkTargets ? { linkTargets: Object.fromEntries(raw.sections[0].links.flatMap(link => raw.linkTargets[link.href] ? [[link.href, raw.linkTargets[link.href]]] : [])) } : {}),
  });
  for (const route of ['data.json', 'source-map.json', 'sections/1/meta.json']) {
    const bytes = await exportBytes(route), parsed = JSON.parse(bytes);
    assert.deepEqual(bytes, Buffer.from(JSON.stringify(parsed)), `${route}: compact export bytes`);
    if (route === 'sections/1/meta.json') assert.deepEqual(parsed, raw.sections[0]);
    const expected = safeLines(JSON.stringify(parsed, null, 2).split('\n'), 160).lines;
    const evidence = leaves[route].ebookEvidence;
    assert.equal(evidence.lines.textBytes, Buffer.byteLength(expected.join('\n') + '\n'));
    const store = evidence.bytes ?? leaves['data.json'].ebookEvidence.bytes;
    assert.ok(store.chunks.length > 2, `${route}: meaningful multi-chunk fixture`);
    let cursor;
    for (const [offset, limit] of [[1, 40], [115, 50], [129, 50], [2045, 40], [expected.length - 20, 50]]) {
      accessed.clear();
      const result = await service.readResource({ ...args, resourceUri: uri(route), offset, limit, cursor });
      assert.equal(result.totalLines, expected.length);
      assert.deepEqual(result.lines, expected.slice(offset - 1, offset - 1 + limit).map((text, index) => ({ number: offset + index, text })), `${route} at ${offset}`);
      assert.ok(accessed.size > 0 && accessed.size <= 2 && accessed.size < store.chunks.length, `${route}: touched ${accessed.size}/${store.chunks.length} chunks`);
      if (cursor) assert.equal(result.cursor, cursor);
      cursor = result.cursor;
    }
    accessed.clear();
    const eof = await service.readResource({ ...args, resourceUri: uri(route), offset: expected.length + 1, limit: 40, cursor });
    assert.deepEqual(eof.lines, []);
    assert.equal(accessed.size, 0);
    await assert.rejects(service.readResource({ ...args, resourceUri: uri(route), offset: expected.length + 2, limit: 40, cursor }), {
      code: 'DOCUMENT_OFFSET_OUT_OF_RANGE',
    });
    assert.equal(accessed.size, 0);
  }
  const lateChunk = leaves['data.json'].ebookEvidence.bytes.chunks.at(-1);
  const badIndex = structuredClone(leaves['data.json'].ebookEvidence);
  badIndex.bytes.chunks[badIndex.bytes.chunks.length - 1] = 'source.bin';
  const reader = readEvidence(registry, state, badIndex.bytes);
  assert.equal((await reader.lines(badIndex.lines, 0, { offset: 1, limit: 40 })).length, 40);
  await assert.rejects(reader.compact([0, badIndex.bytes.size]), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  badIndex.lines.checkpoints[1] = badIndex.lines.end;
  await assert.rejects(reader.lines(badIndex.lines, 0, { offset: 1, limit: 40 }), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });

  const path = join(await registry.directory(state.mount), lateChunk), original = await readFile(path);
  const corrupted = Buffer.from(original);
  corrupted[corrupted.length - 1] ^= 1;
  await writeFile(path, corrupted);
  const first = await service.readResource({ ...args, resourceUri: uri('data.json'), limit: 40 });
  assert.equal(first.lines.length, 40);
  await assert.rejects(exportBytes('data.json'), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
});

test('a reopened ebook bounds full evidence exports using its current budget and keeps windows readable', async t => {
  const { service, services, worker, workspace, args, root, uri } = await setup(t, { repeats: 30_000 });
  const state = await service.resources.registry.load(root.source.mount), data = state.resources['data.json'].ebookEvidence;
  const reopen = maxArtifactBytes => {
    const reopened = new DocumentService({ maxLineChars: 160, maxArtifactBytes, parseTimeoutMs: 30_000 }, { workspace, officeWorker: worker });
    services.push(reopened);
    return reopened;
  };
  const small = reopen(128 * 1024), registry = small.resources.registry;
  const readBytes = registry.bytes.bind(registry), accessed = new Set();
  registry.bytes = async (current, name) => {
    if (name.endsWith('.ebjson')) accessed.add(name);
    return readBytes(current, name);
  };
  for (const route of ['data.json', 'sections/1/meta.json']) {
    const window = await small.readResource({ ...args, resourceUri: uri(route), offset: 129, limit: 40 });
    assert.equal(window.lines.length, 40);
    assert.ok(window.totalLines > 169);
  }
  accessed.clear();
  for (const route of ['data.json', 'sections/1/meta.json']) {
    await assert.rejects(small.exportResource({ ...args, resourceUri: uri(route), exportFormat: 'text' }), {
      code: 'DOCUMENT_TOO_LARGE', stage: 'export',
    });
  }
  assert.equal(accessed.size, 0);
  for (const route of ['reading.txt', 'sections/1/reading.txt']) {
    const request = { ...args, resourceUri: uri(route), include_assets: false };
    const markdown = await small.exportResource({ ...request, exportFormat: 'markdown' });
    assert.match(markdown.files.find(file => file.name === markdown.main).data.toString('utf8'), /First paragraph/);
    assert.equal(accessed.size, 0);
    await assert.rejects(small.exportResource({ ...request, exportFormat: 'html' }), {
      code: 'DOCUMENT_TOO_LARGE', stage: 'export',
    });
    accessed.clear();
  }
  const compactOnly = reopen(data.bytes.compactSize);
  const request = { ...args, resourceUri: uri('data.json') };
  const json = await compactOnly.exportResource({ ...request, exportFormat: 'json' });
  assert.equal(json.files.find(file => file.name === json.main).data.length, data.bytes.compactSize);
  await assert.rejects(compactOnly.exportResource({ ...request, exportFormat: 'text' }), {
    code: 'DOCUMENT_TOO_LARGE', stage: 'export',
  });
  const navigation = await compactOnly.readNavigation(request);
  assert.equal(navigation.lines.length, data.lines.total);
});

test('ebook JSON windows stop at the printed byte cap before reading an unrelated later chunk', async t => {
  const { service, services, worker, workspace, args, root, uri } = await setup(t, { repeats: 30_000, paragraphs: 1800 });
  const route = 'data.json', resourceUri = uri(route);
  const bundle = await service.exportResource({ ...args, resourceUri, exportFormat: 'json' });
  const exported = JSON.parse(bundle.files.find(file => file.name === bundle.main).data);
  const expected = safeLines(JSON.stringify(exported, null, 2).split('\n'), 160).lines;
  const maxOutputBytes = 120;
  const reopened = new DocumentService({ maxLineChars: 160, maxOutputBytes, parseTimeoutMs: 30_000 }, { workspace, officeWorker: worker });
  services.push(reopened);
  const registry = reopened.resources.registry, state = await registry.load(root.source.mount);
  const store = state.resources[route].ebookEvidence.bytes;
  assert.ok(store.chunks.length > 3);
  const path = join(await registry.directory(state.mount), store.chunks[2]);
  const bad = await readFile(path);
  bad[bad.length - 1] ^= 1;
  await writeFile(path, bad);

  const readBytes = registry.bytes.bind(registry), seen = new Set();
  registry.bytes = async (current, name) => {
    if (name.endsWith('.ebjson')) seen.add(name);
    return readBytes(current, name);
  };
  const longLine = expected.findIndex((line, index) => line.startsWith('[continued] ') &&
    Buffer.byteLength(`${index + 1}: ${line}\n`) > maxOutputBytes) + 1;
  assert.ok(longLine > 1);
  let cursor;
  for (const offset of [1, longLine]) {
    const wanted = [];
    let size = 0;
    for (let index = offset - 1; index < offset + 1999; index++) {
      const text = expected[index], number = index + 1;
      size += Buffer.byteLength(`${number}: ${text}\n`);
      if (wanted.length && size > maxOutputBytes) break;
      wanted.push({ number, text });
    }
    seen.clear();
    const window = await reopened.readResource({ ...args, resourceUri, offset, limit: 2000, cursor });
    assert.deepEqual(window.lines, wanted);
    assert.ok(window.lines.length < 40);
    assert.deepEqual([...seen], [store.chunks[0]]);
    cursor = window.cursor;
  }
  await assert.rejects(reopened.exportResource({ ...args, resourceUri, exportFormat: 'json' }), {
    code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH',
  });
});

test('large ebook table data accepts a late first window and exports full cell and nested table evidence', async t => {
  const value = 'quoted " wording / 😀 雪 '.repeat(45);
  const rows = Array.from({ length: 360 }, (_, index) => `<tr><td>${value}cell ${index}</td><td>label ${index}</td></tr>`).join('');
  const inner = '<table><tr><td>Nested table source</td></tr></table>';
  const { service, args, root, uri } = await setup(t, { extraHtml: `<table><tr><td>before${inner}after</td><td>header</td></tr>${rows}</table>` });
  const registry = service.resources.registry, state = await registry.load(root.source.mount);
  const route = 'body/tables/1/data.json', resourceUri = uri(route), leaf = state.resources[route], evidence = leaf.ebookEvidence;
  assert.equal(evidence.kind, 'json');
  assert.deepEqual(leaf.lines, []);
  assert.equal(leaf.artifactText, undefined);
  assert.ok(evidence.bytes.chunks.length > 4);
  assert.equal(state.resources['body/tables/2/data.json'].ebookEvidence.bytes.chunks.length, 1);

  const bundle = await service.exportResource({ ...args, resourceUri, exportFormat: 'json' });
  const bytes = bundle.files.find(file => file.name === bundle.main).data;
  const table = JSON.parse(bytes);
  assert.deepEqual(bytes, Buffer.from(JSON.stringify(table)));
  assert.equal(table.data.num_rows, 361);
  assert.equal(table.data.table_cells.length, 722);
  assert.equal(table.data.table_cells.at(-2).text, value + 'cell 359');
  assert.equal(table.nestedTableData[0].data.table_cells[0].text, 'Nested table source');
  assert.equal(table.nestedTableData[0].self_ref, table.nestedTables[0].self_ref);
  assert.ok(table.projection);
  const portable = await service.exportResource({ ...args, resourceUri, exportFormat: 'html', include_assets: false });
  const html = portable.files.find(file => file.name === portable.main).data.toString('utf8');
  assert.equal((html.match(/<table>/g) ?? []).length, 2);
  assert.match(html, /before<table>/);
  assert.match(html, /Nested table source/);
  const expected = safeLines(JSON.stringify(table, null, 2).split('\n'), 160).lines;

  const readBytes = registry.bytes.bind(registry), accessed = new Set();
  registry.bytes = async (current, name) => {
    if (name.endsWith('.ebjson')) accessed.add(name);
    return readBytes(current, name);
  };
  let cursor;
  for (const [offset, limit] of [[Math.floor(expected.length * 0.82), 40], [Math.floor(expected.length / 2), 50], [1, 40]]) {
    accessed.clear();
    const window = await service.readResource({ ...args, resourceUri, offset, limit, cursor });
    assert.equal(window.totalLines, expected.length);
    assert.deepEqual(window.lines, expected.slice(offset - 1, offset - 1 + limit).map((text, index) => ({ number: offset + index, text })));
    assert.ok(accessed.size > 0 && accessed.size <= 2);
    if (cursor) assert.equal(window.cursor, cursor);
    cursor = window.cursor;
  }
  const invalid = structuredClone(evidence);
  invalid.lines.checkpoints[1] = invalid.lines.end;
  accessed.clear();
  await assert.rejects(readEvidence(registry, state, invalid.bytes).lines(invalid.lines, 0, { offset: 1, limit: 40 }), {
    code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH',
  });
  assert.equal(accessed.size, 0);
});
