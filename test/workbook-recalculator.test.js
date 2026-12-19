import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdir, mkdtemp, writeFile, readFile, readdir, rm, symlink } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { crc32, deflateRawSync } from 'node:zlib';
import { DocumentService } from '../dist/document-service.js';
import { recalculateWorkbook } from '../dist/xlsx/workbook-recalculator.js';
import { parseResourceUri } from '../dist/resource-registry.js';
import { mergeRecalculatedWorkbook } from '../dist/xlsx/workbook-results.js';

function archive() {
  const entries = [
    ['[Content_Types].xml', '<Types><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>'],
    ['_rels/.rels', '<Relationships/>'], ['xl/workbook.xml', '<workbook/>'],
  ];
  const locals = [], directory = [];
  let offset = 0;
  for (const [filename, text] of entries) {
    const name = Buffer.from(filename), content = Buffer.from(text), packed = deflateRawSync(content), crc = crc32(content);
    const local = Buffer.alloc(30); local.writeUInt32LE(0x04034b50); local.writeUInt16LE(20, 4); local.writeUInt16LE(8, 8);
    local.writeUInt32LE(crc, 14); local.writeUInt32LE(packed.length, 18); local.writeUInt32LE(content.length, 22); local.writeUInt16LE(name.length, 26);
    locals.push(local, name, packed);
    const central = Buffer.alloc(46); central.writeUInt32LE(0x02014b50); central.writeUInt16LE(20, 4); central.writeUInt16LE(20, 6); central.writeUInt16LE(8, 10);
    central.writeUInt32LE(crc, 16); central.writeUInt32LE(packed.length, 20); central.writeUInt32LE(content.length, 24); central.writeUInt16LE(name.length, 28); central.writeUInt32LE(offset, 42);
    directory.push(central, name); offset += local.length + name.length + packed.length;
  }
  const central = Buffer.concat(directory), end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50); end.writeUInt16LE(entries.length, 8); end.writeUInt16LE(entries.length, 10); end.writeUInt32LE(central.length, 12); end.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, central, end]);
}
const output = archive();
const raw = { sheets: [{ name: 'Sheet1', cells: [{ address: 'B2', formula: 'A2*2', cached: { kind: 'number', value: 6 } }] }], valueOrigin: 'normalized-file' };

function book(value = '11') {
  return { dateSystem: '1900', valueOrigin: 'source-file', sheets: [{ name: 'Data', order: 1, expanded: true, state: 'visible', merges: [],
    cells: [{ address: 'A1', kind: 'number', value: '10' }, { address: 'B1', kind: 'formula', formula: '=A1*2', cached: { status: 'present', kind: 'number', value } }] }] };
}

function installBooks(h, sourceBook, calculatedBook = sourceBook) {
  const request = h.worker.request;
  h.worker.request = async (op, data) => {
    if (op === 'health') return { workbookFingerprint: 'parser' };
    const result = await request(op, data);
    if (op === 'parse') await writeFile(join(data.outputDir, 'document.json'), JSON.stringify(data.valueOrigin === 'normalized-file' ? calculatedBook : sourceBook));
    return result;
  };
}

test('formula-free workbooks keep existing reading and do not offer or execute recalculation', async t => {
  const h = await harness(t), raw = book(); raw.sheets[0].cells.pop(); installBooks(h, raw);
  const args = { source: h.source, format: 'xlsx' };
  const read = await h.service.readResource(args);
  assert.doesNotMatch(read.lines.map(line => line.text).join('\n'), /formula-details|recalculated\//);
  await assert.rejects(h.service.readResource({ ...args, resourceUri: read.root + '/recalculated/reading.txt' }), { code: 'DOCUMENT_INVALID_ARGUMENT' });
  assert.equal(h.calls.filter(([op]) => op === 'recalculate').length, 0);
  await assert.rejects(h.service.resolveResource({ uri: read.root + '/recalculated/unknown.bin' }), { code: 'DOCUMENT_INVALID_URI' });
});

test('arbitrary frozen range details are lazy before and after recalculation', async t => {
  const h = await harness(t, { grid: { maxOutputColumns: 100, cellContentWidth: 80 } });
  const source = book(), output = book();
  source.sheets[0].cells = ['A1', 'B1', 'C1', 'D1'].map(address => ({ address, kind: 'formula', formula: '=1', cached: { status: 'missing' } }));
  output.sheets[0].cells = source.sheets[0].cells.map(cell => ({ ...cell, cached: { kind: 'number', status: 'present', value: '1' } }));
  const hidden = { name: 'Hidden', order: 2, expanded: false, state: 'hidden' };
  source.sheets.push(hidden);
  output.sheets.push(hidden);
  installBooks(h, source, output);
  const args = { source: h.source, format: 'xlsx', limit: 200 };
  const read = await h.service.readResource({ ...args, selection: { sheet: 'Data', range: 'A1:D1' } });
  const registry = h.service.resources.registry;
  const before = await registry.load(read.source.mount);
  const route = 'meta/sheets/1/ranges/A1:B1/report.json';
  assert.equal(before.resources[route], undefined);
  const range = await h.service.readResource({ ...args, resourceUri: registry.uri(read.source.mount, 'recalculated/' + route) });
  const data = JSON.parse(range.lines.map(line => line.text).join('\n')).workbook;
  assert.deepEqual(data.selection, { sheet: 'Data', range: 'A1:B1' });
  assert.deepEqual(data.sheets[0].cells.map(cell => cell.address), ['A1', 'B1']);
  const after = await registry.load(read.source.mount);
  assert.equal(after.resources[route], undefined);
  assert.equal(after.resources['recalculated/' + route], undefined);
});

test('export of a frozen range retains trailing missing rows inside a sheet-selected mount', async t => {
  const h = await harness(t), raw = book(); raw.selection = { sheet: 'Data' };
  raw.sheets[0].cells = [
    { address: 'A1', kind: 'formula', formula: '=1', cached: { status: 'present', kind: 'number', value: '1' } },
    { address: 'A81', kind: 'number', value: '81' },
  ];
  installBooks(h, raw);
  const args = { source: h.source, format: 'xlsx', selection: { sheet: 'Data' } };
  const read = await h.service.readResource(args);
  const uri = h.service.resources.registry.uri(read.source.mount, 'meta/sheets/1/ranges/A1:A40/report.json');
  for (const prefix of ['', 'recalculated/']) {
    if (prefix) await h.service.readResource({ ...args, selection: undefined, resourceUri: `${read.root}/${prefix}${read.route}` });
    const exported = await h.service.exportResource({ ...args, selection: undefined, resourceUri: uri.replace('/meta/', `/${prefix}meta/`), exportFormat: 'csv', includeEvidence: true });
    assert.equal(exported.mainFiles[0].data.toString().split('\r\n').length, 41);
    assert.equal(JSON.parse(exported.evidenceFiles.find(file => file.name === 'semantics.json').data).sourceRange, 'A1:A40');
  }
});

test('recalculated resources use a route and reject URI queries', () => {
  const mount = 'r_0123456789abcdef01234567';
  const route = 'recalculated/meta/sheets/1/cells/B1.json';
  const uri = 'docio://' + mount + '/' + route;
  const parsed = parseResourceUri(uri);
  assert.deepEqual({ mount: parsed.mount, route: parsed.route }, { mount, route });
  for (const query of ['?', '?other=true', '?recalculate=true', '?recalculate=false']) {
    assert.throws(() => parseResourceUri(uri + query), { code: 'DOCUMENT_INVALID_URI' });
  }
});

test('formula mapping preserves source expressions and saved caches, and exposes engine errors', () => {
  const source = book(), output = book('20');
  output.sheets[0].cells[1].formula = '=A1*2+0';
  const merged = mergeRecalculatedWorkbook(source, output, { engineFingerprint: 'engine' });
  assert.equal(merged.sheets[0].cells[1].formula, '=A1*2');
  assert.equal(merged.sheets[0].cells[1].cached.value, '11');
  assert.equal(merged.sheets[0].cells[1].recalculated.value, '20');
  output.sheets[0].cells[1].cached = { status: 'error', kind: 'error', value: '#NAME?' };
  assert.equal(mergeRecalculatedWorkbook(source, output, {}).sheets[0].cells[1].recalculated.value, '#NAME?');
  output.sheets[0].cells[1].kind = 'number';
  assert.throws(() => mergeRecalculatedWorkbook(source, output, {}), { code: 'DOCUMENT_INVALID_OUTPUT' });
});

test('recalculation preserves source formula ranges, comments and the extent of annotation-only coordinates', () => {
  const source = book(), output = book('20');
  const note = { kind: 'note', text: 'Source comment' };
  source.sheets[0].cells[0].comments = [note];
  source.sheets[0].cells.push({ address: 'D4', kind: 'missing', comments: [note] });
  const formulaRange = { type: 'shared', anchor: 'B1', range: 'B1:B4', anchorOutsideSelection: false, expansion: 'selected-followers-expanded' };
  source.sheets[0].formulaRanges = [formulaRange];
  output.sheets[0].cells[0].comments = [{ kind: 'note', text: 'Engine comment' }];
  output.sheets[0].contentRange = 'A1:B1';
  output.sheets[0].formulaRanges = [];
  const { sheets: [sheet] } = mergeRecalculatedWorkbook(source, output, {});
  assert.deepEqual(sheet.cells[0].comments, [note]);
  assert.deepEqual(sheet.cells.at(-1), { address: 'D4', kind: 'missing', comments: [note] });
  assert.deepEqual(sheet.formulaRanges, [formulaRange]);
  assert.equal(sheet.contentRange, 'A1:D4');
});

test('formula legend and lazy details freeze recalculated root/cell/range with source intact', async t => {
  const h = await harness(t);
  const request = h.worker.request;
  h.worker.request = async (op, data) => {
    if (op === 'health') return { workbookFingerprint: 'parser' };
    const result = await request(op, data);
    if (op === 'parse') await writeFile(join(data.outputDir, 'document.json'), JSON.stringify(book(data.valueOrigin === 'normalized-file' ? '20' : '11')));
    return result;
  };
  const args = { source: h.source, format: 'xlsx', limit: 200 };
  const first = await h.service.readResource(args);
  const recalculatedUri = first.root + '/recalculated/reading.txt';
  await assert.rejects(h.service.exportResource({ ...args, resourceUri: recalculatedUri, exportFormat: 'json', recalculate: false }), { code: 'INVALID_ARGS' });
  assert.equal(h.calls.filter(([op]) => op === 'recalculate').length, 0);
  const body = first.lines.map(line => line.text).join('\n');
  assert.doesNotMatch(body, /cachedValue\{=FORMULA\}/);
  assert.deepEqual(first.alerts.find(a => a.code === 'WORKBOOK_FORMULA_LEGEND')?.lines, [{ start: 2, end: 2 }]);
  assert.match(body, /B1=11\{=A1\*2\}/);
  const registry = h.service.resources.registry;
  const rangeUri = registry.uri(first.source.mount, 'recalculated/meta/sheets/1/ranges/A1:B1/report.json');
  const cellUri = registry.uri(first.source.mount, 'recalculated/meta/sheets/1/cells/B1.json');
  const [calculated, cell] = await Promise.all([
    h.service.readResource({ ...args, resourceUri: recalculatedUri }),
    h.service.readResource({ ...args, resourceUri: cellUri }),
  ]);
  assert.match(calculated.resourceUri, /\/recalculated\/reading.txt$/);
  assert.match(calculated.lines.map(line => line.text).join('\n').replace(/[\s|]/g, ''), /B1=20\{=A1\*2\}\[saved11\]/);
  const cellData = JSON.parse(cell.lines.map(line => line.text).join('\n'));
  assert.equal(cellData.formula, '=A1*2'); assert.equal(cellData.cached.value, '11'); assert.equal(cellData.recalculated.value, '20');
  const range = await h.service.readResource({ ...args, resourceUri: rangeUri });
  assert.match(range.resourceUri, /\/recalculated\/meta\/sheets\/1\/ranges\//);
  const again = await h.service.readResource({ ...args, resourceUri: first.resourceUri });
  assert.deepEqual(again.lines, first.lines);
  assert.equal(h.calls.filter(([op]) => op === 'recalculate').length, 1);
  const paged = await h.service.readResource({ ...args, resourceUri: calculated.resourceUri, limit: 1 });
  assert.equal(paged.resourceUri, calculated.resourceUri);
  assert.equal(paged.facts.recalculated, true);
  const following = await h.service.readResource({ ...args, resourceUri: paged.resourceUri, offset: 2 });
  assert.equal(following.lines[0].number, 2);
  assert.equal(h.calls.filter(([op]) => op === 'recalculate').length, 1);
  await h.service.close();
  const reopened = new DocumentService({}, { workspace: h.service.workspace, officeWorker: { request() { throw new Error('No engine/worker on replay'); }, async dispose() {} } });
  t.after(() => reopened.close());
  const replay = await reopened.readResource({ ...args, resourceUri: cell.resourceUri });
  assert.deepEqual(replay.lines, cell.lines);
});

test('a later window of the recalculated view reads the published set without recalculating or locking', async t => {
  const h = await harness(t);
  installBooks(h, book('11'), book('20'));
  const args = { source: h.source, format: 'xlsx' };
  const first = await h.service.readResource({ ...args, limit: 200 });
  const recalculatedUri = first.root + '/recalculated/reading.txt';
  const calculated = await h.service.readResource({ ...args, resourceUri: recalculatedUri, limit: 1 });
  assert.match(calculated.resourceUri, /\/recalculated\/reading\.txt$/);
  assert.equal(calculated.source.version, first.source.version);
  assert.notEqual(calculated.resourceUri, first.resourceUri);
  const resources = h.service.resources, registry = resources.registry;
  const directory = await registry.directory((await registry.load(first.source.mount)).mount);
  const before = await readFile(join(directory, 'registry.json'));
  const { recalculate } = resources, { locked } = registry;
  resources.recalculate = async () => assert.fail('the published recalculated reading was recalculated again');
  registry.locked = async () => assert.fail('a window of the published recalculated reading took the mount lock');
  try {
    const next = await h.service.readResource({ ...args, resourceUri: recalculatedUri, offset: 2, limit: 2 });
    assert.equal(next.resourceUri, calculated.resourceUri);
    assert.deepEqual(next.lines.map(line => line.number), [2]);
    assert.equal(next.source.version, calculated.source.version);
  } finally {
    resources.recalculate = recalculate; registry.locked = locked;
  }
  assert.deepEqual(await readFile(join(directory, 'registry.json')), before);
  assert.equal(h.calls.filter(([op]) => op === 'recalculate').length, 1);
});

test('a recalculated range inherits selected source evidence when reusing a calculated root', async t => {
  const h = await harness(t);
  const request = h.worker.request;
  const archive = { name: 'Archive', order: 2, state: 'veryHidden', type: 'worksheet', expanded: false, coverage: 'not-selected' };
  const styledBlank = { address: 'C1', kind: 'blank', fill: '#00FF00' };
  h.worker.request = async (op, data) => {
    if (op === 'health') return { workbookFingerprint: 'parser' };
    const result = await request(op, data);
    if (op === 'parse') {
      const workbook = book(data.valueOrigin === 'normalized-file' ? '20' : '11');
      workbook.sheets.push(archive);
      workbook.sheets[0].selectedRange = data.selection?.range;
      if (data.selection?.range) {
        workbook.sheets[0].cells[1].formulaKind = 'shared';
        workbook.sheets[0].cells.push(styledBlank);
      }
      await writeFile(join(data.outputDir, 'document.json'), JSON.stringify(workbook));
    }
    return result;
  };
  const args = { source: h.source, format: 'xlsx', limit: 200 };
  const saved = await h.service.readResource(args);
  await h.service.readResource({ ...args, resourceUri: saved.root + '/recalculated/reading.txt' });
  const route = 'recalculated/sheets/1/ranges/A1:C1/';
  const selected = await h.service.readResource({ ...args, resourceUri: `${saved.root}/${route}reading.txt` });
  assert.equal(selected.part.range, 'A1:C1');
  const exported = await h.service.exportResource({ ...args, resourceUri: `${saved.root}/recalculated/meta/sheets/1/ranges/A1:C1/ir.json`, exportFormat: 'json' });
  const evidence = JSON.parse(exported.mainFiles.find(file => file.name === exported.main).data);
  assert.deepEqual(evidence.selection, { sheet: 'Data', range: 'A1:C1' });
  assert.deepEqual(evidence.sheets[1], archive);
  assert.equal(evidence.sheets[0].cells[1].cached.value, '11');
  assert.equal(evidence.sheets[0].cells[1].recalculated.value, '20');
  assert.equal(evidence.sheets[0].cells[1].formulaKind, 'shared');
  assert.deepEqual(evidence.sheets[0].cells[2], styledBlank);
  assert.equal(h.calls.filter(([op]) => op === 'recalculate').length, 1);
});

async function harness(t, config = {}) {
  const workspace = await mkdtemp(join(tmpdir(), 'dsh-recalculate-unit-'));
  const calls = [];
  const input = Buffer.from('immutable input inspected by mock worker');
  const source = { identity: 'source-id', path: 'source.xlsx', scope: 'workbook-session', version: 'v1',
    stat: async () => ({ kind: 'file', version: 'v1', size: input.length }), open: async function* () { yield input; } };
  const worker = { cleanupFailure: undefined, dispose: async () => {}, request: async (op, request) => {
    calls.push([op, request]);
    if (op === 'inspect') return { warnings: [] };
    assert.equal(op, 'parse');
    await writeFile(join(request.outputDir, 'document.json'), JSON.stringify(raw));
    await writeFile(join(request.outputDir, 'view.txt'), 'recalculated\n');
    await writeFile(join(request.outputDir, 'line-index.json'), JSON.stringify({ totalLines: 1, blocks: [] }));
    return { artifacts: { document: 'document.json', view: 'view.txt', index: 'line-index.json' },
      format: 'xlsx', parserFingerprint: 'parser', serializerVersion: 'serializer', pageCount: null,
      locationKind: 'worksheet-cell', coverage: {}, totalLines: 1, warnings: [], selection: request.selection ?? {} };
  } };
  const provider = { generation: 'office-generation', outputDirectory: join(workspace, 'host-output'), async recalculate(request, signal) {
    calls.push(['recalculate', request]);
    const staged = await request.source.read(signal, input.length);
    assert.deepEqual(staged, { bytes: input, version: 'v1' });
    return save(request, output);
  } };
  async function save(request, bytes, root = provider.outputDirectory) {
    await mkdir(root, { recursive: true });
    const path = join(root, request.output.name);
    await writeFile(path, bytes);
    return { path, bytes: Buffer.byteLength(bytes), missingFonts: [] };
  }
  const service = new DocumentService({ ...config }, { workspace, officeWorker: worker, workbookWorker: worker, rendererWorker: worker, provider });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  return { service, source, provider, worker, calls, input, save, workspace };
}

test('recalculation inspects format before engine, recalculates all sheets and bounds parsing to selection', async t => {
  const { service, source, calls, provider } = await harness(t);
  const result = await recalculateWorkbook(service, source, { sheet: 'Sheet1', range: 'B2:B2' });
  assert.deepEqual(result.raw, raw);
  assert.equal(result.metadata.engineGeneration, provider.generation);
  assert.match(result.metadata.engineFingerprint, /^[a-f\d]{64}$/);
  assert.equal(result.metadata.outputSha256, createHash('sha256').update(output).digest('hex'));
  assert.equal(result.metadata.explicitRecalculation, true);
  assert.ok(Number.isFinite(Date.parse(result.metadata.calculatedAt)));
  assert.deepEqual(calls.map(([op]) => op), ['inspect', 'recalculate', 'inspect', 'parse']);
  const [, request] = calls[1];
  assert.deepEqual(Object.keys(request).sort(), ['extension', 'format', 'output', 'source']);
  assert.equal(request.output.owner, source.scope);
  assert.match(request.output.name, /^recalculate-[\da-f-]{36}\.xlsx$/);
  assert.equal(request.extension, 'xlsx');
  assert.equal(request.format, 'xlsx');
  assert.deepEqual(calls[3][1].selection, { sheet: 'Sheet1', range: 'B2' });
  const providerFile = join(provider.outputDirectory, request.output.name);
  assert.notEqual(calls[3][1].source, providerFile);
  assert.deepEqual(await readFile(providerFile), output);
  assert.deepEqual(await readdir(join(service.root, 'jobs')), []);
});

test('recalculation uses original workbook content without a safety opt-in', async t => {
  const h = await harness(t);
  const request = h.worker.request;
  h.worker.request = async (op, ...args) => {
    const result = await request(op, ...args);
    if (op === 'inspect') return { warnings: ['Preserved embedded and external source content.'] };
    return result;
  };
  const result = await recalculateWorkbook(h.service, h.source, undefined);
  assert.deepEqual(result.raw, raw);
  assert.ok(h.calls.some(([op]) => op === 'recalculate'));
});

test('invalid and oversized recalculated output never reaches parsing', async t => {
  for (const kind of ['invalid', 'oversized']) {
    const h = await harness(t, kind === 'oversized' ? { maxArtifactBytes: 4 } : {});
    h.provider.recalculate = async (request, signal) => {
      await request.source.read(signal, h.input.length);
      return h.save(request, kind === 'invalid' ? 'not a workbook' : output);
    };
    await assert.rejects(recalculateWorkbook(h.service, h.source, undefined), error => kind === 'invalid'
      ? error.code === 'DOCUMENT_INVALID_OUTPUT'
      : error.code === 'DOCUMENT_TOO_LARGE' && error.details.actual === output.length && error.details.limit === 4);
    assert.ok(!h.calls.some(([op]) => op === 'parse'));
    assert.deepEqual(await readdir(join(h.service.root, 'jobs')), []);
  }
});

test('recalculation rejects an unsafe, missing, unsolicited, or inconsistent Host output before parsing', async t => {
  for (const kind of ['outside', 'junction', 'directory', 'missing', 'length', 'unsolicited', 'other-request']) {
    const h = await harness(t);
    h.provider.recalculate = async (request, signal) => {
      if (kind === 'unsolicited') return h.save(request, output);
      await request.source.read(signal, h.input.length);
      const store = h.provider.outputDirectory;
      const outside = join(h.workspace, 'outside-output');
      const path = join(store, request.output.name);
      if (kind === 'outside') return h.save(request, output, outside);
      if (kind === 'other-request') return h.save({ ...request, output: { ...request.output, name: 'other-request.xlsx' } }, output);
      if (kind === 'junction') {
        await h.save(request, output, outside);
        await mkdir(store);
        const link = join(store, 'link');
        await symlink(outside, link, process.platform === 'win32' ? 'junction' : 'dir');
        return { path: join(link, request.output.name), bytes: output.length, missingFonts: [] };
      }
      if (kind === 'directory') await mkdir(path, { recursive: true });
      if (kind === 'length') await h.save(request, output);
      return { path, bytes: output.length + 1, missingFonts: [] };
    };
    await assert.rejects(recalculateWorkbook(h.service, h.source, undefined), { code: 'DOCUMENT_INVALID_OUTPUT', stage: 'recalculate' }, kind);
    assert.ok(!h.calls.some(([op]) => op === 'parse'));
  }
});

test('source and provider changes reject recalculation before parsing the output', async t => {
  const changed = await harness(t);
  const recalculate = changed.provider.recalculate.bind(changed.provider);
  changed.provider.recalculate = async (...args) => {
    const result = await recalculate(...args);
    changed.source.stat = async () => ({ kind: 'file', version: 'v2' });
    return result;
  };
  await assert.rejects(recalculateWorkbook(changed.service, changed.source, undefined), { code: 'DOCUMENT_SOURCE_CHANGED' });

  const replaced = await harness(t);
  replaced.provider.recalculate = async request => {
    const result = await replaced.save(request, output);
    replaced.provider.generation = 'replacement';
    return result;
  };
  await assert.rejects(recalculateWorkbook(replaced.service, replaced.source, undefined), { code: 'DOCUMENT_BACKEND_CHANGED', stage: 'recalculate' });
  assert.ok(!replaced.calls.some(([op]) => op === 'parse'));
});

test('malformed worker output rejects results and worker cleanup failure retains owned snapshots', async t => {
  const malformed = await harness(t);
  const request = malformed.worker.request;
  malformed.worker.request = async (op, ...args) => { const result = await request(op, ...args); if (op === 'parse') await writeFile(join(args[0].outputDir, 'document.json'), '{}'); return result; };
  await assert.rejects(recalculateWorkbook(malformed.service, malformed.source, undefined), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  const retained = await harness(t);
  retained.worker.cleanupFailure = new Error('shutdown unverified');
  retained.provider.recalculate = async () => { throw Object.assign(new Error('private engine diagnostic'), { code: 'failed' }); };
  await assert.rejects(recalculateWorkbook(retained.service, retained.source, undefined), error => error.code === 'DOCUMENT_CONVERSION_FAILED' && !error.message.includes('private engine diagnostic'));
  assert.equal((await readdir(join(retained.service.root, 'jobs'))).length, 1);
});

test('recalculation forwards cancellation and releases the caller-owned staged input', async t => {
  const h = await harness(t);
  const cancel = new AbortController();
  let entered;
  const started = new Promise(resolve => { entered = resolve; });
  h.provider.recalculate = async (request, signal) => {
    const { bytes } = await request.source.read(signal, h.input.length);
    entered();
    await new Promise(resolve => signal.addEventListener('abort', resolve, { once: true }));
    assert.deepEqual(bytes, h.input);
    throw signal.reason;
  };
  const work = recalculateWorkbook(h.service, h.source, undefined, cancel.signal);
  await started;
  cancel.abort();
  await assert.rejects(work, { code: 'FS_ABORTED' });
  assert.deepEqual(await readdir(join(h.service.root, 'jobs')), []);
});

test('recalculation maps missing Host capability, queue capacity, and timeout', async t => {
  const h = await harness(t);
  delete h.provider.recalculate;
  await assert.rejects(recalculateWorkbook(h.service, h.source, undefined), { code: 'DOCUMENT_BACKEND_UNAVAILABLE', stage: 'recalculate' });
  for (const [code, expected] of [['busy', 'DOCUMENT_BUSY'], ['timeout', 'DOCUMENT_TIMEOUT']]) {
    h.provider.recalculate = async () => { throw Object.assign(new Error('sensitive'), { code }); };
    await assert.rejects(recalculateWorkbook(h.service, h.source, undefined), { code: expected, stage: 'recalculate' });
  }
});
