import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, writeFile, readFile, readdir, rm, mkdir } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { OfficePdfAdapter } from '../dist/office/office-pdf-adapter.js';
import { SingleFlight } from '../dist/cache.js';
import zlib, { crc32, deflateRawSync } from 'node:zlib';
import { syncBuiltinESMExports } from 'node:module';
import { createHash } from 'node:crypto';
import { HostOfficeFiles } from '../dist/office/host-office-files.js';
import { OfficeHost } from '../dist/office/office-host.js';
import { validateOoxmlOutput } from '../dist/office/office-package-validation.js';
import { zipMemberChunks } from '../dist/zip-inflate.js';

const pdf = Buffer.from('%PDF-1.7\nsynthetic');
const tick = () => new Promise(resolve => setImmediate(resolve));

test('small ZIP members report allocation failure without retrying in the streaming decoder', async t => {
  const original = Buffer.from('small ZIP member');
  const packed = deflateRawSync(original);
  const mock = t.mock.method(zlib, 'inflateRawSync', () => { throw Object.assign(new Error('allocation failed'), { code: 'Z_MEM_ERROR' }); });
  syncBuiltinESMExports();
  t.after(() => { mock.mock.restore(); syncBuiltinESMExports(); });
  await assert.rejects(Array.fromAsync(zipMemberChunks(packed, 8, original.length)), { reason: 'memory-exhausted', retryable: true });
});
function pdfAdapter({ provider, ...options } = {}) {
  return new OfficePdfAdapter({ host: new OfficeHost(() => provider), ...options });
}
function source(bytes = Buffer.from('synthetic'), more = {}) {
  return { identity: 'fixture', scope: 'scope-a', world: 'world-a', version: 'v1', size: bytes.length,
    stat: async () => ({ kind: 'file', version: 'v1', size: bytes.length }),
    open: async function* () { yield bytes; }, ...more };
}
async function temporary(t) {
  const root = await mkdtemp(join(tmpdir(), 'dsh-office-unit-'));
  t.after(() => rm(root, { recursive: true, force: true }));
  return root;
}
function compressedZip(entries) {
  const locals = [], directory = [];
  let offset = 0;
  for (const [filename, content, { size = content.length, tail = Buffer.alloc(0) } = {}] of entries) {
    const name = Buffer.from(filename), packed = Buffer.concat([deflateRawSync(content), tail]), crc = crc32(content);
    const local = Buffer.alloc(30); local.writeUInt32LE(0x04034b50); local.writeUInt16LE(20, 4); local.writeUInt16LE(8, 8);
    local.writeUInt32LE(crc, 14); local.writeUInt32LE(packed.length, 18); local.writeUInt32LE(size, 22); local.writeUInt16LE(name.length, 26);
    locals.push(local, name, packed);
    const central = Buffer.alloc(46); central.writeUInt32LE(0x02014b50); central.writeUInt16LE(20, 4); central.writeUInt16LE(20, 6); central.writeUInt16LE(8, 10);
    central.writeUInt32LE(crc, 16); central.writeUInt32LE(packed.length, 20); central.writeUInt32LE(size, 24); central.writeUInt16LE(name.length, 28); central.writeUInt32LE(offset, 42);
    directory.push(central, name); offset += local.length + name.length + packed.length;
  }
  const central = Buffer.concat(directory), end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50); end.writeUInt16LE(entries.length, 8); end.writeUInt16LE(entries.length, 10); end.writeUInt32LE(central.length, 12); end.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, central, end]);
}

test('Host PDF conversion source reading stays lazy and uses shared lifetime/limit', async () => {
  const caller = new AbortController(), shared = new AbortController();
  let opens = 0, submitted;
  const input = source(undefined, { open: async function* (signal, maxBytes) { assert.equal(signal, shared.signal); assert.equal(maxBytes, 10); opens++; yield Buffer.from('synthetic'); } });
  const provider = { generation: 'host-1', convert: async (request, signal) => {
    assert.equal(signal, caller.signal); assert.equal(request.priority, 'foreground'); assert.equal(opens, 0);
    submitted = request;
    assert.equal((await request.source.read(shared.signal, 100)).version, 'v1');
    return { pdf, missingFonts: [], generation: 'host-1', cacheKey: 'opaque-pdf' };
  }, dispose: () => assert.fail('Host owner must not be disposed') };
  const adapter = pdfAdapter({ provider, maxInputBytes: 9, validateInput: async (bytes, format, signal) => {
    assert.equal(bytes.toString(), 'synthetic'); assert.equal(format, 'docx'); assert.equal(signal, shared.signal); return { slideCount: 1 };
  } });
  const result = await adapter.convert({ source: input, format: 'docx', signal: caller.signal });
  assert.equal(submitted.source.bytes, undefined); assert.equal(opens, 1);
  assert.deepEqual(result.inspection, { slideCount: 1 });
  assert.equal(result.generation, 'host-1'); assert.equal(result.cacheKey, 'opaque-pdf');
  await adapter.dispose();
});

test('missing or unavailable Host PDF conversion preserves the failure reason and stage', async () => {
  const missing = pdfAdapter();
  await assert.rejects(missing.convert({ source: source(), format: 'docx' }), { code: 'DOCUMENT_BACKEND_UNAVAILABLE' });
  for (const reason of ['busy', 'timeout', 'source-changed', 'invalid-document', 'unavailable']) {
    const adapter = pdfAdapter({ provider: { generation: 'h', convert: async () => { throw Object.assign(new Error('sensitive engine text'), { code: reason }); } } });
    await assert.rejects(adapter.convert({ source: source(), format: 'docx' }), error => {
      assert.equal(error.stage, 'export-pdf'); assert.equal(error.details.backend, 'dsh-office-kit'); assert.equal(error.details.reason, reason);
      assert.ok(!error.message.includes('sensitive')); return true;
    });
  }
});

test('binary Word uses the configured host provider with unchanged bytes',async()=>{
 let loads=0;
 const provider={generation:'host',convert:async request=>{
  loads++;const input=await request.source.read(new AbortController().signal,1024);
  assert.equal(input.bytes.toString(),'synthetic');
  return{pdf,missingFonts:[],generation:'host',cacheKey:'doc-host'};
 }};
 const adapter=pdfAdapter({provider,validateInput:async()=>({format:'doc'})});
 const out=await adapter.convert({source:source(),format:'doc'});
 assert.equal(loads,1);assert.equal(out.backend,'dsh-office-kit');assert.equal(out.generation,'host');await adapter.dispose();
});

test('bounded source reads reject changed versions, bad sizes, and overflow before inspection', async () => {
  const adapter = pdfAdapter({ maxInputBytes: 4, validateInput: () => assert.fail('Invalid input must not be inspected'), provider: {
    generation: 'h', convert: async request => { await request.source.read(new AbortController().signal, 4); return { pdf, missingFonts: [], generation: 'h', cacheKey: 'c' }; },
  } });
  await assert.rejects(adapter.convert({ source: source(Buffer.from('12345')), format: 'xls' }), { code: 'DOCUMENT_TOO_LARGE' });
  await assert.rejects(adapter.convert({ source: source(Buffer.from('12345'), { size: undefined, stat: async () => ({ kind: 'file', version: 'v1' }) }), format: 'xls' }), { code: 'DOCUMENT_TOO_LARGE' });
  let calls = 0;
  await assert.rejects(adapter.convert({ source: source(Buffer.from('123'), { stat: async () => ({ kind: 'file', version: ++calls === 1 ? 'v1' : 'v2', size: 3 }) }), format: 'xls' }), { code: 'DOCUMENT_SOURCE_CHANGED' });
});

test('inspection metadata is bounded and security scopes and generations change request identity', async () => {
  const keys = [], provider = { generation: 'h1', convert: async request => {
    keys.push(request.source.key); await request.source.read(new AbortController().signal, 100);
    return { pdf, missingFonts: [], generation: provider.generation, cacheKey: 'c' };
  } };
  const adapter = pdfAdapter({ provider, maxInspectionEntries: 1, validateInput: async () => ({ safe: true }) });
  await adapter.convert({ source: source(), format: 'docx' });
  await adapter.convert({ source: source(undefined, { scope: 'scope-b' }), format: 'docx' });
  await adapter.convert({ source: source(), format: 'docx' });
  provider.generation = 'h2';
  await adapter.convert({ source: source(), format: 'docx' });
  assert.equal(new Set(keys).size, 4); assert.equal(adapter.inspections.size, 1);
});

test('pending Host alias coalesces first reads and cancelling one caller leaves the other conversion alive', async () => {
  const flights = new SingleFlight();
  let reads = 0, inspections = 0, sharedSignal, complete;
  const aliases = [];
  const provider = { generation: 'host-shared', convert(request, signal) {
    aliases.push(request.source.key);
    return flights.run(request.source.key, async shared => {
      sharedSignal = shared;
      await request.source.read(shared, 100);
      await new Promise(resolve => { complete = resolve; });
      return { pdf, missingFonts: [], generation: 'host-shared', cacheKey: 'shared-result' };
    }, signal);
  } };
  const adapter = pdfAdapter({ provider, maxInspectionEntries: 1, validateInput: async () => { inspections++; return { safe: true }; } });
  const input = source(undefined, { open: async function* () { reads++; yield Buffer.from('synthetic'); } });
  const firstSignal = new AbortController();
  const first = adapter.convert({ source: input, format: 'docx', signal: firstSignal.signal });
  const second = adapter.convert({ source: input, format: 'docx' });
  await tick();
  assert.equal(aliases.length, 2); assert.equal(aliases[0], aliases[1]);
  assert.equal(reads, 1); assert.equal(inspections, 1);
  await assert.rejects(adapter.convert({ source: source(undefined, { identity: 'different' }), format: 'docx' }), { code: 'DOCUMENT_BUSY' });
  firstSignal.abort(); await assert.rejects(first, { code: 'FS_ABORTED' });
  assert.equal(sharedSignal.aborted, false);
  complete();
  assert.deepEqual((await second).inspection, { safe: true });
  assert.equal(reads, 1); assert.equal(adapter.inspections.size, 1);
  await flights.close();
});

for (const phase of ['before admission', 'during a reread after Host cache eviction']) {
  test(`a shared PDF conversion retains its surviving reader when the first caller cancels ${phase}`, async t => {
    const beforeAdmission = phase === 'before admission';
    const root = await temporary(t), bytes = Buffer.from('synthetic');
    const firstFile = join(root, 'first.docx'), secondFile = join(root, 'second.docx');
    await Promise.all([writeFile(firstFile, bytes), writeFile(secondFile, bytes)]);
    const paused = Promise.withResolvers(), resume = Promise.withResolvers(), joined = Promise.withResolvers();
    const pause = async () => { paused.resolve(); await resume.promise; };
    const flights = new SingleFlight(), aliases = [], opened = [];
    let inspections = 0;
    const provider = { generation: 'shared', convert(request, signal) {
      aliases.push(request.source.key);
      if (aliases.length === (beforeAdmission ? 2 : 3)) joined.resolve();
      return flights.run(request.source.key, async shared => {
        if (beforeAdmission) await pause();
        const input = await request.source.read(shared, 100);
        assert.deepEqual(input.bytes, bytes);
        return { pdf, missingFonts: [], generation: 'shared', cacheKey: 'pdf' };
      }, signal);
    } };
    const adapter = pdfAdapter({ provider, validateInput: async () => ({ inspection: ++inspections }) });
    t.after(async () => { resume.resolve(); await flights.close(); await adapter.dispose(); });
    if (!beforeAdmission) await adapter.convert({ source: source(bytes), format: 'docx' });
    const staged = file => source(bytes, { open: async function* () {
      opened.push(file);
      if (!beforeAdmission && file === firstFile) await pause();
      yield await readFile(file);
    } });
    const controller = new AbortController();
    const first = adapter.convert({ source: staged(firstFile), format: 'docx', signal: controller.signal });
    await paused.promise;
    const second = adapter.convert({ source: staged(secondFile), format: 'docx' });
    await joined.promise;
    controller.abort();
    await assert.rejects(first, { code: 'FS_ABORTED' });
    await rm(firstFile);
    resume.resolve();
    assert.deepEqual((await second).inspection, { inspection: beforeAdmission ? 1 : 2 });
    assert.deepEqual(opened, beforeAdmission ? [secondFile] : [firstFile, secondFile]);
    assert.equal(new Set(aliases).size, 1);
  });
}

test('Host PDF conversion follows the mounted lifetime and rejects a replaced provider mid-request', async () => {
  let current;
  const host = new OfficeHost(() => current);
  const adapter = new OfficePdfAdapter({ host });
  const convert = () => adapter.convert({ source: source(), format: 'docx' });
  const replacement = { generation: 'new', convert: async () => ({ pdf, missingFonts: [], generation: 'new', cacheKey: 'new-pdf' }) };
  await assert.rejects(convert(), { code: 'DOCUMENT_BACKEND_UNAVAILABLE' });
  current = { generation: 'old', async convert() {
    current = replacement;
    return { pdf, missingFonts: [], generation: 'old', cacheKey: 'old-pdf' };
  } };
  await assert.rejects(convert(), { code: 'DOCUMENT_BACKEND_CHANGED' });
  assert.equal((await convert()).generation, 'new');
  current = undefined;
  await assert.rejects(convert(), { code: 'DOCUMENT_BACKEND_UNAVAILABLE' });
});

async function conversionFixture(t, data, options = {}) {
  const root = await temporary(t), directory = join(root, 'input');
  await mkdir(directory);
  const file = join(directory, 'source.xls');
  await writeFile(file, data);
  const snapshot = { file, directory, version: 'v1', hash: createHash('sha256').update(data).digest('hex') };
  const provider = { generation: 'export-host', outputDirectory: join(root, 'output'), convertTo: () => assert.fail('Host conversion was unexpected') };
  const host = new OfficeHost(() => provider);
  const files = new HostOfficeFiles(host, options);
  const health = await files.health('convert');
  const convert = async signal => {
    const { bytes } = await files.run({ operation: 'convert', extension: 'xls', format: 'xlsx', snapshot, source: source(data),
      expectedGeneration: health.generation, signal });
    await validateOoxmlOutput(bytes, 'xlsx', { ...options, signal });
    await options.validateOutput?.(bytes);
    return bytes;
  };
  async function save(request, bytes) {
    await mkdir(provider.outputDirectory, { recursive: true });
    const path = join(provider.outputDirectory, request.output.name);
    await writeFile(path, bytes);
    return { path, bytes: Buffer.byteLength(bytes), missingFonts: [] };
  }
  return { directory, file, provider, convert, save };
}

test('binary export refuses renamed modern/HTML/RTF files without starting engine or publishing artifacts', async t => {
  for (const data of ['<html>renamed spreadsheet</html>', '{\\rtf1 renamed word}', 'PK modern renamed']) {
    const h = await conversionFixture(t, Buffer.from(data));
    h.provider.convertTo = async (request, signal) => {
      await request.source.read(signal ?? new AbortController().signal, 1024);
      assert.fail('Host must reject the input before converting it');
    };
    await assert.rejects(h.convert(), { code: 'DOCUMENT_INVALID_FORMAT' });
    assert.deepEqual(await readdir(h.directory), ['source.xls']);
  }
});

test('invalid export output and cancellation leave the source intact', async t => {
  const data = Buffer.alloc(512);
  Buffer.from('d0cf11e0a1b11ae1', 'hex').copy(data);
  const h = await conversionFixture(t, data);
  h.provider.convertTo = async request => {
    assert.equal(request.output.owner, 'scope-a');
    assert.match(request.output.name, /^convert-[\da-f-]{36}\.xlsx$/);
    assert.deepEqual((await request.source.read(new AbortController().signal, 1024)).bytes, data);
    return h.save(request, 'PK not a real OOXML container');
  };
  await assert.rejects(h.convert(), { code: 'DOCUMENT_INVALID_OUTPUT' });
  assert.deepEqual(await readdir(h.directory), ['source.xls']);
  assert.deepEqual(await readFile(h.file), data);
  await assert.rejects(validateOoxmlOutput(Buffer.from('PK'), 'xlsx'), { code: 'DOCUMENT_INVALID_OUTPUT' });
  const cancel = new AbortController();
  h.provider.convertTo = async request => {
    await h.save(request, 'partial output');
    cancel.abort();
    throw cancel.signal.reason;
  };
  await assert.rejects(h.convert(cancel.signal), { code: 'FS_ABORTED' });
  assert.deepEqual(await readdir(h.directory), ['source.xls']);
});

test('large compressed export validation yields to cancellation and preserves its input', async t => {
  const cfb = Buffer.alloc(512);
  Buffer.from('d0cf11e0a1b11ae1', 'hex').copy(cfb);
  const zip = compressedZip([
    ['xl/large-synthetic.bin', Buffer.alloc(64 * 1024 * 1024, 65)],
    ['[Content_Types].xml', Buffer.from('<Types><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>')],
    ['_rels/.rels', Buffer.from('<Relationships/>')], ['xl/workbook.xml', Buffer.from('<workbook/>')],
  ]);
  const cancel = new AbortController();
  let timer, heartbeatMs, outputInspection = false;
  t.after(() => clearTimeout(timer));
  const h = await conversionFixture(t, cfb, { maxOutputBytes: 1024 * 1024, maxUncompressedBytes: 80 * 1024 * 1024,
    validateOutput: async () => { outputInspection = true; } });
  h.provider.convertTo = async request => {
    await request.source.read(new AbortController().signal, 1024);
    const saved = await h.save(request, zip);
    const began = performance.now();
    timer = setTimeout(() => { heartbeatMs = performance.now() - began; cancel.abort(); }, 5);
    return saved;
  };
  await assert.rejects(h.convert(cancel.signal), { code: 'FS_ABORTED' });
  assert.equal(outputInspection, false, 'Cancellation must interrupt archive validation, not wait until after it completed');
  assert.ok(heartbeatMs < 200, `Host event loop was blocked for ${heartbeatMs}ms`);
  assert.deepEqual(await readdir(h.directory), ['source.xls']);
  assert.deepEqual(await readFile(h.file), cfb);
});

test('async OOXML output validator checks complete compressed output, CRC corruption, and archive bounds', async () => {
  const members = [
    ['[Content_Types].xml', Buffer.from('<Types><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>')],
    ['_rels/.rels', Buffer.from('<Relationships/>')],
  ];
  const book = ['xl/workbook.xml', Buffer.from('<workbook/>')];
  const zip = compressedZip([...members, book]);
  const verified = await validateOoxmlOutput(zip, 'xlsx');
  assert.equal(verified.entries, 3); assert.ok(verified.uncompressedBytes > 10);
  await assert.rejects(validateOoxmlOutput(zip, 'xlsx', { maxUncompressedBytes: 10 }), { code: 'DOCUMENT_INVALID_OUTPUT' });
  const corrupted = Buffer.from(zip); corrupted[35] ^= 1;
  await assert.rejects(validateOoxmlOutput(corrupted, 'xlsx'), { code: 'DOCUMENT_INVALID_OUTPUT' });
  await assert.rejects(validateOoxmlOutput(compressedZip([...members, [...book, { tail: Buffer.from([0]) }]]), 'xlsx'),
    { code: 'DOCUMENT_INVALID_OUTPUT' });
  await assert.rejects(validateOoxmlOutput(compressedZip([...members, [...book, { size: 1 }]]), 'xlsx'),
    { code: 'DOCUMENT_INVALID_OUTPUT', message: 'Converted archive expanded beyond its declared member size.' });
});
