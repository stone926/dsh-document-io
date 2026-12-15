import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtemp, writeFile, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DocumentService } from '../dist/document-service.js';
import { OfficeHost } from '../dist/office/office-host.js';
import { OfficePdfAdapter } from '../dist/office/office-pdf-adapter.js';

const sha = bytes => createHash('sha256').update(bytes).digest('hex');
function input(bytes) {
  return { identity: 'fixture', path: 'fixture.xls', version: 'v1', size: bytes.length,
    stat: async () => ({ kind: 'file', version: 'v1', size: bytes.length }), open: async function* () { yield bytes; } };
}
function shortHeader() {
  const bytes = Buffer.alloc(1023);
  Buffer.from('d0cf11e0a1b11ae1', 'hex').copy(bytes);
  bytes.writeUInt16LE(3, 26); bytes.writeUInt16LE(9, 30);
  return bytes;
}
async function setup(t, mode = 'valid') {
  const workspace = await mkdtemp(join(tmpdir(), 'document-container-'));
  let preparations = 0;
  const worker = { async request(op, data) {
    if (op === 'health') return { parseFingerprint: 'xls-parser', workbookFingerprint: 'xls-parser', renderFingerprint: 'raster' };
    if (op === 'inspect') return { format: data.format, pageCount: null, warnings: [] };
    assert.equal(op, 'prepare_legacy');
    preparations++;
    const source = await readFile(data.source);
    const prepared = Buffer.concat([source, Buffer.alloc(1)]);
    if (mode === 'changed-source') await writeFile(data.source, Buffer.alloc(source.length));
    if (mode === 'mutated') prepared[600] = 1;
    if (mode === 'nonzero-tail') prepared[prepared.length - 1] = 1;
    await writeFile(join(data.outputDir, 'prepared.xls'), prepared);
    return { format: data.format, modified: true, paddingBytes: 1, sourceSha256: sha(source), preparedSha256: sha(prepared), artifacts: { source: 'prepared.xls' } };
  }, async dispose() {} };
  const service = new DocumentService({}, { workspace, officeWorker: worker, workbookWorker: worker });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  return { service, preparations: () => preparations };
}

test('track reports a refused allocation as a size failure and any other range failure as internal', async t => {
  const { service } = await setup(t);
  const failure = new RangeError('injected serialization range');
  await assert.rejects(service.track(async () => { throw failure; }), error =>
    error.code === 'DOCUMENT_INTERNAL' && error.cause === failure && error.details.reason === 'internal-range-error');
  const allocations = [
    new RangeError('Invalid string length'), new RangeError('Array buffer allocation failed'),
    new RangeError('Invalid array length'), new RangeError('Maximum call stack size exceeded'),
    Object.assign(new Error('Cannot create a string longer than 0x1fffffe8 characters'), { code: 'ERR_STRING_TOO_LONG' }),
  ];
  for (const allocation of allocations) {
    await assert.rejects(service.track(async () => { throw allocation; }), error =>
      error.code === 'DOCUMENT_TOO_LARGE' && error.cause === allocation
      && error.details.reason === 'result-allocation-failed' && /too large to assemble in memory/.test(error.message));
  }
});

test('prepared containers have a distinct hash and preserve original source and snapshot bytes', async t => {
  const { service, preparations } = await setup(t);
  const bytes = shortHeader(), source = input(bytes);
  const snapshot = await service.snapshot(source, 'xls');
  const prepared = await service.prepareLegacySnapshot(snapshot, 'xls');
  assert.equal(preparations(), 1);
  assert.equal(snapshot.hash, sha(bytes));
  assert.equal(prepared.containerPreparation.sourceSha256, sha(bytes));
  assert.equal(prepared.hash, sha(Buffer.concat([bytes, Buffer.alloc(1)])));
  assert.notEqual(prepared.file, snapshot.file);
  assert.deepEqual(await readFile(snapshot.file), bytes);
  assert.equal(prepared.containerPreparation.paddingBytes, 1);
  const aligned = await service.snapshot(input(Buffer.concat([bytes, Buffer.alloc(1)])), 'xls');
  assert.equal(await service.prepareLegacySnapshot(aligned, 'xls'), aligned);
  assert.equal(preparations(), 1, 'aligned input does not call the compatibility prover');
});

for (const mode of ['mutated', 'nonzero-tail', 'changed-source']) test(`host rejects a preparation artifact with ${mode} bytes`, async t => {
  const { service } = await setup(t, mode);
  const snapshot = await service.snapshot(input(shortHeader()), 'xls');
  await assert.rejects(service.prepareLegacySnapshot(snapshot, 'xls'), { code: 'DOCUMENT_WORKER_PROTOCOL' });
});

test('Office provider receives the proven copy lazily, without caching source buffers in inspection metadata', async t => {
  const { service } = await setup(t);
  const bytes = shortHeader(), source = input(bytes);
  let reads = 0;
  const originalOpen = source.open;
  source.open = async function* () { reads++; yield* originalOpen(); };
  const provider = { generation: 'test', async convert(request, signal) {
    assert.equal(reads, 0);
    assert.equal(request.source.bytes, undefined, 'legacy input size can grow by proven-unused padding after admission');
    const value = await request.source.read(signal, 1024);
    assert.deepEqual(value.bytes, Buffer.concat([bytes, Buffer.alloc(1)]));
    assert.equal(value.version, 'v1');
    return { pdf: Buffer.from('%PDF-test'), missingFonts: [], cacheKey: 'test', generation: 'test' };
  } };
  const adapter = new OfficePdfAdapter({ host: new OfficeHost(() => provider), validateInput: (bytes, format, signal) => service.inspectOfficeBytes(bytes, format, signal) });
  const result = await adapter.convert({ source, format: 'xls' });
  assert.equal(reads, 1);
  assert.equal(result.inspection.preparedBytes, undefined);
  assert.equal(result.inspection.containerPreparation.paddingBytes, 1);
  assert.match(result.inspection.warnings[0], /proven-unused/);
});

test('prepared padding is counted against the provider input limit', async t => {
  const { service } = await setup(t);
  const source = input(shortHeader());
  const adapter = new OfficePdfAdapter({ host: new OfficeHost(() => ({ generation: 'test', async convert(request, signal) {
    await request.source.read(signal, source.size);
    assert.fail('over-budget preparation reached the converter');
  } })), validateInput: (bytes, format, signal) => service.inspectOfficeBytes(bytes, format, signal) });
  await assert.rejects(adapter.convert({ source, format: 'xls' }), { code: 'DOCUMENT_TOO_LARGE', reason: 'input-too-large' });
});
