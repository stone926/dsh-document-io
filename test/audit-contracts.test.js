import test from 'node:test';
import assert from 'node:assert/strict';
import { ContinuationTracker, readSummary, bundleSummary, auditSelection, linkIsolatedPeers } from './audit-contracts.js';
import { mkdtemp, mkdir, writeFile, realpath, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const uri = 'docio://example.pdf/versions/1/reading.txt';
const result = (line, next = { file_path: uri, lines: (line + 1) + '-' }) => ({ isError: false, value: {
  resourceUri: uri, route: 'reading.txt', root: 'docio://example.pdf/versions/1',
  source: { version: 1, versionRoot: 'docio://example.pdf/versions/1' },
  offset: line, lines: [{ number: line, text: 'private source body' }], totalLines: 100,
  window: { next, stop: next ? 'limit' : 'end' } } });

test('bounded reading continues through the exact returned call', () => {
  const tracker = new ContinuationTracker();
  const first = result(40, { file_path: uri, lines: '41-', limit: 40 });
  first.value.root = first.value.resourceUri = 'docio://example.pdf';
  delete first.value.source.versionRoot;
  assert.deepEqual(tracker.next(first), first.value.window.next);
  assert.deepEqual(tracker.next(result(80)), { file_path: uri, lines: '81-' });
  assert.equal(tracker.next(result(100, null)), null);
  assert.equal(JSON.stringify(readSummary(first.value)).includes('private source body'), false);
});

test('continuation bounds repeated no-progress windows and total calls', () => {
  const tracker = new ContinuationTracker();
  tracker.next(result(40));
  tracker.next(result(40));
  assert.throws(() => tracker.next(result(40)), /AUDIT_NO_PROGRESS/);
  const bounded = new ContinuationTracker({ maxWindows: 1 });
  bounded.next(result(1));
  assert.throws(() => bounded.next(result(2)), /AUDIT_WINDOW_BUDGET/);
  assert.throws(() => tracker.next(result(1, { file_path: uri, lines: '2-', limit: 0 })), /INVALID_CONTINUATION/);
  assert.throws(() => new ContinuationTracker().next(result(1, { file_path: 'source.pdf', lines: '2-' })), /INVALID_CONTINUATION/);
  assert.throws(() => new ContinuationTracker().next(result(1, { file_path: uri.replace('/versions/1', '/versions/2'), lines: '2-' })), /INVALID_CONTINUATION/);
  assert.throws(() => new ContinuationTracker().next(result(1, { file_path: uri, lines: '2-', cursor: 'old' })), /INVALID_CONTINUATION/);
});

test('bundle summaries use committed paths and discard reading bodies', () => {
  const value = { kind: 'docio-export', status: 'complete', format: 'text', source: { displayPath: 'source.pdf' },
    bundle: { directory: 'out', manifestPath: 'out/manifest.json', files: [{ relativePath: 'reading.txt', bytes: 10 }] },
    notes: [{ code: 'KNOWN_LOSS', severity: 'warning', message: 'private source body' }], lines: ['private source body'] };
  const summary = bundleSummary(value);
  assert.equal(summary.bundle.files[0].relativePath, 'reading.txt');
  assert.equal(JSON.stringify(summary).includes('private source body'), false);
  assert.throws(() => bundleSummary({ status: 'incomplete' }), /INVALID_BUNDLE/);
});

test('smoke selectors are bounded and Office opt-in stays explicit', () => {
  assert.deepEqual(auditSelection({ smoke: true }, 'pdf'), { readLimit: 80, maxContinuations: 1, imagePages: '1', exportPages: '1', officeInputPolicy: 'source-content' });
  assert.equal(auditSelection({ smoke: true }, 'docx').exportPages, undefined);
  assert.equal(auditSelection({}, 'pdf').imagePages, '1-');
  assert.equal(auditSelection({}, 'pdf').maxContinuations, 512);
  assert.equal(auditSelection({}, 'docx').officeInputPolicy, 'source-content');
});

test('audit bootstrap accepts compatibility ranges and verifies installed lock resolutions', async () => {
  const root = await mkdtemp(join(tmpdir(), 'docio-audit-peers-'));
  const runtimeModules = join(root, 'runtime'), pluginSource = join(root, 'plugin'), target = join(root, 'target');
  try {
    await mkdir(join(runtimeModules, '@host', 'peer'), { recursive: true });
    await mkdir(join(runtimeModules, 'cli-table3'), { recursive: true });
    await mkdir(join(pluginSource, 'node_modules', 'cli-table3'), { recursive: true });
    await writeFile(join(pluginSource, 'package.json'), JSON.stringify({ dependencies: { 'cli-table3': '^0.6.5' } }));
    await writeFile(join(pluginSource, 'package-lock.json'), JSON.stringify({ packages: { '': { dependencies: { 'cli-table3': '^0.6.5' } }, 'node_modules/cli-table3': { version: '0.6.5' } } }));
    await writeFile(join(pluginSource, 'node_modules', 'cli-table3', 'package.json'), JSON.stringify({ version: '0.6.5' }));
    await linkIsolatedPeers({ runtimeModules, pluginSource, target });
    assert.equal(await realpath(join(target, 'node_modules', 'cli-table3')), await realpath(join(pluginSource, 'node_modules', 'cli-table3')));
    assert.equal(await realpath(join(target, 'node_modules', '@host', 'peer')), await realpath(join(runtimeModules, '@host', 'peer')));
    await writeFile(join(pluginSource, 'node_modules', 'cli-table3', 'package.json'), JSON.stringify({ version: '0.6.4' }));
    await assert.rejects(linkIsolatedPeers({ runtimeModules, pluginSource, target: join(root, 'second') }), /requires lock-resolved/);
    await writeFile(join(pluginSource, 'node_modules', 'cli-table3', 'package.json'), JSON.stringify({ version: '0.6.5' }));
    await writeFile(join(pluginSource, 'package.json'), JSON.stringify({ dependencies: { 'cli-table3': '^0.7.0' } }));
    await assert.rejects(linkIsolatedPeers({ runtimeModules, pluginSource, target: join(root, 'third') }), /requires lock-resolved/);
  } finally { await rm(root, { recursive: true, force: true }); }
});
