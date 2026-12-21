import test from 'node:test';
import assert from 'node:assert/strict';
import { ContinuationTracker, readSummary, bundleSummary, auditSelection, auditRange, quoteQueryPath, linkIsolatedPeers } from './audit-contracts.js';
import { mkdtemp, mkdir, writeFile, realpath, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { compileQuery } from '../dist/query/compile.js';
import { resolveAdapterCaps } from '../dist/config.js';

const caps = resolveAdapterCaps({});
const source = (version = 1, mount = 'example.pdf') => ({
  displayPath: `C:\\work\\${mount}`, format: 'pdf', mount, locationKind: 'structural',
  version, versionRoot: `docio://${mount}/versions/${version}`,
});
const group = (version = 1, overrides = {}) => ({
  file_path: `docio://example.pdf/versions/${version}/reading.txt`, totalLines: 100, hints: [],
  part: { kind: 'page', index: 1, total: 2 }, facts: { quality: 'not-verified' },
  source: source(version), query: 'text', ...overrides,
});
function view({ lines, groups = [group()], source: top = source(), next = null, totalLines, ...extra }) {
  const rows = lines.map(entry => typeof entry === 'number'
    ? { number: entry, text: 'private source body', role: 'body', group: 0 }
    : { number: entry.number, text: 'private source body', role: entry.role ?? 'body', group: entry.group ?? 0 });
  return { isError: false, value: {
    kind: 'docio-view', path: 'C:\\work\\example.pdf', query: 'C:/work/example.pdf | lines 1-', mode: 'text', notes: [],
    totalLines: totalLines ?? groups.reduce((sum, item) => sum + item.totalLines, 0),
    ...(top ? { source: top } : {}), groups, lines: rows,
    window: { stop: next ? 'limit' : 'end', next }, ...extra } };
}

test('bounded reading continues through opaque resume and summarizes the grouped view', () => {
  const tracker = new ContinuationTracker();
  const first = view({ lines: [40], next: { resume: 'first-window-token' } });
  const continued = tracker.next(first);
  assert.deepEqual(continued, { resume: 'first-window-token' });
  assert.notEqual(continued, first.value.window.next);
  assert.deepEqual(tracker.next(view({ lines: [41, 80], next: { resume: 'second-window-token' } })), { resume: 'second-window-token' });
  assert.equal(tracker.next(view({ lines: [81, 100] })), null);
  assert.deepEqual(readSummary(first.value), {
    resourceUri: 'docio://example.pdf/versions/1/reading.txt',
    part: { kind: 'page', index: 1, total: 2 }, facts: { quality: 'not-verified' }, sourceVersion: 1,
    offset: 40, totalLines: 100, lineCount: 1, stop: 'limit', next: { resume: 'first-window-token' },
  });
  assert.equal(JSON.stringify(readSummary(first.value)).includes('private source body'), false);
});

test('continuation bounds repeated no-progress windows, total calls and invalid or changed sources', () => {
  const tracker = new ContinuationTracker();
  tracker.next(view({ lines: [40], next: { resume: 'at-40' } }));
  tracker.next(view({ lines: [40], next: { resume: 'still-40' } }));
  assert.throws(() => tracker.next(view({ lines: [40], next: { resume: 'again-40' } })), /AUDIT_NO_PROGRESS/);
  const bounded = new ContinuationTracker({ maxWindows: 1 });
  bounded.next(view({ lines: [1], next: { resume: 'one' } }));
  assert.throws(() => bounded.next(view({ lines: [2], next: { resume: 'two' } })), /AUDIT_WINDOW_BUDGET/);
  const legacyNext = { file_path: 'docio://example.pdf/versions/1/reading.txt', lines: '2-', limit: 40 };
  assert.throws(() => new ContinuationTracker().next(view({ lines: [1], next: legacyNext })), /INVALID_CONTINUATION/);
  assert.throws(() => new ContinuationTracker().next(view({ lines: [1], next: { resume: 'next', lines: '2-' } })), /INVALID_CONTINUATION/);
  assert.throws(() => new ContinuationTracker().next(view({ lines: [1], next: { resume: '' } })), /INVALID_CONTINUATION/);
  assert.throws(() => new ContinuationTracker().next(view({ lines: [1], next: { resume: 42 } })), /INVALID_CONTINUATION/);
  assert.throws(() => new ContinuationTracker().next(view({ lines: [1], next: {} })), /INVALID_CONTINUATION/);
  assert.throws(() => new ContinuationTracker().next({ isError: false, value: { kind: 'docio-text',
    lines: [{ number: 1 }], window: { stop: 'limit', next: { resume: 'opaque-next' } } } }), /INVALID_CONTINUATION/);
  const changed = new ContinuationTracker();
  changed.next(view({ lines: [1], next: { resume: 'before-change' } }));
  assert.throws(() => changed.next(view({ lines: [2], groups: [group(2)], source: source(2), next: { resume: 'after-change' } })),
    /INVALID_CONTINUATION/);
});

test('multi-source windows may advance to new sources while source identity stays stable', () => {
  const docx = source(1, 'a.docx');
  const pdf = source(1, 'b.pdf');
  const first = view({
    lines: [1, 2], groups: [
      group(1, { file_path: 'docio://a.docx/versions/1/reading.txt', totalLines: 3, source: docx, part: undefined, facts: undefined }),
    ], source: docx, next: { resume: 'docx-only' },
  });
  const second = view({
    lines: [{ number: 3, group: 0 }, { number: 1, group: 1 }], groups: [
      group(1, { file_path: 'docio://a.docx/versions/1/reading.txt', totalLines: 3, source: docx, part: undefined, facts: undefined }),
      group(1, { file_path: 'docio://b.pdf/versions/1/reading.txt', totalLines: 5, source: pdf, part: undefined, facts: undefined }),
    ], source: null, next: { resume: 'docx-and-pdf' },
  });
  const third = view({
    lines: [2], groups: [
      group(1, { file_path: 'docio://b.pdf/versions/1/reading.txt', totalLines: 5, source: pdf, part: undefined, facts: undefined }),
    ], source: pdf,
  });
  const tracker = new ContinuationTracker();
  assert.deepEqual(tracker.next(first), { resume: 'docx-only' });
  assert.deepEqual(tracker.next(second), { resume: 'docx-and-pdf' });
  assert.equal(tracker.next(third), null);
});

test('literal paths and audit ranges compile as unified query selections', () => {
  assert.equal(quoteQueryPath("C:\\docs\\O'Brien (final).pdf"), "'C:\\docs\\O''Brien (final).pdf'");
  const path = 'C:/docs/Quarter 1 (final).pdf';
  const reading = compileQuery(`${quoteQueryPath(path)} | lines 1-`, { tool: 'read', caps });
  assert.equal(reading.branches[0].path.text, path);
  assert.equal(reading.branches[0].lines?.[0]?.start, 1);
  assert.equal(auditRange("Q 1's Budget", 'A1:D6'), "'Q 1''s Budget'!A1:D6");
  const selection = compileQuery(`book.xlsx | range ${auditRange("Q 1's Budget", 'A1:D6')} | lines 1-`, { tool: 'read', caps });
  assert.deepEqual(selection.branches[0].rangeReferences, [{ sheet: "Q 1's Budget", range: 'A1:D6' }]);
  assert.equal(selection.branches[0].lines?.[0]?.start, 1);
});

test('export summaries follow delivery receipts and discard reading bodies', () => {
  const notes = [{ code: 'KNOWN_LOSS', severity: 'warning', message: 'private source body' }];
  const base = { kind: 'docio-export', status: 'complete', format: 'text', representation: 'structural-reading',
    selection: 'document body', source: { displayPath: 'source.pdf' }, coverage: { selectedProcessingComplete: true }, notes,
    lines: ['private source body'] };
  const directoryValue = { ...base, delivery: 'directory',
    directory: { path: join('out', 'text'), mainFilePath: join('out', 'text', 'reading.txt'), fileCount: 1,
      payloadBytes: 10, totalBytes: 10, files: [{ relativePath: 'reading.txt', bytes: 10, sha256: 'abc' }] } };
  const directory = bundleSummary(directoryValue);
  assert.equal(directory.delivery, 'directory');
  assert.equal(directory.bundle.mainFilePath, join('out', 'text', 'reading.txt'));
  assert.deepEqual(directory.bundle.files,
    [{ relativePath: 'reading.txt', bytes: 10, sha256: 'abc', path: resolve('out', 'text', 'reading.txt') }]);
  const fileValue = { ...base, delivery: 'file', file: { path: join('out', 'report.txt'), bytes: 4, sha256: 'def' } };
  const file = bundleSummary(fileValue);
  assert.equal(file.delivery, 'file');
  assert.deepEqual(file.bundle.files, [{ relativePath: 'report.txt', bytes: 4, sha256: 'def', path: join('out', 'report.txt') }]);
  const batchValue = { ...base, delivery: 'batch', representation: 'batch-directory', selection: 'a.txt; b.txt',
    batch: { directory: 'out/batch', manifestPath: 'out/batch/manifest.json', count: 1,
      tasks: [{ index: 1, entry: '0001-a', directory: 'out/batch/0001-a', source: 'a.txt', format: 'text', selection: 'document body', status: 'complete' }] } };
  const batch = bundleSummary(batchValue);
  assert.equal(batch.bundle.manifestPath, 'out/batch/manifest.json');
  assert.equal(batch.bundle.tasks[0].entry, '0001-a');
  for (const summary of [directory, file, batch]) assert.equal(JSON.stringify(summary).includes('private source body'), false);
  assert.throws(() => bundleSummary({ status: 'incomplete' }), /INVALID_BUNDLE/);
  assert.throws(() => bundleSummary({ ...base, delivery: 'directory', directory: { ...directoryValue.directory, files: [] } }), /INVALID_BUNDLE/);
  assert.throws(() => bundleSummary({ ...base, delivery: 'file', file: { path: 'out/a.txt' } }), /INVALID_BUNDLE/);
  assert.throws(() => bundleSummary({ ...base, delivery: 'batch', batch: { ...batchValue.batch, count: 2 } }), /INVALID_BUNDLE/);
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
