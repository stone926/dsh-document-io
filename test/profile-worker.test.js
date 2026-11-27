import assert from 'node:assert/strict';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { DocumentError } from '../dist/errors.js';
import { ProfileWordWorker } from '../dist/profile-worker.js';
import { SetupError } from '../dist/setup-storage.js';

const binding = (generation, ready = true) => ({ generation, pythonExecutable: join(tmpdir(), generation, 'python'),
  capabilities: { word: { ready }, workbook: { ready: true }, structured: { ready: true } } });
const setupError = reason => ({ code: 'DOCUMENT_SETUP_REQUIRED', stage: 'setup', reason,
  details: { reason, requiresUserAction: true, setup: { bundle: 'dsh-document-io', action: 'open-bundle' } } });

test('each Python Word request checks the binding and retires the previous generation after admitted requests', async t => {
  const firstStarted = Promise.withResolvers(), firstResponse = Promise.withResolvers(), firstStopped = Promise.withResolvers();
  let current = binding('one');
  let checks = 0;
  const operations = [], stopped = [];
  const worker = new ProfileWordWorker({ async resolveBinding() {
    checks++;
    if (current instanceof Error) throw current;
    return current;
  } }, executable => ({
    async request(op) {
      operations.push([op, executable]);
      if (op === 'word_legacy' && executable === binding('one').pythonExecutable) {
        firstStarted.resolve();
        return firstResponse.promise;
      }
      return { executable };
    },
    async dispose() {
      stopped.push(executable);
      if (executable === binding('one').pythonExecutable) firstStopped.resolve();
    },
  }), 8);
  t.after(() => { firstResponse.resolve({}); return worker.dispose(); });

  await assert.rejects(worker.request('health'), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  assert.equal(checks, 0);
  const first = worker.request('word_legacy');
  await firstStarted.promise;
  assert.deepEqual(await worker.request('word_binary'), { executable: binding('one').pythonExecutable });
  current = binding('two');
  assert.deepEqual(await worker.request('word_binary'), { executable: current.pythonExecutable });
  assert.deepEqual(stopped, []);
  firstResponse.resolve({ formulas: 1 });
  assert.deepEqual(await first, { formulas: 1 });
  await firstStopped.promise;
  assert.deepEqual(stopped, [binding('one').pythonExecutable]);

  current = binding('two', false);
  await assert.rejects(worker.request('word_legacy'), setupError('capability-not-ready'));
  assert.deepEqual(stopped, [binding('one').pythonExecutable, binding('two').pythonExecutable]);
  current = new SetupError('SETUP_REQUIRED', 'An unbound profile');
  await assert.rejects(worker.request('word_binary'), setupError('setup-required'));
  current = { ...binding('two'), pythonExecutable: 'python' };
  await assert.rejects(worker.request('word_binary'), setupError('setup-binding-invalid'));
  current = binding('two');
  assert.deepEqual(await worker.request('word_legacy'), { executable: current.pythonExecutable });
  await worker.dispose();
  assert.deepEqual(stopped, [binding('one').pythonExecutable, binding('two').pythonExecutable, binding('two').pythonExecutable]);
  await assert.rejects(worker.request('word_binary'), { code: 'FS_ABORTED' });
  assert.equal(checks, 7);
  assert.deepEqual(operations, [
    ['word_legacy', binding('one').pythonExecutable], ['word_binary', binding('one').pythonExecutable],
    ['word_binary', binding('two').pythonExecutable], ['word_legacy', binding('two').pythonExecutable],
  ]);
});

test('cancellation and shutdown discard pending binding checks before launching a Word worker', async t => {
  const checks = Array.from({ length: 2 }, () => ({ started: Promise.withResolvers(), result: Promise.withResolvers() }));
  let count = 0, launches = 0;
  const worker = new ProfileWordWorker({ async resolveBinding() {
    const check = checks[count++];
    check.started.resolve();
    return check.result.promise;
  } }, () => { launches++; throw new Error('Unexpected worker launch'); }, 8);
  t.after(() => worker.dispose());
  const caller = new AbortController();
  const first = assert.rejects(worker.request('word_legacy', {}, { signal: caller.signal }), { code: 'FS_ABORTED' });
  await checks[0].started.promise;
  caller.abort();
  await first;
  const second = assert.rejects(worker.request('word_binary'), { code: 'FS_ABORTED' });
  await checks[1].started.promise;
  await worker.dispose();
  await second;
  checks.forEach(check => check.result.resolve(binding('late')));
  assert.equal(launches, 0);
});

test('a deadline during binding resolution rejects without launching a Word worker', async t => {
  const check = Promise.withResolvers();
  let checks = 0, launches = 0;
  const worker = new ProfileWordWorker({ async resolveBinding() { checks++; return check.promise; } },
    () => { launches++; throw new Error('Unexpected worker launch'); }, 8);
  t.after(() => { check.resolve(binding('late')); return worker.dispose(); });
  await assert.rejects(worker.request('word_binary', {}, { timeoutMs: 60 }), { code: 'DOCUMENT_TIMEOUT', retryable: true });
  assert.equal(checks, 1);
  check.resolve(binding('late'));
  await worker.dispose();
  assert.equal(launches, 0);
});

test('queued Word requests time out before checking setup and active workers receive the remaining budget', async t => {
  const checking = Promise.withResolvers(), release = Promise.withResolvers();
  let checks = 0;
  const operations = [];
  const worker = new ProfileWordWorker({ async resolveBinding() {
    checks++;
    checking.resolve();
    await release.promise;
    return binding('one');
  } }, () => ({
    async request(op, _data, { timeoutMs }) {
      operations.push(op);
      return { timeoutMs };
    },
    async dispose() {},
  }), 8);
  t.after(() => { release.resolve(); return worker.dispose(); });
  const budget = 10_000;
  const first = worker.request('word_legacy', {}, { timeoutMs: budget });
  await checking.promise;
  await assert.rejects(worker.request('word_binary', {}, { timeoutMs: 40 }), { code: 'DOCUMENT_TIMEOUT', retryable: true });
  assert.equal(checks, 1);
  assert.deepEqual(operations, []);
  release.resolve();
  const result = await first;
  assert.ok(result.timeoutMs > 0 && result.timeoutMs <= budget - 30, `Remaining budget: ${result.timeoutMs}`);
  assert.deepEqual(operations, ['word_legacy']);
});

test('a process cleanup failure takes precedence over the deadline or caller cancellation', async t => {
  for (const timeoutMs of [80, 10_000]) {
    const started = Promise.withResolvers(), caller = new AbortController();
    const failure = new DocumentError('DOCUMENT_PROCESS_CLEANUP_FAILED', 'Worker stopped unsuccessfully.');
    let cleanupFailure;
    const worker = new ProfileWordWorker({ async resolveBinding() { return binding('one'); } }, () => ({
      get cleanupFailure() { return cleanupFailure; },
      request(_op, _data, { signal }) {
        return new Promise((_resolve, reject) => {
          signal.addEventListener('abort', () => { cleanupFailure = failure; reject(failure); }, { once: true });
          started.resolve();
        });
      },
      async dispose() {},
    }), 8);
    t.after(() => worker.dispose());
    const response = assert.rejects(worker.request('word_binary', {}, { timeoutMs, signal: caller.signal }), error => error === failure);
    await started.promise;
    if (timeoutMs === 10_000) caller.abort();
    await response;
    assert.equal(worker.cleanupFailure, failure);
    await worker.dispose();
  }
});

test('disposal reports a retired worker cleanup failure after closing the current generation', async t => {
  let generation = 'one';
  const failure = new DocumentError('DOCUMENT_PROCESS_CLEANUP_FAILED', 'Retired worker did not exit.');
  const stopped = [];
  const worker = new ProfileWordWorker({ async resolveBinding() { return binding(generation); } }, executable => ({
    async request() { return {}; },
    async dispose() {
      stopped.push(executable);
      if (executable === binding('one').pythonExecutable) throw failure;
    },
  }), 8);
  const close = () => assert.rejects(worker.dispose(), error => error === failure);
  t.after(close);
  await worker.request('word_legacy');
  generation = 'two';
  await worker.request('word_binary');
  await close();
  assert.equal(worker.cleanupFailure, failure);
  assert.deepEqual(stopped, [binding('one').pythonExecutable, binding('two').pythonExecutable]);
});
