import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, writeFile, readFile, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { setImmediate as nextTurn, setTimeout as delay } from 'node:timers/promises';
import { DEFAULTS } from '../dist/document-service.js';
import { PdfWorker } from '../dist/pdf/pdf-worker-client.js';
import { WorkerSupervisor, WORKER_PROTOCOL_VERSION } from '../dist/worker-supervisor.js';

const fixture = `
import { createInterface } from 'node:readline';
import { spawn } from 'node:child_process';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
for await (const line of createInterface({ input: process.stdin })) {
  const request = JSON.parse(line);
  if (request.op === 'hang') {
    const child = spawn(process.execPath, ['-e', 'setInterval(()=>{},10000)'], { windowsHide: true, stdio: 'ignore' });
    writeFileSync(join(process.env.DSH_DOCUMENT_WORKER_ROOT, 'pids.json'), JSON.stringify([process.pid, child.pid]));
    await new Promise(() => {});
  }
  if (request.op === 'bad') { process.stdout.write('bad protocol\\n'); continue; }
  if (request.op === 'crash') process.exit(3);
  if (request.op === 'oversize') { process.stdout.write('x'.repeat(70000)); continue; }
  if (request.op === 'report') {
    const error = {
      code: 'DOCUMENT_PARSE_FAILED', message: String.fromCodePoint(...request.codePoints), stage: 'parse',
      reason: 'fixture-reported', backend: 'pdf-text', failedPage: 2, checkedPages: 1,
      recovery: { file_path: 'untrusted-recovery' }, workerMessage: 'untrusted-message', unknown: 'unused',
    };
    process.stdout.write(JSON.stringify({ id: request.id, protocolVersion: request.protocolVersion, ok: false, error })+'\\n');
    continue;
  }
  if (request.op === 'retire') {
    process.stdout.write(JSON.stringify({ id: request.id, protocolVersion: request.protocolVersion, ok: false, retireWorker: true, error: { code: 'DOCUMENT_PARTIAL_CONVERSION', message: 'fixture partial conversion' } })+'\\n');
    await new Promise(() => {});
  }
  process.stdout.write(JSON.stringify({ id: request.id, protocolVersion: request.protocolVersion, ok: true, result: { healthy: true, secret: process.env.DOCUMENT_TEST_SECRET ?? null } })+'\\n');
}
`;
async function setup(t, options = {}) {
  const directory = await mkdtemp(join(tmpdir(), 'dsh-document-process-'));
  const file = join(directory, 'worker.mjs');
  await writeFile(file, fixture);
  const supervisor = new WorkerSupervisor({ root: directory, ...options }, { executable: process.execPath, args: [file], cwd: directory });
  t.after(async () => { await supervisor.dispose(); await rm(directory, { recursive: true, force: true }); });
  return { directory, supervisor };
}
async function waitForPids(directory) {
  const deadline = performance.now() + 10_000;
  while (performance.now() < deadline) {
    try { return JSON.parse(await readFile(join(directory, 'pids.json'), 'utf8')); }
    catch (error) {
      if (error.code !== 'ENOENT' && !(error instanceof SyntaxError)) throw error;
      await delay(20);
    }
  }
  throw new Error('Fixture process did not start');
}
function exited(pid) { try { process.kill(pid, 0); return false; } catch (e) { return e.code === 'ESRCH'; } }

test('PDF workers select the Desktop bundled Node only when hosted by Electron', async t => {
  const { directory, supervisor: fixture } = await setup(t);
  const electron = Object.getOwnPropertyDescriptor(process.versions, 'electron');
  const runtime = process.env.DSH_PRIMARY_RUNTIME;
  try {
    delete process.versions.electron;
    process.env.DSH_PRIMARY_RUNTIME = directory;
    const cli = new PdfWorker(DEFAULTS, directory);
    assert.equal(cli.launch.executable, process.execPath);
    Object.defineProperty(process.versions, 'electron', { value: '44.7.0', configurable: true });
    const desktop = new PdfWorker(DEFAULTS, directory);
    t.after(() => desktop.dispose());
    assert.equal(desktop.launch.executable, join(directory, 'dependencies', 'node', 'bin', process.platform === 'win32' ? 'node.exe' : 'node'));
    assert.equal(fixture.launch.executable, process.execPath);
    assert.equal((await fixture.request('health')).healthy, true);
    await assert.rejects(desktop.request('health'), { code: 'DOCUMENT_BACKEND_UNAVAILABLE', stage: 'startup' });
    process.env.DSH_PRIMARY_RUNTIME = 'relative';
    await assert.rejects(desktop.request('health'), { code: 'DOCUMENT_BACKEND_UNAVAILABLE', stage: 'startup' });
  } finally {
    if (electron) Object.defineProperty(process.versions, 'electron', electron);
    else delete process.versions.electron;
    if (runtime === undefined) delete process.env.DSH_PRIMARY_RUNTIME;
    else process.env.DSH_PRIMARY_RUNTIME = runtime;
  }
});

test('timeout terminates owned worker and descendant; next request starts a fresh worker', async t => {
  const { directory, supervisor } = await setup(t);
  assert.equal(WORKER_PROTOCOL_VERSION, 3);
  const initialGeneration = supervisor.generation;
  t.mock.timers.enable({ apis: ['setTimeout'] });
  const request = supervisor.request('hang', {}, { timeoutMs: 1000 });
  const rejection = assert.rejects(request, { code: 'DOCUMENT_TIMEOUT' });
  const pids = await waitForPids(directory);
  t.mock.timers.tick(1000);
  t.mock.timers.reset();
  await rejection;
  assert.ok(supervisor.generation > initialGeneration);
  const stoppedGeneration = supervisor.generation;
  assert.ok(pids.every(exited), 'Owned child process tree must be gone before timeout settles');
  assert.equal((await supervisor.request('health')).healthy, true);
  assert.ok(supervisor.generation > stoppedGeneration);
});

test('queued cancellation does not kill running work; close waits for active cancellation cleanup', async t => {
  const { directory, supervisor } = await setup(t);
  const controller = new AbortController();
  const running = supervisor.request('hang', {}, { signal: controller.signal, timeoutMs: 10000 });
  const rejected = assert.rejects(running, { code: 'FS_ABORTED' });
  const pids = await waitForPids(directory);
  const queuedController = new AbortController();
  const queued = supervisor.request('health', {}, { signal: queuedController.signal });
  queuedController.abort();
  await assert.rejects(queued, { code: 'FS_ABORTED' });
  assert.equal(exited(pids[0]), false);
  controller.abort();
  await supervisor.dispose();
  await rejected;
  assert.ok(pids.every(exited));
});

test('POSIX cleanup waits for group disappearance after the leader exits', { skip: process.platform === 'win32' }, async t => {
  const { supervisor } = await setup(t);
  await supervisor.request('health');
  const child = supervisor.child;
  const kill = process.kill;
  let probes = 0;
  t.mock.method(process, 'kill', (pid, signal) => {
    if (pid === -child.pid && signal === 0) {
      assert.ok(child.exitCode !== null || child.signalCode !== null);
      if (++probes === 1) return true; // The last descendant is still being reaped.
      if (probes === 2) throw Object.assign(new Error('kill EPERM'), { code: 'EPERM' });
    }
    return kill(pid, signal);
  });
  await supervisor.stopProcess();
  assert.ok(probes >= 3, 'a denied probe cannot confirm group disappearance');
  assert.equal(supervisor.child, null);
});

test('POSIX permission denial when sending SIGKILL fails cleanup and blocks reuse', { skip: process.platform === 'win32' }, async t => {
  const { supervisor } = await setup(t);
  await supervisor.request('health');
  const child = supervisor.child;
  const denied = Object.assign(new Error('kill EPERM'), { code: 'EPERM' });
  const kill = process.kill;
  const stub = t.mock.method(process, 'kill', (pid, signal) => {
    if (pid === -child.pid && signal === 'SIGKILL') throw denied;
    return kill(pid, signal);
  });
  try {
    await assert.rejects(supervisor.stopProcess(), { code: 'DOCUMENT_PROCESS_CLEANUP_FAILED', cause: denied });
    assert.equal(supervisor.child, child);
    await assert.rejects(supervisor.request('health'), { code: 'DOCUMENT_PROCESS_CLEANUP_FAILED' });
  } finally {
    stub.mock.restore();
  }
});

test('队列中的请求超时后释放槽位，不终止当前进程', async t => {
  const { directory, supervisor } = await setup(t, { maxQueuedJobs: 1 });
  const controller = new AbortController();
  const running = assert.rejects(supervisor.request('hang', {}, { signal: controller.signal, timeoutMs: 30000 }), { code: 'FS_ABORTED' });
  await waitForPids(directory);
  const active = supervisor.child;
  const waiting = supervisor.request('health', {}, { timeoutMs: 40 });
  await assert.rejects(supervisor.request('health'), { code: 'DOCUMENT_BUSY' });
  await assert.rejects(waiting, { code: 'DOCUMENT_TIMEOUT', retryable: true });
  assert.equal(supervisor.current.op, 'hang');
  assert.equal(supervisor.child, active);
  const next = supervisor.request('health');
  controller.abort();
  await running;
  assert.equal((await next).healthy, true);
});

test('bad protocol, crash and oversized frame are controlled and recoverable', async t => {
  const { supervisor } = await setup(t);
  for (const [op, code] of [['bad', 'DOCUMENT_WORKER_PROTOCOL'], ['crash', 'DOCUMENT_WORKER_CRASH'], ['oversize', 'DOCUMENT_WORKER_PROTOCOL']]) {
    await assert.rejects(supervisor.request(op), { code });
    assert.equal((await supervisor.request('health')).healthy, true);
  }
});

test('late events of a replaced worker process do not touch the request of its successor', async t => {
  const { directory, supervisor } = await setup(t);
  assert.equal((await supervisor.request('health')).healthy, true);
  const replaced = supervisor.child;
  await assert.rejects(supervisor.request('crash'), { code: 'DOCUMENT_WORKER_CRASH' });
  const controller = new AbortController();
  const running = supervisor.request('hang', {}, { signal: controller.signal, timeoutMs: 10000 });
  const rejected = assert.rejects(running, { code: 'FS_ABORTED' });
  const pids = await waitForPids(directory);
  assert.notEqual(supervisor.child, replaced);
  replaced.stdout.emit('data', Buffer.from('a late reply of the earlier process\n'));
  replaced.emit('exit', 3, null);
  replaced.stdin.emit('error', new Error('write EPIPE'));
  replaced.emit('error', new Error('late process error'));
  await nextTurn();
  assert.equal(supervisor.current?.op, 'hang');
  assert.equal(exited(pids[0]), false);
  controller.abort();
  await rejected;
});

test('a worker that serves no request for its idle time is stopped; requests in between keep it', async t => {
  const { supervisor } = await setup(t, { idleMs: 600 });
  t.mock.timers.enable({ apis: ['setTimeout'] });
  assert.equal((await supervisor.request('health')).healthy, true);
  const first = supervisor.child;
  for (let round = 0; round < 4; round++) {
    await nextTurn();
    t.mock.timers.tick(supervisor.idleMs - 1);
    assert.equal((await supervisor.request('health')).healthy, true);
    assert.equal(supervisor.child, first);
  }
  const generation = supervisor.generation;
  await nextTurn();
  t.mock.timers.tick(supervisor.idleMs);
  assert.ok(supervisor.stopping);
  await supervisor.stopping;
  assert.equal(supervisor.child, null);
  assert.ok(exited(first.pid), 'the idle process is gone');
  assert.ok(supervisor.generation > generation);
  assert.equal((await supervisor.request('health')).healthy, true);
  assert.notEqual(supervisor.child, first);
  const second = supervisor.child;
  await nextTurn();
  t.mock.timers.tick(supervisor.idleMs);
  assert.ok(supervisor.stopping, 'the idle stop began');
  t.mock.timers.reset();
  assert.equal((await supervisor.request('health')).healthy, true);
  assert.notEqual(supervisor.child, second);
});

test('a running request is not stopped by the idle time', async t => {
  const { directory, supervisor } = await setup(t, { idleMs: 200 });
  t.mock.timers.enable({ apis: ['setTimeout'] });
  assert.equal((await supervisor.request('health')).healthy, true);
  const controller = new AbortController();
  const running = supervisor.request('hang', {}, { signal: controller.signal, timeoutMs: 20000 });
  const rejected = assert.rejects(running, { code: 'FS_ABORTED' });
  const pids = await waitForPids(directory);
  t.mock.timers.tick(supervisor.idleMs * 2);
  t.mock.timers.reset();
  assert.equal(supervisor.current?.op, 'hang');
  assert.equal(exited(pids[0]), false);
  controller.abort();
  await rejected;
});

test('retired worker is terminated before a queued request can use its poisoned pipeline', async t => {
  const { supervisor } = await setup(t);
  const first = supervisor.request('retire');
  const rejected = assert.rejects(first, { code: 'DOCUMENT_PARTIAL_CONVERSION' });
  const next = supervisor.request('health');
  await rejected;
  assert.equal((await next).healthy, true);
});

test('a worker error message is the sentence only when it is one short line without control characters', async t => {
  const { supervisor } = await setup(t);
  const report = message => supervisor
    .request('report', { codePoints: Array.from(message, character => character.codePointAt(0)) })
    .then(() => assert.fail('expected a rejection'), error => error);
  const sentence = 'Page must be from 1 to 3.';
  const accepted = await report(sentence);
  assert.equal(accepted.code, 'DOCUMENT_PARSE_FAILED');
  assert.equal(accepted.message, sentence);
  assert.equal(accepted.stage, 'parse');
  assert.equal(accepted.reason, 'fixture-reported');
  assert.deepEqual(accepted.details, { reason: 'fixture-reported', backend: 'pdf-text', failedPage: 2, checkedPages: 1 });
  assert.equal((await report('x'.repeat(300))).message, 'x'.repeat(300));
  const rejected = [
    'Traceback (most recent call last):\n  File "worker.py", line 1\n</content>',
    'carriage\rreturn',
    'escape \u001b[31m sequence',
    'tab\tseparated',
    'separator \u2028 line',
    'c1 \u0085 control',
    'x'.repeat(301),
    '',
  ];
  for (const raw of rejected) {
    const error = await report(raw);
    assert.equal(error.code, 'DOCUMENT_PARSE_FAILED', JSON.stringify(raw));
    assert.equal(error.message, 'Document worker reported a failure.', JSON.stringify(raw));
    assert.equal(error.details.workerMessage, raw);
    assert.equal(error.stage, 'parse');
    assert.equal(error.reason, 'fixture-reported');
  }
  assert.equal((await supervisor.request('health')).healthy, true);
});
