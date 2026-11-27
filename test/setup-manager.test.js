import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash, randomUUID } from 'node:crypto';
import { mkdir, writeFile, readFile, readdir, rm, symlink, access } from 'node:fs/promises';
import { join, dirname } from 'node:path';
import { tmpdir } from 'node:os';
import { setTimeout as sleep } from 'node:timers/promises';
import { SetupManager } from '../dist/setup-manager.js';
import { SetupStorage, setupHash } from '../dist/setup-storage.js';
import { workspaceTemporary } from './workspace-temporary.js';

const terminal = new Set(['succeeded', 'failed', 'cancelled', 'interrupted']);
const hash = value => createHash('sha256').update(value).digest('hex');
const deferred = () => {
  let resolve, reject;
  const promise = new Promise((done, fail) => { resolve = done; reject = fail; });
  return { promise, resolve, reject };
};
async function until(read, predicate, message = 'condition did not become true') {
  const deadline = Date.now() + 8_000;
  do {
    const value = await read();
    if (predicate(value)) return value;
    await sleep(20);
  } while (Date.now() < deadline);
  assert.fail(message);
}
const completed = (manager, id) => until(() => manager.status(id), value => terminal.has(value?.phase), 'setup job did not finish');
const hasCode = code => error => error?.code === code;

test('default setup backend can be constructed without runtime acquisition', async () => {
  const manager = new SetupManager({ home: join(tmpdir(), `docio-default-backend-${randomUUID()}`), profile: 'default-backend' });
  await manager.close();
});

async function fixture(t, options = {}) {
  const scratch = await workspaceTemporary('docio-setup-manager-');
  const home = join(scratch, 'home');
  const runtimes = join(scratch, 'runtimes');
  await mkdir(runtimes);
  const python = join(runtimes, process.platform === 'win32' ? 'python.exe' : 'python');
  const uv = join(runtimes, process.platform === 'win32' ? 'uv.exe' : 'uv');
  await writeFile(python, 'base interpreter fixture');
  await writeFile(uv, 'uv installer fixture');
  const state = { calls: [], discoveries: 0, verifications: [], probes: [], sync: undefined, verify: undefined };
  const evidence = async (executable, kind) => {
    const fingerprint = hash(await readFile(executable));
    return {
      id: hash(`${kind}:${executable}:${fingerprint}`), kind,
      role: kind === 'python' ? 'python-base' : 'package-installer',
      executable, realPath: executable, executableFingerprint: fingerprint,
      origin: 'explicit-other', owner: 'other-tool', discoveredBy: 'explicit-config',
      version: kind === 'python' ? '3.12.11' : '0.11.2', platform: process.platform,
      architecture: process.arch, implementation: kind === 'python' ? 'CPython' : undefined,
      ...(kind === 'python' ? { baseExecutable: executable, baseFingerprint: fingerprint } : {}),
      capabilities: [], compatible: true, requiresChoice: false,
    };
  };
  const goodVerification = venv => ({
    capabilities: Object.fromEntries(['word', 'workbook', 'structured'].map(name => [name, { ready: true }])),
    distributions: [{ name: 'olefile', version: '0.47', location: join(venv, 'site-packages') }],
  });
  const backend = {
    async discover() {
      state.discoveries++;
      return {
        node: { compatible: true, executable: process.execPath, version: process.versions.node },
        python: [await evidence(python, 'python')], uv: [await evidence(uv, 'uv')],
        desktopAvailability: 'not-applicable', diagnostics: [],
      };
    },
    async python(path, options) {
      state.probes.push(path);
      const result = await evidence(path, 'python');
      await state.probe?.(path, options);
      return result;
    },
    uv: path => evidence(path, 'uv'),
    async acquireUv() { assert.fail('explicit runtime selection must not download uv'); },
    async acquirePython() { assert.fail('explicit runtime selection must not download Python'); },
    async run(executable, args, runOptions) {
      state.calls.push({ executable, args: [...args], ...runOptions });
      if (args[0] === 'venv') {
        const venv = args.at(-1);
        const privatePython = join(venv, process.platform === 'win32' ? 'Scripts/python.exe' : 'bin/python');
        await mkdir(dirname(privatePython), { recursive: true });
        await writeFile(privatePython, 'private interpreter fixture');
        await writeFile(join(venv, 'pyvenv.cfg'), 'include-system-site-packages = false\n');
      } else if (args[0] === 'sync') {
        const result = await state.sync?.({ executable, args, ...runOptions });
        if (result) return result;
      } else assert.fail(`unexpected setup process: ${args.join(' ')}`);
      return { exitCode: 0, stdout: '', stderr: '' };
    },
    async verify(executable, venv, project, signal) {
      state.verifications.push({ executable, venv, project, signal });
      assert.equal(await readFile(join(venv, 'pyvenv.cfg'), 'utf8'), 'include-system-site-packages = false\n');
      assert.ok((await readFile(join(project, 'uv.lock'))).length > 0);
      return state.verify ? state.verify({ executable, venv, project, signal }) : goodVerification(venv);
    },
  };
  const managers = [];
  const managerFor = (profile = 'test-profile', overrides = {}) => {
    const manager = new SetupManager({ home, profile, ...options, ...overrides }, backend);
    managers.push(manager);
    return manager;
  };
  t.after(async () => {
    state.cleanup?.();
    await Promise.all(managers.map(manager => manager.close()));
    await rm(scratch, { recursive: true, force: true });
  });
  const selection = { python: { kind: 'explicit', path: python }, uv: { kind: 'explicit', path: uv } };
  const prepare = async (manager, selected = selection) => {
    const plan = await manager.plan(selected);
    const job = await manager.start({ requestId: randomUUID(), planId: plan.id });
    return completed(manager, job.id);
  };
  return { scratch, home, python, uv, state, managerFor, selection, prepare, goodVerification };
}

test('inspection is read-only and a saved plan does not install until explicitly started', async t => {
  const f = await fixture(t);
  const manager = f.managerFor();
  const inspected = await manager.inspect();
  assert.equal(inspected.environment.state, 'missing');
  await assert.rejects(access(f.home), { code: 'ENOENT' });
  assert.equal(f.state.calls.length, 0);
  const plan = await manager.plan(f.selection);
  assert.equal(f.state.calls.length, 0);
  assert.equal(await manager.status(), null);
  await assert.rejects(access(join(manager.storage.root, 'environments')), { code: 'ENOENT' });
  const job = await manager.start({ requestId: 'explicit-start', planId: plan.id });
  assert.equal((await completed(manager, job.id)).phase, 'succeeded');
});

test('setup installs only inside its final generation with locked production dependencies and private caches', async t => {
  const f = await fixture(t);
  const manager = f.managerFor();
  assert.equal((await f.prepare(manager)).phase, 'succeeded');
  const binding = await manager.resolveBinding();
  assert.equal(f.state.calls.length, 2);
  const [create, sync] = f.state.calls;
  const generation = join(manager.storage.root, 'environments', binding.generation);
  const venv = join(generation, 'venv');
  assert.equal(create.args.at(-1), venv);
  assert.equal(binding.pythonExecutable, join(venv, process.platform === 'win32' ? 'Scripts/python.exe' : 'bin/python'));
  assert.equal(f.state.verifications[0].executable, binding.pythonExecutable);
  for (const call of [create, sync]) {
    assert.equal(call.executable, f.uv);
    assert.equal(call.cwd, join(generation, 'project'));
    assert.ok(call.args.includes('--no-config'));
    assert.ok(call.args.includes('--no-python-downloads'));
    assert.equal(call.args[call.args.indexOf('--python') + 1], f.python);
    assert.equal(call.env.UV_PROJECT_ENVIRONMENT, venv);
    assert.equal(call.env.UV_CACHE_DIR, join(manager.storage.root, 'cache', 'uv'));
    assert.equal(call.env.PYTHONNOUSERSITE, '1');
  }
  for (const flag of ['--locked', '--no-default-groups', '--no-install-project', '--no-editable', '--no-build']) assert.ok(sync.args.includes(flag));
  assert.equal(await readFile(f.python, 'utf8'), 'base interpreter fixture');
  assert.equal(await readFile(f.uv, 'utf8'), 'uv installer fixture');
  assert.equal(binding.venvFingerprint, hash(await readFile(binding.pythonExecutable)));
});

test('request identity is idempotent and cannot be reassigned to another plan', async t => {
  const f = await fixture(t);
  const manager = f.managerFor();
  const plan = await manager.plan(f.selection);
  const first = await manager.start({ requestId: 'same-request', planId: plan.id });
  const repeated = await manager.start({ requestId: 'same-request', planId: plan.id });
  assert.equal(repeated.id, first.id);
  assert.equal((await completed(manager, first.id)).phase, 'succeeded');
  const otherPlan = await manager.plan(f.selection);
  await assert.rejects(manager.start({ requestId: 'same-request', planId: otherPlan.id }), hasCode('SETUP_REQUEST_CONFLICT'));
  assert.equal(f.state.calls.filter(call => call.args[0] === 'sync').length, 1);
});

test('cancellation waits for the running installer to settle and deletes only its owned candidate', async t => {
  const f = await fixture(t);
  const manager = f.managerFor();
  const entered = deferred(), aborted = deferred(), exited = deferred();
  f.state.cleanup = () => exited.resolve();
  f.state.sync = async ({ signal }) => {
    entered.resolve();
    await new Promise(resolve => signal.addEventListener('abort', resolve, { once: true }));
    aborted.resolve();
    await exited.promise;
    throw new Error('installer exited after abort');
  };
  const plan = await manager.plan(f.selection);
  const job = await manager.start({ requestId: 'cancel-install', planId: plan.id });
  await entered.promise;
  const candidate = (await manager.status(job.id)).generation;
  let cancelFinished = false;
  const cancelling = manager.cancel(job.id).then(result => { cancelFinished = true; return result; });
  await aborted.promise;
  assert.equal(cancelFinished, false);
  await access(join(manager.storage.root, 'environments', candidate));
  exited.resolve();
  assert.equal((await cancelling).phase, 'cancelled');
  await assert.rejects(access(join(manager.storage.root, 'environments', candidate)), { code: 'ENOENT' });
  await assert.rejects(manager.resolveBinding(), hasCode('SETUP_REQUIRED'));
});

test('two profiles sharing one data root create a single generation', async t => {
  const f = await fixture(t);
  const first = f.managerFor('one'), second = f.managerFor('two');
  const [firstPlan, secondPlan] = await Promise.all([first.plan(f.selection), second.plan(f.selection)]);
  const [a, b] = await Promise.all([
    first.start({ requestId: 'first', planId: firstPlan.id }),
    second.start({ requestId: 'second', planId: secondPlan.id }),
  ]);
  assert.equal((await completed(first, a.id)).phase, 'succeeded');
  assert.equal((await completed(second, b.id)).phase, 'succeeded');
  assert.equal((await first.resolveBinding()).generation, (await second.resolveBinding()).generation);
  assert.equal(f.state.calls.filter(call => call.args[0] === 'venv').length, 1);
  assert.equal(f.state.calls.filter(call => call.args[0] === 'sync').length, 1);
});

test('cancelling a shared owner preserves the installer while another profile still needs it', async t => {
  const f = await fixture(t);
  const first = f.managerFor('owner'), second = f.managerFor('waiting');
  const entered = deferred(), finish = deferred();
  f.state.cleanup = () => finish.resolve();
  let installerSignal;
  f.state.sync = async ({ signal }) => { installerSignal = signal; entered.resolve(); await finish.promise; };
  const aPlan = await first.plan(f.selection), bPlan = await second.plan(f.selection);
  const a = await first.start({ requestId: 'owner', planId: aPlan.id });
  await entered.promise;
  const b = await second.start({ requestId: 'waiting', planId: bPlan.id });
  await until(async () => {
    const identities = await first.storage.list('setup-state/claims');
    return Promise.all(identities.map(identity => first.storage.list(`setup-state/claims/${identity}`)));
  }, groups => groups.some(names => names.length === 2));
  const cancelling = first.cancel(a.id);
  await until(async () => {
    const identities = await first.storage.list('setup-state/claims');
    return Promise.all(identities.map(identity => first.storage.list(`setup-state/claims/${identity}`)));
  }, groups => groups.some(names => names.length === 1));
  assert.equal(installerSignal.aborted, false);
  finish.resolve();
  assert.equal((await cancelling).phase, 'cancelled');
  assert.equal((await completed(second, b.id)).phase, 'succeeded');
  await assert.rejects(first.resolveBinding(), hasCode('SETUP_REQUIRED'));
  assert.equal((await second.resolveBinding()).capabilities.structured.ready, true);
  assert.equal(f.state.calls.filter(call => call.args[0] === 'sync').length, 1);
});

test('a failed upgrade retains the previous profile binding and verified generation', async t => {
  const f = await fixture(t);
  const manager = f.managerFor();
  assert.equal((await f.prepare(manager)).phase, 'succeeded');
  const original = await manager.resolveBinding();
  const alternate = join(f.scratch, process.platform === 'win32' ? 'alternate.exe' : 'alternate');
  await writeFile(alternate, 'another base interpreter');
  f.state.sync = async () => ({ exitCode: 1, stdout: '', stderr: 'offline' });
  const failed = await f.prepare(manager, { ...f.selection, python: { kind: 'explicit', path: alternate } });
  assert.equal(failed.phase, 'failed');
  assert.equal(failed.error.code, 'SETUP_DEPENDENCY_INSTALL_FAILED');
  assert.equal((await manager.resolveBinding()).generation, original.generation);
  await access(original.pythonExecutable);
  assert.deepEqual(await manager.storage.list('environments'), [original.generation]);
});

test('a source interpreter changed after plan approval is rejected before creating a venv', async t => {
  const f = await fixture(t);
  const manager = f.managerFor();
  const plan = await manager.plan(f.selection);
  await writeFile(f.python, 'changed executable content');
  const job = await manager.start({ requestId: 'source-drift', planId: plan.id });
  const result = await completed(manager, job.id);
  assert.equal(result.phase, 'failed');
  assert.equal(result.error.code, 'SETUP_SOURCE_CHANGED');
  assert.equal(f.state.calls.length, 0);
});

test('a verified binding is reused while its files are unchanged, and any change verifies in full again', async t => {
  const f = await fixture(t);
  const manager = f.managerFor();
  assert.equal((await f.prepare(manager)).phase, 'succeeded');
  const probes = () => f.state.probes.length;

  let before = probes();
  const [first, second] = await Promise.all([manager.resolveBinding(), manager.resolveBinding()]);
  assert.equal(probes(), before + 1);
  for (let round = 0; round < 3; round++) assert.deepEqual(await manager.resolveBinding(), first);
  assert.equal(probes(), before + 1);
  assert.notEqual(first, second);
  first.capabilities.workbook.ready = false;
  assert.equal((await manager.resolveBinding()).capabilities.workbook.ready, true);

  const other = f.managerFor();
  before = probes();
  assert.equal((await other.resolveBinding()).generation, second.generation);
  assert.equal(probes(), before + 1);

  f.state.verify = ({ venv }) => {
    const verification = f.goodVerification(venv);
    return { ...verification, capabilities: { ...verification.capabilities, word: { ready: false, reason: 'changed after verification' } } };
  };
  before = probes();
  await manager.verify();
  assert.deepEqual((await manager.resolveBinding()).capabilities.word, { ready: false, reason: 'changed after verification' });
  assert.equal(probes(), before + 1);
  assert.equal((await manager.resolveBinding()).capabilities.word.ready, false);
  assert.equal(probes(), before + 1);

  await writeFile(f.python, 'an updated base interpreter');
  await assert.rejects(manager.resolveBinding(), hasCode('SETUP_SOURCE_CHANGED'));
  await assert.rejects(manager.resolveBinding(), hasCode('SETUP_SOURCE_CHANGED'));
  await writeFile(f.python, 'base interpreter fixture');
  assert.equal((await manager.resolveBinding()).generation, second.generation);
});

test('changes to a bound private interpreter require repair before worker use', async t => {
  const f = await fixture(t);
  const manager = f.managerFor();
  const initial = await f.prepare(manager);
  assert.equal(initial.phase, 'succeeded', JSON.stringify(initial));
  const binding = await manager.resolveBinding();
  await writeFile(binding.pythonExecutable, 'replaced private interpreter');
  await assert.rejects(manager.resolveBinding(), hasCode('SETUP_REPAIR_REQUIRED'));
  assert.equal((await manager.inspect()).environment.state, 'repair-required');
});

test('verification observes a concurrent binding replacement and fails after unbinding', async t => {
  const f = await fixture(t);
  const manager = f.managerFor(), successor = f.managerFor('successor');
  const original = await f.prepare(manager);
  assert.equal(original.phase, 'succeeded');
  const alternate = join(f.scratch, process.platform === 'win32' ? 'alternate.exe' : 'alternate');
  await writeFile(alternate, 'another base interpreter');
  const updated = await f.prepare(successor, { ...f.selection, python: { kind: 'explicit', path: alternate } });
  assert.equal(updated.phase, 'succeeded');
  assert.notEqual(updated.generation, original.generation);
  const replacement = await successor.storage.read(`bindings/${setupHash(successor.profile)}.json`);
  const bindingPath = `bindings/${setupHash(manager.profile)}.json`;

  for (const present of [true, false]) {
    const probing = deferred(), finish = deferred();
    f.state.cleanup = () => finish.resolve();
    f.state.probe = () => { f.state.probe = undefined; probing.resolve(); return finish.promise; };
    const cold = f.managerFor();
    const result = cold.resolveBinding();
    const verified = present ? result : assert.rejects(result, hasCode('SETUP_REQUIRED'));
    await probing.promise;
    if (present) await manager.storage.write(bindingPath, { ...replacement, profile: manager.profile });
    else await manager.storage.remove(bindingPath);
    finish.resolve();
    const value = await verified;
    if (present) {
      assert.equal(value.generation, updated.generation);
      assert.equal((await cold.resolveBinding()).generation, updated.generation);
    }
  }
});

test('changes to generation lock inputs prevent binding reuse and require a fresh generation', async t => {
  const f = await fixture(t);
  const manager = f.managerFor();
  const initial = await f.prepare(manager);
  assert.equal(initial.phase, 'succeeded', JSON.stringify(initial));
  const binding = await manager.resolveBinding();
  await writeFile(join(manager.storage.root, 'environments', binding.generation, 'project', 'uv.lock'), 'altered lock file');
  await assert.rejects(manager.resolveBinding(), hasCode('SETUP_REPAIR_REQUIRED'));
  const plan = await manager.plan(f.selection);
  assert.equal(plan.actions.some(action => action.kind === 'reuse'), false);
});

test('a legacy Python path requires a new selection and leaves storage untouched', async t => {
  const f = await fixture(t);
  const manager = f.managerFor('legacy', { legacyPythonPath: f.python });
  await assert.rejects(manager.plan(f.selection), hasCode('SETUP_LEGACY_CONFIGURATION'));
  await assert.rejects(manager.resolveBinding(), hasCode('SETUP_LEGACY_CONFIGURATION'));
  assert.equal((await manager.inspect()).environment.state, 'repair-required');
  assert.equal(f.state.calls.length, 0);
  await assert.rejects(access(f.home), { code: 'ENOENT' });
});

test('redirected storage directories are rejected without modifying the target', async t => {
  const f = await fixture(t);
  const storage = new SetupStorage(f.home);
  await storage.directory('safe');
  const outside = join(f.scratch, 'outside');
  await mkdir(outside);
  await writeFile(join(outside, 'sentinel'), 'keep');
  await symlink(outside, join(storage.root, 'redirected'), process.platform === 'win32' ? 'junction' : 'dir');
  await assert.rejects(storage.write('redirected/record.json', { bad: true }), hasCode('SETUP_STORAGE_UNSAFE'));
  assert.deepEqual(await readdir(outside), ['sentinel']);
  assert.equal(await readFile(join(outside, 'sentinel'), 'utf8'), 'keep');
});

test('storage cleanup refuses another owner and a committed generation', async t => {
  const f = await fixture(t);
  const storage = new SetupStorage(f.home);
  const generation = randomUUID();
  const owner = { token: 'actual-owner', state: 'preparing' };
  await storage.write(`environments/${generation}/owner.json`, owner);
  await assert.rejects(storage.removeGeneration(generation, 'other-owner'), hasCode('SETUP_STORAGE_UNSAFE'));
  await storage.write(`environments/${generation}/owner.json`, { ...owner, state: 'ready' });
  await assert.rejects(storage.removeGeneration(generation, owner.token), hasCode('SETUP_STORAGE_UNSAFE'));
  await access(join(storage.root, 'environments', generation, 'owner.json'));
});

test('a restarted manager reports an interrupted dead-owner job without resuming installation', async t => {
  const f = await fixture(t);
  const manager = f.managerFor();
  const id = randomUUID();
  await manager.storage.write(`setup-state/jobs/${id}.json`, {
    id, requestId: 'previous-host', planId: randomUUID(), profile: 'test-profile',
    phase: 'installing-dependencies', createdAt: new Date().toISOString(), updatedAt: new Date().toISOString(),
    pid: 2_147_483_647, token: randomUUID(),
  });
  await manager.storage.write(`setup-state/latest/${setupHash('test-profile')}.json`, { jobId: id });
  const restarted = f.managerFor();
  assert.equal((await restarted.status()).phase, 'interrupted');
  const inspection = await restarted.inspect();
  assert.equal(inspection.lastJob.phase, 'interrupted');
  assert.equal(inspection.environment.state, 'missing');
  assert.equal(f.state.calls.length, 0);
});

test('reuse must reject verification returning ready false before binding another profile', async t => {
  const f = await fixture(t);
  const first = f.managerFor('original');
  const initial = await f.prepare(first);
  assert.equal(initial.phase, 'succeeded', JSON.stringify(initial));
  f.state.verify = ({ venv }) => {
    const result = f.goodVerification(venv);
    result.capabilities.structured = { ready: false, reason: 'presentation parsing failed' };
    return result;
  };
  const second = f.managerFor('reuse');
  const plan = await second.plan(f.selection);
  assert.ok(plan.actions.some(action => action.kind === 'reuse'));
  const job = await second.start({ requestId: 'reuse-invalid', planId: plan.id });
  const result = await completed(second, job.id);
  assert.equal(result.phase, 'failed');
  assert.equal(result.error.code, 'SETUP_VERIFICATION_FAILED');
  await assert.rejects(second.resolveBinding(), hasCode('SETUP_REQUIRED'));
  assert.equal(f.state.calls.filter(call => call.args[0] === 'sync').length, 1);
});

test('verification failure remains repair-required on later inspection and after a manager restart', async t => {
  const f = await fixture(t);
  const manager = f.managerFor();
  const initial = await f.prepare(manager);
  assert.equal(initial.phase, 'succeeded', JSON.stringify(initial));
  f.state.verify = ({ venv }) => {
    const result = f.goodVerification(venv);
    result.capabilities.workbook = { ready: false, reason: 'Legacy XLS inspection verification failed' };
    return result;
  };
  const inspection = await manager.verify();
  assert.equal(inspection.environment.state, 'repair-required');
  assert.match(inspection.environment.reason, /workbook/);
  assert.equal(inspection.capabilities.workbook.ready, false);
  assert.equal(inspection.capabilities.structured.ready, true);
  assert.equal((await manager.inspect()).environment.state, 'repair-required');
  const restarted = f.managerFor();
  assert.equal((await restarted.inspect()).environment.state, 'repair-required');
});

test('a crashed verifier persists an unavailable environment instead of leaving a stale ready result', async t => {
  const f = await fixture(t);
  const manager = f.managerFor();
  const initial = await f.prepare(manager);
  assert.equal(initial.phase, 'succeeded', JSON.stringify(initial));
  f.state.verify = () => { throw Object.assign(new Error('verifier exited with code 1'), { code: 'SETUP_VERIFICATION_FAILED' }); };
  try { await manager.verify(); } catch (error) { assert.equal(error.code, 'SETUP_VERIFICATION_FAILED'); }
  assert.equal((await manager.inspect()).environment.state, 'repair-required');
  assert.equal((await f.managerFor().inspect()).environment.state, 'repair-required');
});

 test('closing waits for a manual verification and does not invalidate a healthy generation on cancellation', async t => {
  const f = await fixture(t);
  const manager = f.managerFor();
  await f.prepare(manager);
  const started = deferred(), release = deferred();
  f.state.verify = async ({ signal, venv }) => {
    started.resolve();
    await new Promise(done => signal.addEventListener('abort', done, { once: true }));
    await release.promise;
    throw Object.assign(new Error('cancelled'), { code: 'SETUP_CANCELLED' });
  };
  const verified = manager.verify().catch(error => error);
  await started.promise;
  let closed = false;
  const closing = manager.close().then(() => { closed = true; });
  await sleep(30);
  assert.equal(closed, false);
  release.resolve(); await verified; await closing;
  f.state.verify = undefined;
  assert.equal((await f.managerFor().inspect()).environment.state, 'ready');
});

test('independent lock claims serialize concurrent owners and ignore dead process claims', async t => {
  const f = await fixture(t);
  const storage = f.managerFor().storage;
  const token = randomUUID();
  await storage.write(`locks/bakery-test/2147483000-${token}.json`, { pid: 2147483000, token, choosing: true, ticket: 0 });
  let active = 0, maximum = 0, completed = 0;
  await Promise.all(Array.from({ length: 16 }, async () => {
    const release = await storage.lock('bakery-test', undefined, 8000);
    active++; maximum = Math.max(maximum, active);
    await sleep(2); active--; completed++;
    await release();
  }));
  assert.equal(maximum, 1); assert.equal(completed, 16);
  assert.deepEqual((await storage.list('locks/bakery-test')), [`2147483000-${token}.json`]);
});

test('Windows setup locks recheck a peer that cannot be opened during ticket selection or release', {
  skip: process.platform !== 'win32',
}, async t => {
  const { home } = await fixture(t);
  const owner = new SetupStorage(home), waiter = new SetupStorage(home);
  const key = 'peer-transition', prefix = `locks/${key}`;
  const releaseOwner = await owner.lock(key);
  const peer = `${prefix}/${(await owner.list(prefix))[0]}`;
  const read = waiter.read.bind(waiter), write = waiter.write.bind(waiter);
  const denied = Object.assign(new Error('Peer cannot be opened'), { code: 'EPERM', syscall: 'open' });
  let ticket, selectionReads = 0, admissionReads = 0;
  t.mock.method(waiter, 'read', async name => {
    if (name !== peer) return read(name);
    if (ticket === undefined && ++selectionReads === 1) throw denied;
    if (ticket !== undefined && ++admissionReads === 1) throw denied;
    if (admissionReads === 3) {
      await releaseOwner();
      throw denied;
    }
    return read(name);
  });
  t.mock.method(waiter, 'write', async (name, claim) => {
    await write(name, claim);
    ticket = claim.ticket;
  });
  const release = await waiter.lock(key);
  assert.equal(ticket, 2, 'the still-live peer must count toward the next ticket');
  assert.equal(admissionReads, 4, 'wait for the live owner, then confirm its claim has disappeared');
  await release();
  assert.deepEqual(await owner.list(prefix), []);
});

test('Windows setup lock read retries preserve cancellation, timeout and persistent errors', {
  skip: process.platform !== 'win32',
}, async t => {
  const { home } = await fixture(t);
  const owner = new SetupStorage(home), waiter = new SetupStorage(home);
  const key = 'unreadable-peer', prefix = `locks/${key}`;
  const releaseOwner = await owner.lock(key);
  const [filename] = await owner.list(prefix);
  const denied = Object.assign(new Error('Cannot read peer'), { code: 'EPERM', syscall: 'open' });
  const read = waiter.read.bind(waiter);
  const abort = new AbortController();
  let cancel = false, attempts = 0;
  t.mock.method(waiter, 'read', async name => {
    if (name !== `${prefix}/${filename}`) return read(name);
    attempts++;
    if (cancel) abort.abort();
    throw denied;
  });
  await assert.rejects(waiter.lock(key), error => error === denied);
  assert.ok(attempts > 1);
  denied.syscall = 'lstat';
  attempts = 0;
  await assert.rejects(waiter.lock(key), error => error === denied);
  assert.equal(attempts, 1);
  denied.syscall = 'open';
  await assert.rejects(waiter.lock(key, undefined, 1), { code: 'SETUP_BUSY' });
  cancel = true;
  await assert.rejects(waiter.lock(key, abort.signal), { code: 'SETUP_CANCELLED' });
  assert.deepEqual(await owner.list(prefix), [filename], 'each unsuccessful waiter removes only its own claim');
  await releaseOwner();
});

test('a Windows lock retry that finishes after its deadline cannot grant the lock', {
  skip: process.platform !== 'win32',
}, async t => {
  const { home } = await fixture(t);
  const owner = new SetupStorage(home), waiter = new SetupStorage(home);
  const key = 'deadline-during-read', prefix = `locks/${key}`;
  const releaseOwner = await owner.lock(key);
  const [filename] = await owner.list(prefix);
  const read = waiter.read.bind(waiter);
  let now = 0, peerReads = 0;
  t.mock.method(Date, 'now', () => now);
  t.mock.method(waiter, 'read', async name => {
    if (name === `${prefix}/${filename}`) {
      peerReads++;
      if (peerReads === 2) throw Object.assign(new Error('Deleting claim'), { code: 'EPERM', syscall: 'open' });
      if (peerReads === 3) {
        await releaseOwner();
        now = 51;
      }
    }
    return read(name);
  });
  await assert.rejects(waiter.lock(key, undefined, 50), { code: 'SETUP_BUSY' });
  assert.equal(peerReads, 3);
  assert.deepEqual(await owner.list(prefix), []);
});
