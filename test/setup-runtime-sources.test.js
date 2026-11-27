import assert from 'node:assert/strict';
import test from 'node:test';
import { dirname, join } from 'node:path';
import { tmpdir } from 'node:os';
import { mkdtemp, rm, symlink } from 'node:fs/promises';
import { setupEnvironment, discoverRuntimes, executableFingerprint, loadSetupPolicy, acquireManagedUv, probePython, probeUv, uvVersionAtLeast } from '../dist/setup-runtime.js';
import { runSetupProcess, SetupProcessError } from '../dist/setup-process.js';

test('setup child environment filters environment/installer injection and only forwards explicit network settings', () => {
  const injected = { VIRTUAL_ENV: 'external', CONDA_PREFIX: 'external', PYTHONHOME: 'external', PYTHONPATH: 'external', UV_PROJECT_ENVIRONMENT: 'external', UV_INDEX_URL: 'secret', PIP_CONFIG_FILE: 'external', HTTPS_PROXY: 'secret', API_TOKEN: 'secret' };
  const previous = Object.fromEntries(Object.keys(injected).map(key => [key, process.env[key]]));
  try {
    Object.assign(process.env, injected);
    const env = setupEnvironment(join(tmpdir(), 'docio-owned'));
    for (const key of Object.keys(injected)) assert.equal(env[key], undefined, key);
    assert.equal(env.PYTHONNOUSERSITE, '1');
    assert.equal(env.PYTHONDONTWRITEBYTECODE, '1');
    assert.equal(env.UV_PYTHON_DOWNLOADS, 'never');
    assert.match(env.UV_CACHE_DIR, /docio-owned/);
    assert.equal(setupEnvironment(undefined, { network: { proxy: 'http://127.0.0.1:7897', offline: true } }).HTTPS_PROXY, 'http://127.0.0.1:7897/');
    assert.throws(() => setupEnvironment(undefined, { network: { proxy: 'file:///tmp/proxy' } }));
  } finally { for (const [key, value] of Object.entries(previous)) value === undefined ? delete process.env[key] : process.env[key] = value; }
});

test('setup processes retain bounded output and exit status', async () => {
  const result = await runSetupProcess(process.execPath, ['-e', 'process.stdout.write("ready");process.stderr.write("diagnostic");process.exitCode=7'], { env: setupEnvironment() });
  assert.deepEqual(result, { stdout: 'ready', stderr: 'diagnostic', exitCode: 7 });
  await assert.rejects(runSetupProcess(process.execPath, ['-e', 'process.stdout.write("x".repeat(8192));setInterval(()=>{},1000)'], { env: setupEnvironment(), maxOutputBytes: 1024 }), error => error instanceof SetupProcessError && error.code === 'output-limit');
});

test('setup process timeout and explicit cancellation wait for child termination', async () => {
  await assert.rejects(runSetupProcess(process.execPath, ['-e', 'setInterval(()=>{},1000)'], { env: setupEnvironment(), timeoutMs: 100 }), error => error.code === 'timeout');
  const controller = new AbortController();
  const child = runSetupProcess(process.execPath, ['-e', 'console.log(process.pid);setInterval(()=>{},1000)'], {
    env: setupEnvironment(), signal: controller.signal,
    onOutput: (_stream, text) => { const pid = Number(text.trim()); assert.ok(pid > 0); controller.abort(); },
  });
  await assert.rejects(child, error => error.code === 'cancelled');
  await assert.rejects(runSetupProcess(process.execPath, [], { env: {}, signal: controller.signal }), error => error.code === 'cancelled');
});

test('setup process cancellation terminates owned grandchildren', async () => {
  const controller = new AbortController(); let grandchild;
  const script = 'const {spawn}=require("node:child_process");const c=spawn(process.execPath,["-e","setInterval(()=>{},1000)"],{stdio:"ignore"});console.log(c.pid);setInterval(()=>{},1000)';
  await assert.rejects(runSetupProcess(process.execPath, ['-e', script], {
    env: setupEnvironment(), signal: controller.signal,
    onOutput: (_stream, text) => { grandchild = Number(text.trim()); controller.abort(); },
  }), error => error.code === 'cancelled');
  assert.ok(grandchild > 0);
  assert.throws(() => process.kill(grandchild, 0), error => error.code === 'ESRCH');
});

test('setup processes reap descendants even when the original parent exits first', async () => {
  if (process.platform !== 'win32') return;
  const script = 'const {spawn}=require("node:child_process");const c=spawn(process.execPath,["-e","setInterval(()=>{},1000)"],{stdio:"ignore"});console.log(c.pid);setTimeout(()=>process.exit(0),100)';
  const result = await runSetupProcess(process.execPath, ['-e', script], { env: setupEnvironment() });
  assert.equal(result.exitCode, 0);
  const grandchild = Number(result.stdout.trim()); assert.ok(grandchild > 0);
  assert.throws(() => process.kill(grandchild, 0), error => error.code === 'ESRCH');
});

test('setup runner preserves argument boundaries and nonzero exit codes', async () => {
  const args = ['space value', 'literal"quote', 'trailing\\', '', '$(secret)', '& echo unsafe'];
  const result = await runSetupProcess(process.execPath, ['-e', 'console.log(JSON.stringify(process.argv.slice(1)));process.exitCode=254', ...args], { env: setupEnvironment() });
  assert.equal(result.exitCode, 254);
  assert.deepEqual(JSON.parse(result.stdout), args);
});

test('read-only discovery does not invent Desktop or PATH provenance', async () => {
  const result = await discoverRuntimes({ deployment: 'web', path: '' });
  assert.equal(result.desktopAvailability, 'not-applicable');
  assert.equal(result.node.origin, 'unknown');
  assert.equal(result.node.role, 'plugin-host');
  assert.equal(result.node.executableFingerprint, await executableFingerprint(result.node.realPath));
  assert.deepEqual(result.python, []); assert.deepEqual(result.uv, []);
  assert.equal(result.selectedPython, undefined);
  assert.equal((await discoverRuntimes({ deployment: 'desktop', path: '' })).desktopAvailability, 'unavailable');
});

test('setup policy fixes the bootstrap artifact and declares uv CLI compatibility', async () => {
  const policy = await loadSetupPolicy();
  assert.deepEqual(Object.keys(policy.platforms), ['win32-x64']);
  assert.deepEqual(policy.platforms['win32-x64'].pythonMinors, ['3.12', '3.13', '3.14']);
  assert.equal(policy.uv.version, '0.11.13');
  assert.equal(policy.uv.minimumCompatibleVersion, '0.11.13');
  assert.ok(policy.uv.verifiedProductionFlags.includes('--no-build'));
  assert.equal(policy.python.managedVersion, '3.12.13');
  assert.match(policy.uv.artifacts['win32-x64'].url, /^https:\/\/github\.com\/astral-sh\/uv\/releases\/download\/0\.11\.13\//);
  assert.match(policy.uv.artifacts['win32-x64'].sha256, /^[a-f0-9]{64}$/);
});

test('uv compatibility uses a minimum version floor, not an exact-version allowlist', () => {
  assert.equal(uvVersionAtLeast('0.11.13', '0.11.13'), true);
  assert.equal(uvVersionAtLeast('0.11.14', '0.11.13'), true);
  assert.equal(uvVersionAtLeast('0.12.0', '0.11.13'), true);
  assert.equal(uvVersionAtLeast('0.11.12', '0.11.13'), false);
  assert.equal(uvVersionAtLeast('uv-0.12.0', '0.11.13'), false);
});

const testUv = process.env.DOCIO_SETUP_TEST_UV;
test('real uv satisfies the compatible version floor and required CLI flags', { skip: !testUv }, async () => {
  const evidence = await probeUv(testUv, { explicit: true });
  assert.equal(evidence.compatible, true, evidence.reason);
  assert.ok(evidence.capabilities.includes('locked-sync'));
  assert.ok(evidence.capabilities.includes('private-python-install'));
});

test('offline managed acquisition refuses without creating storage', async () => {
  const root = await mkdtemp(join(tmpdir(), 'docio-runtime-'));
  try { await assert.rejects(acquireManagedUv(join(root, 'absent'), { network: { offline: true } }), /offline/); }
  finally { await rm(root, { recursive: true, force: true }); }
});

test('managed acquisition refuses redirected private storage', async () => {
  if (process.platform !== 'win32' || process.arch !== 'x64') return;
  const root = await mkdtemp(join(tmpdir(), 'docio-runtime-'));
  try {
    const target = join(root, 'external'); const linked = join(root, 'linked');
    const { mkdir } = await import('node:fs/promises'); await mkdir(target);
    await symlink(target, linked, 'junction');
    await assert.rejects(acquireManagedUv(linked), /redirect/);
  } finally { await rm(root, { recursive: true, force: true }); }
});

test('Python probe rejects command aliases before execution', async () => {
  await assert.rejects(probePython('python'), /absolute/);
});

const testPython = process.env.DOCIO_SETUP_TEST_PYTHON;
test('real CPython source selection, provenance and venv base isolation', { skip: !testPython }, async () => {
  const probe = await probePython(testPython, { explicit: true });
  assert.equal(probe.compatible, true);
  assert.ok((await loadSetupPolicy()).platforms['win32-x64'].pythonMinors.includes(probe.version.split('.').slice(0, 2).join('.')));
  assert.equal(probe.origin, 'explicit-other');
  assert.equal(probe.requiresChoice, false);
  assert.ok(probe.baseExecutable); assert.match(probe.baseFingerprint, /^[a-f0-9]{64}$/);
  const pathOnly = await discoverRuntimes({ path: dirname(testPython), deployment: 'desktop' });
  assert.equal(pathOnly.selectedPython, undefined);
  assert.ok(pathOnly.python.some(p => p.origin === 'unknown' && p.requiresChoice));
  const trusted = { executable: testPython, realPath: probe.realPath, executableFingerprint: probe.executableFingerprint, providerRevision: 'test-payload-1', origin: 'desktop-bundled', discoveredBy: 'payload-manifest' };
  assert.equal((await probePython(testPython, { evidence: trusted })).origin, 'desktop-bundled');
  await assert.rejects(probePython(testPython, { evidence: { ...trusted, executableFingerprint: '0'.repeat(64) } }), /no longer matches/);
  if (probe.role === 'python-venv') {
    assert.notEqual(probe.prefix, probe.basePrefix);
    assert.ok(probe.capabilities.includes('venv-base-only'));
    assert.notEqual(probe.realPath, probe.baseExecutable);
  }
});
