import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { runCli } from '../dist/cli-command.js';
import { SetupError } from '../dist/setup-storage.js';

function context(overrides = {}) {
  const calls = [], outputs = [], errors = [];
  const inspection = { profile: 'document-dev', environment: { state: 'needs-choice' }, candidates: { python: [], uv: [] } };
  const manager = {
    inspect: async () => { calls.push('inspect'); return inspection; },
    plan: async selection => { calls.push(['plan', selection]); return { id: 'plan-1', selection, writes: ['C:/private/home'], sources: { pythonPackages: 'wheel-source', tools: 'tool-source' } }; },
    start: async request => { calls.push(['start', request]); return { id: 'job-1', phase: 'succeeded' }; },
    status: async () => { calls.push('status'); return { id: 'job-1', phase: 'succeeded' }; },
    cancel: async () => { calls.push('cancel'); },
    resolveBinding: async () => { calls.push('binding'); return { pythonExecutable: 'private-venv/python' }; },
    close: async () => { calls.push('close'); },
    ...overrides,
  };
  const dependencies = {
    createManager: options => { calls.push(['create', options]); return manager; },
    runDoctor: async options => { calls.push(['doctor', options]); },
    version: async () => '0.8.0', output: text => outputs.push(text), error: text => errors.push(text),
  };
  return { calls, outputs, errors, dependencies, manager };
}

test('help and version require no environment, including doctor help', async () => {
  for (const args of [[], ['--help'], ['--version'], ['doctor', '--help'], ['doctor', '--version'], ['setup', '--help']]) {
    const c = context();
    assert.equal(await runCli(args, c.dependencies), 0);
    assert.deepEqual(c.calls, []);
    assert.ok(c.outputs.length);
  }
});

test('status is read-only and passes the exact DSH home/profile scope', async () => {
  const c = context();
  assert.equal(await runCli(['status', '--profile', 'document-dev', '--home', 'C:/selected-home'], c.dependencies), 0);
  assert.deepEqual(c.calls, [['create', { home: 'C:/selected-home', profile: 'document-dev' }], 'inspect', 'close']);
});

test('setup syntax requires a single exact profile name and rejects worker bypass options', async () => {
  for (const args of [
    ['setup', '--yes'], ['setup', '--profile', '../default'], ['setup', '--profile', 'a/b'],
    ['setup', '--profile', 'a\\b'], ['setup', '--profile', '..'], ['setup', '--profile', ' name '],
    ['setup', '--profile', 'dev', '--python', 'p', '--download-python'],
    ['setup', '--profile', 'dev', '--uv', 'u', '--download-uv'],
    ['doctor', '--python', 'p'], ['doctor', '--model-dir', 'm'], ['status', '--yes'],
    ['doctor', '--office-smoke'], ['doctor', '--range-smoke'], ['doctor', '--office-mode', 'kit'],
    ['doctor', '--office-epoch', '2'], ['setup', '--profile', 'dev', '--proxy', 'file:///secret'],
  ]) {
    const c = context();
    assert.equal(await runCli(args, c.dependencies), 2, args.join(' '));
    assert.deepEqual(c.calls, [], args.join(' '));
  }
});

test('setup without explicit runtime choices only inspects candidates', async () => {
  const c = context();
  assert.equal(await runCli(['setup', '--profile', 'dev', '--yes'], c.dependencies), 2);
  assert.deepEqual(c.calls.map(call => Array.isArray(call) ? call[0] : call), ['create', 'inspect', 'close']);
  assert.match(c.errors.join(''), /not selected automatically/);
});

test('download consent only creates a plan until yes is supplied and hides local paths', async () => {
  const c = context();
  assert.equal(await runCli(['setup', '--profile', 'dev', '--download-python', '--download-uv'], c.dependencies), 0);
  assert.deepEqual(c.calls[1], ['plan', { python: { kind: 'managed' }, uv: { kind: 'managed' } }]);
  assert.deepEqual(c.calls.map(call => Array.isArray(call) ? call[0] : call), ['create', 'plan', 'close']);
  assert.doesNotMatch(c.outputs.join(''), /C:\/private\/home/);
  assert.match(c.outputs.join(''), /not-started/);
});

test('yes starts exactly the reviewed plan with the selected runtime paths', async () => {
  const c = context();
  assert.equal(await runCli(['setup', '--profile', 'dev', '--python', 'base/python', '--uv', 'tools/uv', '--yes', '--offline'], c.dependencies), 0);
  assert.deepEqual(c.calls[1], ['plan', { python: { kind: 'explicit', path: 'base/python' }, uv: { kind: 'explicit', path: 'tools/uv' } }]);
  assert.equal(c.calls[2][0], 'start');
  assert.equal(c.calls[2][1].planId, 'plan-1');
  assert.match(c.calls[2][1].requestId, /^[a-f0-9-]{36}$/);
  assert.equal(c.calls.at(-1), 'close');
});

test('doctor resolves the verified binding instead of accepting arbitrary Python', async () => {
  const c = context();
  assert.equal(await runCli(['doctor', '--profile', 'dev'], c.dependencies), 0);
  assert.deepEqual(c.calls.map(call => Array.isArray(call) ? call[0] : call), ['create', 'binding', 'doctor', 'close']);
  assert.deepEqual(c.calls[2][1], { binding: { pythonExecutable: 'private-venv/python' } });
});

test('doctor runs independently of an unavailable Python environment and returns nonzero', async () => {
  const c = context({ resolveBinding: async () => { throw new SetupError('SETUP_REQUIRED', 'Sensitive local path'); } });
  assert.equal(await runCli(['doctor', '--profile', 'dev'], c.dependencies), 1);
  const [, options] = c.calls.find(call => Array.isArray(call) && call[0] === 'doctor');
  assert.equal(options.binding, undefined);
  assert.equal(options.setupFailure.code, 'SETUP_REQUIRED');
  assert.match(options.setupFailure.message, /docio status --profile NAME/);
  assert.doesNotMatch(JSON.stringify(options), /Sensitive local path/);
  assert.equal(c.calls.at(-1), 'close');
});

test('SIGINT waits for cancellation before close and returns 130', async () => {
  const c = context();
  let cancelled = false;
  c.manager.start = async () => { setImmediate(() => process.emit('SIGINT')); return { id: 'job-1', phase: 'installing-dependencies' }; };
  c.manager.cancel = async () => { c.calls.push('cancel'); await new Promise(resolve => setTimeout(resolve, 20)); cancelled = true; c.calls.push('cancel-ended'); };
  c.manager.status = async () => ({ id: 'job-1', phase: cancelled ? 'cancelled' : 'cancelling' });
  assert.equal(await runCli(['setup', '--profile', 'dev', '--download-python', '--download-uv', '--yes'], c.dependencies), 130);
  assert.deepEqual(c.calls.slice(-3), ['cancel', 'cancel-ended', 'close']);
});

test('proxy credentials are not echoed when a backend fails', async () => {
  const c = context({ plan: async () => { throw new Error('https://secret:password@proxy.invalid/token?key=private'); } });
  assert.equal(await runCli(['setup', '--profile', 'dev', '--download-python', '--download-uv', '--proxy', 'https://secret:password@proxy.invalid'], c.dependencies), 1);
  assert.doesNotMatch(c.errors.join(''), /secret|password|token|private/);
  assert.equal(c.calls.at(-1), 'close');
});

test('legacy Python setup directs callers to the installed CLI', async () => {
  const source = await readFile(new URL('../scripts/setup.py', import.meta.url), 'utf8');
  assert.match(source, /docio setup --profile NAME/);
  assert.match(source, /return 2/);
  assert.doesNotMatch(source, /subprocess|uv["']?\s*,\s*["']sync|download_hf_model|from docling|shutil|UV_PROJECT_ENVIRONMENT|\.mkdir\(/);
});
