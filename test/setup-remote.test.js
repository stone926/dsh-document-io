import assert from 'node:assert/strict';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import test from 'node:test';
import { Context, Service } from '@deepseek-ai/cordis';
import { TypertRegistry } from '@deepseek-ai/dsh-typert-registry';
import { TypertGatewayService } from '@deepseek-ai/dsh-api-gateway';
import { build } from 'esbuild';
import { registerSetupRemote, resolveSetupHostOptions } from '../dist/setup-remote.js';
import { SetupError } from '../dist/setup-storage.js';

function managerFixture() {
  const calls = [];
  const manager = Object.fromEntries(['inspect', 'plan', 'start', 'status', 'cancel', 'verify'].map(method => [method, async (...args) => {
    calls.push({ method, args }); return method === 'status' ? null : { test: method };
  }]));
  return { manager, calls };
}
function harness(t, register = registerSetupRemote) {
  const ctx = new Context(); t.after(() => ctx.fiber.dispose());
  new TypertRegistry(ctx);
  const gateway = new TypertGatewayService(ctx, TypertGatewayService.Config({}));
  const fixture = managerFixture(); register(ctx, fixture.manager);
  const controller = new AbortController();
  const peer = { id: 'setup-owner', ctx, principal: { kind: 'owner' }, signal: controller.signal, interactions: 'none', dispose: async () => {} };
  return { ...fixture, ctx, gateway, peer, controller,
    rpc: (method, request = {}, args = {}) => gateway.invoke({ namespace: 'docioSetup', method, args: { request, ...args }, peer }) };
}

test('real gateway uses explicit metadata and owner calls reach only bounded manager operations', async t => {
  const h = harness(t);
  await h.rpc('inspect'); await h.rpc('plan', { selection: { python: { kind: 'candidate', id: 'python-1' }, uv: { kind: 'managed' } } });
  await h.rpc('start', { requestId: 'request-1', planId: 'plan-1' }); await h.rpc('status'); await h.rpc('cancel', { jobId: 'job-1' }); await h.rpc('verify');
  assert.deepEqual(h.calls.map(call => call.method), ['inspect', 'plan', 'start', 'status', 'cancel', 'verify']);
  assert.deepEqual(h.calls[1].args, [{ python: { kind: 'candidate', id: 'python-1' }, uv: { kind: 'managed' } }]);
  assert.deepEqual(h.calls[2].args, [{ requestId: 'request-1', planId: 'plan-1' }]);
  assert.equal(h.ctx.typert.local.get('docioSetup/start').parameters[0].wire, 'request');
});

test('remote boundary rejects profile spoofing, commands, URLs and malformed selections', async t => {
  const h = harness(t);
  for (const request of [null, [], { profile: 'other' }, { signal: {} }, { executable: 'python', argv: ['-c', 'evil'] }]) {
    await assert.rejects(h.rpc('inspect', request), { code: 'docio-setup/invalid-request' });
  }
  for (const python of [ { kind: 'candidate', id: 'python-1', argv: [] }, { kind: 'managed', url: 'https://invalid' },
    { kind: 'explicit', path: 'relative/python' }, { kind: 'explicit', path: 'https://invalid' }, { kind: 'explicit', path: join(tmpdir(), 'python\n') },
    { kind: 'candidate', id: '../python' }, { kind: 'candidate', id: 'python-1', executable: 'other' } ]) {
    await assert.rejects(h.rpc('plan', { selection: { python, uv: { kind: 'managed' } } }), { code: 'docio-setup/invalid-request' });
  }
  await assert.rejects(h.rpc('start', { requestId: 'request-1', planId: 'plan-1', profile: 'other' }), { code: 'docio-setup/invalid-request' });
  await assert.rejects(h.rpc('inspect', {}, { extra: true }), { code: 'gateway/arguments-invalid' });
  assert.equal(h.calls.length, 0);
});

test('non-owner remains rejected even if the Host gateway access policy grants the endpoint', async t => {
  const h = harness(t);
  const access = new Service(h.ctx, 'remoteAccess'); access.decide = () => ({ kind: 'allow' });
  const peer = { ...h.peer, principal: { kind: 'test-guest' } };
  await assert.rejects(h.gateway.invoke({ namespace: 'docioSetup', method: 'inspect', args: { request: {} }, peer }), { code: 'docio-setup/owner-required' });
  assert.equal(h.calls.length, 0);
});

test('an invocation abort is not forwarded as the persistent job cancellation signal', async t => {
  const h = harness(t); let release;
  h.manager.start = async (...args) => { h.calls.push({ method: 'start', args }); await new Promise(resolve => { release = resolve; }); return { id: 'job-1' }; };
  const result = h.rpc('start', { requestId: 'request-1', planId: 'plan-1' });
  await new Promise(resolve => setImmediate(resolve));
  h.controller.abort(); release();
  await result;
  assert.equal(h.calls[0].args.length, 1); assert.equal(h.calls.some(call => call.method === 'cancel'), false);
});

test('known setup failures retain their code, safe message and retry decision across the Remote boundary', async t => {
  const h = harness(t);
  h.manager.plan = async () => { throw new SetupError('SETUP_SELECTION_STALE', 'Inspect and select the runtime again.', true); };
  await assert.rejects(h.rpc('plan', { selection: { python: { kind: 'managed' }, uv: { kind: 'managed' } } }), {
    code: 'SETUP_SELECTION_STALE', message: 'Inspect and select the runtime again.', isDSHRemoteError: true,
    details: { retryable: true },
  });
});

test('production identifier minification preserves every remote wire field on the real gateway', async t => {
  const directory = await mkdtemp(fileURLToPath(new URL('../.setup-remote-test-', import.meta.url)));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const output = join(directory, 'remote.mjs');
  await build({ entryPoints: [fileURLToPath(new URL('../src/setup-remote.ts', import.meta.url))],
    outfile: output, bundle: true, minify: true, platform: 'node', format: 'esm', packages: 'external', write: true });
  const minified = await import(pathToFileURL(output).href);
  const h = harness(t, minified.registerSetupRemote);
  await h.rpc('start', { requestId: 'request-minified', planId: 'plan-minified' });
  assert.deepEqual(h.calls[0].args, [{ requestId: 'request-minified', planId: 'plan-minified' }]);
  h.manager.plan = async () => { throw new SetupError('SETUP_SELECTION_STALE', 'Inspect and select the runtime again.', true); };
  await assert.rejects(h.rpc('plan', { selection: { python: { kind: 'managed' }, uv: { kind: 'managed' } } }), { code: 'SETUP_SELECTION_STALE', isDSHRemoteError: true, details: { retryable: true } });
});

test('Host identity comes from boot resolution and never infers Desktop from the profile label', async t => {
  const ctx = new Context(); t.after(() => ctx.fiber.dispose());
  const home = join(tmpdir(), 'docio-host'); ctx.provide('dshHomePath', () => home);
  const packages = new Service(ctx, 'pluginPackages');
  packages.resolution = { profilesDir: join(home, 'profiles'), profileDir: join(home, 'profiles', 'desktop') };
  assert.deepEqual(resolveSetupHostOptions(ctx), { home, profile: 'desktop', deployment: 'unknown' });
  packages.resolution = { profilesDir: join(home, 'profiles'), profileDir: join(home, 'elsewhere', 'desktop') };
  assert.equal(resolveSetupHostOptions(ctx).profile, undefined);
  packages.resolution = undefined; assert.equal(resolveSetupHostOptions(ctx).profile, undefined);
  const empty = new Context(); t.after(() => empty.fiber.dispose()); assert.deepEqual(resolveSetupHostOptions(empty), { deployment: 'unknown' });
});
