import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import test from 'node:test';
import vm from 'node:vm';

const source = await readFile(new URL('../src/client.js', import.meta.url), 'utf8');
function load(react = {}) {
  let registration;
  vm.runInNewContext(source, { window: { __ModuleLoader__: { load: value => { registration = value; } } },
    AbortController, setTimeout, clearTimeout, crypto,
    document: { createElement: () => ({ dataset: {}, remove() {} }), head: { appendChild() {} } } });
  assert.equal(registration.id, 'dsh-document-io');
  return registration.factory(() => react);
}
const tick = () => new Promise(resolve => setImmediate(resolve));

test('setup client uses named request objects on the actual DSH RPC carrier', async () => {
  const calls = [];
  const rpc = load().createRpc({ rpc: { call: async (...args) => { calls.push(args); return { ok: true, value: { phase: 'planned' } }; } } });
  const signal = new AbortController().signal;
  await rpc('start', { requestId: 'request-1', planId: 'plan-1' }, signal);
  assert.equal(calls[0][0], '/api'); assert.equal(calls[0][1], 'docioSetup/start');
  assert.equal(JSON.stringify(calls[0][2]), JSON.stringify({ args: { request: { requestId: 'request-1', planId: 'plan-1' } } }));
  assert.equal(calls[0][3], signal);
  const rejected = load().createRpc({ rpc: { call: async () => ({ ok: false, error: { code: 'docio-setup/owner-required', message: 'Owner required' } }) } });
  await assert.rejects(rejected('inspect'), { code: 'docio-setup/owner-required' });
});

test('closing an observer aborts observation without sending cancel or ending the Host job', async () => {
  const api = load(), calls = [], pending = [];
  const dispose = api.observeJob({ jobId: 'job-1', rpc: async (method, request, signal) => {
    calls.push({ method, request, signal }); return { id: 'job-1', phase: 'installing-dependencies' };
  }, onJob() {}, onError() { assert.fail('Unexpected observation error'); }, schedule: action => { pending.push(action); return pending.length; }, unschedule() {} });
  await tick(); assert.equal(pending.length, 1); dispose();
  await pending[0](); assert.equal(calls.length, 1); assert.equal(calls[0].method, 'status'); assert.equal(calls[0].signal.aborted, true);
});

test('observation stops on terminal status and after three consecutive errors', async () => {
  const api = load(), pending = []; let reads = 0, errors = 0;
  api.observeJob({ rpc: async () => { reads += 1; throw new Error('offline'); }, onJob() {}, onError() { errors += 1; },
    schedule: action => { pending.push(action); return pending.length; }, unschedule() {} });
  await tick(); await pending.shift()(); await pending.shift()();
  assert.equal(reads, 3); assert.equal(errors, 1); assert.equal(pending.length, 0);
  api.observeJob({ rpc: async () => ({ phase: 'interrupted' }), onJob() {}, onError() { assert.fail(); }, schedule() { assert.fail('Terminal jobs must not keep polling'); } });
  await tick();
});

test('long-lived observation has a fixed poll budget and can be explicitly resumed', async () => {
  const api = load(), pending = []; let reads = 0, errors = 0;
  const options = { rpc: async () => { reads += 1; return { id: 'job-1', phase: 'installing-dependencies' }; },
    onJob() {}, onError() { errors += 1; }, maxPolls: 2,
    schedule: action => { pending.push(action); return pending.length; }, unschedule() {} };
  api.observeJob(options); await tick(); await pending.shift()();
  assert.equal(reads, 2); assert.equal(errors, 1); assert.equal(pending.length, 0);
  const stop = api.observeJob(options); await tick(); assert.equal(reads, 3); stop();
});

test('setup slots use real keyed owner contracts and remain reachable after activation dismissal', () => {
  const slots = new Map(), navigation = [];
  const react = { createElement: (tag, props, ...children) => ({ tag, props, children }), useEffect() {}, useRef: value => ({ current: value }), useState: value => [value, () => {}] };
  load(react).apply({ effect: action => action(), connection: { rpc: {} }, pluginNavigation: { openBundle: name => navigation.push(name) },
    slots: { inject: (_, action) => action(), register: (options, component) => { slots.set(options.name, { options, component }); return () => {}; } } });
  for (const slot of ['plugins.bundle.config', 'plugins.bundle.activation']) assert.equal(slots.get(slot).options.key, 'dsh-document-io');
  const panel = slots.get('plugins.bundle.config');
  assert.equal(panel.component(panel.options.inject()).props['data-docio'], 'setup');
  const actions = slots.get('plugins.detail.actions');
  assert.equal(actions.component({ ...actions.options.inject(), subject: { kind: 'bundle', pkg: { name: 'other' } } }), null);
  actions.component({ ...actions.options.inject(), subject: { kind: 'bundle', pkg: { name: 'dsh-document-io' } } }).props.onClick();
  assert.deepEqual(navigation, ['dsh-document-io']);
});

test('source drafts contain only constrained selection fields and preparation starts by explicit action', () => {
  const api = load({ createElement: (tag, props, ...children) => ({ tag, props, children }) });
  assert.equal(JSON.stringify(api.selectionFromDraft('explicit', '', ' C:/Python/python.exe ')), JSON.stringify({ kind: 'explicit', path: 'C:/Python/python.exe' }));
  const plan = { id: 'plan-1', profile: 'test', actions: [{ kind: 'create-environment', description: '创建环境' }], writes: ['C:/private'], sources: { pythonPackages: 'wheel-source', tools: 'tool-source' }, downloadBytes: null };
  let starts = 0;
  const view = api.Plan({ plan, onStart: () => { starts += 1; } });
  assert.equal(starts, 0);
  assert.match(JSON.stringify(view), /wheel-source.*tool-source/);
  const start = view.children.find(child => child?.props?.['data-docio'] === 'start'); start.props.onClick(); assert.equal(starts, 1);
});
