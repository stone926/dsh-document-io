import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { runInNewContext } from 'node:vm';
import { Context, Service } from '@deepseek-ai/cordis';
import { Loader } from '@deepseek-ai/cordis-plugin-loader';
import { SettingsForms } from '@deepseek-ai/dsh-settings';
import { volatileEntries } from '@deepseek-ai/cosmokit';
import { Config, DocumentSchema } from '../dist/index.js';
import { DEFAULT_CONFIG } from '../dist/config.js';
import { currentConfig } from '../dist/host/live-config.js';
import { AdapterRuntime } from '../dist/host/adapter-runtime.js';
import { fields, groups } from '../dist/client/settings/catalog.js';
import { changes, check, defaultUnit, present, readSnapshot, resetAll, visibleGroups } from '../dist/client/settings/model.js';

const keys = fields.map(field => field.key);
const label = 'document-io';
const parse = descriptor => readSnapshot({ ...descriptor, status: 'ready', writable: true }, descriptor.schema);
const initial = () => parse({ value: DocumentSchema({}), revision: 0, schema: Config.toJSON() });

test('the built Web client registers the configuration row declared in the bundle', async () => {
  const pkg = JSON.parse(await readFile(new URL('../package.json', import.meta.url)));
  const patch = await readFile(new URL('../cordis.patch.yml', import.meta.url), 'utf8');
  const script = await readFile(new URL('../dist/client.js', import.meta.url), 'utf8');
  let entry;
  let page;
  let action;
  assert.match(patch, /id: document-io\s+name: dsh-document-io/u);
  const ctx = {
    slots: {
      inject(name, activate) { if (name.startsWith('plugins.')) activate(); },
      register(options, component) {
        if (options.name === 'plugins.detail.actions') action = component;
        else { entry = options; page = component; }
        return () => {};
      },
    },
    locale: { resolveText: text => text.zh },
  };
  const react = {
    createElement: (type, props, ...children) => ({ type, props, children }),
    useState: initial => [initial, () => {}],
  };
  runInNewContext(script, { window: { __ModuleLoader__: { load({ id, factory }) {
    assert.equal(id, pkg.name);
    factory(name => { assert.equal(name, 'react'); return react; }).apply(ctx);
  } } } });
  assert.equal(entry.name, 'plugins.row.config');
  assert.equal(entry.key, pkg.name + '#' + label);
  const bundle = { name: pkg.name, installed: true, enabled: true, rows: [{ rowId: label, enabled: true }] };
  const header = (overrides, kind = 'bundle') => action({ subject: { kind, pkg: { ...bundle, ...overrides } } });
  assert.equal(header({ name: 'other' }), null);
  assert.equal(header({ enabled: false }), null);
  assert.equal(header({ rows: [] }), null);
  assert.equal(header({}, 'row'), null);
  assert.equal(header({}).children.find(child => child.type === 'button').children[0], '配置');
  assert.match(page({ view: 'summary' }), /文档/);
  const form = { state: { value: DocumentSchema({}), revision: 7, writable: false, status: 'ready' } };
  const namespaces = [{ ns: label, schema: Config.toJSON() }];
  ctx.configForms = { describe: () => ({ getSnapshot: () => ({ view: { namespaces } }) }) };
  const { props } = page({ view: 'page', form });
  assert.equal(props.form, form);
  assert.equal(props.current.revision, 7);
  assert.equal(props.current.settings.size, keys.length);
  assert.equal(props.lang, 'zh');
  ctx.locale.resolveText = text => text.en;
  assert.equal(page({ view: 'page', form }).props.lang, 'en');
  assert.equal(page({ view: 'page' }).props.role, 'status');
});

test('dialog sticky navigation starts at its resting offset and notices do not push it', async () => {
  const styles = await readFile(new URL('../src/client/settings/styles.ts', import.meta.url), 'utf8');
  const action = await readFile(new URL('../src/client/settings/action.tsx', import.meta.url), 'utf8');
  const page = await readFile(new URL('../src/client/settings/page.tsx', import.meta.url), 'utf8');
  const toolbar = styles.match(/\.docio-settings \.dio-toolbar \{([^}]*)\}/u)?.[1];
  const padding = toolbar?.match(/padding: (\d+)px 0 (\d+)px/u);
  const searchHeight = styles.match(/\.docio-settings \.dio-search \{[^}]*height: (\d+)px/u)?.[1];
  const layoutGap = styles.match(/\.docio-settings \.dio-layout \{[^}]*margin-top: (\d+)px/u)?.[1];
  const navTop = action.match(/\.docio-dialog \.docio-settings nav \{ top: (\d+)px \}/u)?.[1];
  assert.ok(padding && searchHeight && layoutGap && navTop, 'the dialog sticky-nav offset is declared');
  assert.equal(Number(navTop), Number(padding[1]) + Number(searchHeight) + Number(padding[2]) + Number(layoutGap),
    'the sticky inset equals the toolbar height plus the layout gap');
  assert.match(action, /\.docio-dialog \.dio-body \.dio-toolbar \{ margin-top: 0 \}/u);
  const layoutAt = page.indexOf('<div className="dio-layout">');
  const contentAt = page.indexOf('<div className="dio-content">');
  const noticesAt = page.indexOf('dio-notice');
  assert.ok(contentAt > layoutAt && noticesAt > contentAt, 'alerts render in the content column below the sticky nav');
});

test('every schema leaf is live, labeled and grouped exactly once, with a short general page', () => {
  const flatten = (obj, prefix = '') => Object.entries(obj).flatMap(([key, value]) =>
    typeof value === 'object' ? flatten(value, prefix + key + '.') : [prefix + key]);
  const expected = flatten(DEFAULT_CONFIG).sort();
  assert.deepEqual([...keys].sort(), expected);
  assert.deepEqual(volatileEntries(Config({})).map(ref => ref.path.join('.')).sort(), expected);
  assert.deepEqual(currentConfig(Config({})), DEFAULT_CONFIG);
  const source = initial();
  assert.equal(source.settings.size, expected.length);
  assert.equal(groups.length, new Set(groups.map(g => g.id)).size);
  assert.ok(groups[0].sections.flatMap(s => s.fields).length <= 8);
  for (const field of source.settings.values()) {
    assert.ok(field.label.zh && field.label.en && field.help && field.english);
    assert.equal(field.defaultValue, field.value);
    assert.equal(field.base, field.value);
    const unit = defaultUnit(field);
    const edit = { text: present(field.value, unit), factor: unit.factor };
    assert.equal(check(field, edit, 'zh').value, field.value);
    assert.equal(changes({ source, edits: new Map([[field.key, edit]]) }, 'zh').dirty.size, 0);
  }
  const state = { status: 'ready', revision: 1, value: { ...DEFAULT_CONFIG, readLimit: 'bad' } };
  assert.equal(readSnapshot(state, Config.toJSON()), undefined);
});

test('schema bounds, units, safe integer precision, zero values, filtering, and explicit overrides', () => {
  const source = initial();
  const input = (key, text, factor = 1) => check(source.settings.get(key), { text, factor }, 'zh');
  for (const field of source.settings.values()) {
    if (typeof field.value !== 'number') continue;
    for (const unit of field.units) {
      for (const value of [field.min, field.max, field.value]) {
        assert.equal(input(field.key, present(value, unit), unit.factor).value, value, field.key);
      }
    }
    for (const invalid of [field.min - 1, field.max + 1, '1.1', 'NaN', '1e3', '', '  ']) {
      assert.ok(input(field.key, String(invalid)).error, field.key);
    }
  }
  assert.equal(input('documentReadBytes', '1.5', 1024).value, 1536);
  assert.equal(input('workerIdleMs', '0.001', 1000).value, 1);
  assert.ok(input('workerIdleMs', '0.0001', 1000).error);
  assert.ok(input('recoveryMode', 'bad').error);
  const find = query => visibleGroups(source, 'common', query, new Set())
    .flatMap(g => g.sections.flatMap(s => s.fields.map(f => f.key)));
  assert.deepEqual(find('readMaxLineLength'), ['readMaxLineLength']);
  assert.ok(find('超时').includes('totalTimeoutMs'));
  assert.deepEqual(find('默认渲染分辨率'), ['renderDpi']);
  assert.deepEqual(find('noSuchSetting'), []);
  const edits = new Map([['readLimit', { text: '0', factor: 1 }], ['maxNestingDepth', { text: '512', factor: 1 }]]);
  const { errors, operations, dirty } = changes({ source, edits }, 'en');
  assert.equal(errors.size, 1);
  assert.equal(dirty.size, 2);
  assert.deepEqual(operations, [{ op: 'set', path: ['maxNestingDepth'], value: 512 }]);
  assert.equal(visibleGroups(source, 'modified', '', dirty).length, 2);
});

test('real SettingsForms and Loader update and reset every field with revision checks and preserve unrelated keys', async t => {
  const ctx = new Context();
  const home = await mkdtemp(join(tmpdir(), 'docio-form-'));
  t.after(async () => { await ctx.fiber.dispose(); await rm(home, { recursive: true, force: true }); });
  const loader = new Loader(ctx);
  await ctx.fiber.await();
  const notifications = [];
  let live;
  loader.builtins.docio = { name: label, Config, apply(scope, refs) {
    live = refs;
    scope.on('loader/volatile-update', paths => notifications.push(paths));
  } };
  const untouched = { custom: { opaque: 5 } };
  await loader.create({ name: 'cordis:docio', id: label, config: { ...untouched, renderDpi: DEFAULT_CONFIG.renderDpi } });
  await loader.await();
  const entry = loader.resolve(label);
  const editor = new Service(ctx, 'configEditor');
  editor.entries = () => [entry];
  editor.configuration = () => [{ entry, override: entry.options.config, inherited: {} }];
  editor.edit = async (target, update) => {
    const config = await update(target.options.config, {});
    target.fiber.resolveConfig(config);
    await loader.update(target.id, { config });
    await loader.await();
  };
  new Service(ctx, 'profileContext').home = home;
  const settings = new SettingsForms(ctx);
  await ctx.fiber.await();
  const read = () => parse(JSON.parse(JSON.stringify(settings.describe({ redactSecrets: true })[0])));
  const original = read();
  assert.equal(original.settings.size, keys.length);
  assert.ok(original.settings.get('renderDpi').overridden, 'presence, not value, identifies an override');
  assert.equal(changes(resetAll(original), 'zh').operations.length, 1);
  const edits = new Map();
  for (const [key, field] of original.settings) {
    const value = typeof field.value === 'number' ? field.value + 1
      : key === 'recoveryMode' ? 'heuristic' : false;
    edits.set(key, { text: String(value), factor: 1 });
  }
  const { operations, errors } = changes({ source: original, edits }, 'zh');
  assert.equal(errors.size, 0);
  assert.equal(operations.length, keys.length);
  const originalRefs = live;
  await settings.mutate(label, operations, original.revision);
  assert.equal(live, originalRefs);
  assert.equal(notifications.length, 1);
  assert.equal(notifications[0].length, keys.length);
  const saved = read();
  assert.equal(saved.revision, original.revision + 1);
  for (const [key, field] of saved.settings) {
    assert.equal(field.overridden, true);
    assert.equal(String(field.value), edits.get(key).text);
  }
  assert.equal(currentConfig(live).readMaxLineLength, DEFAULT_CONFIG.readMaxLineLength + 1);
  await assert.rejects(settings.mutate(label, operations, original.revision), { code: 'SETTINGS_CONFLICT' });
  await assert.rejects(settings.mutate(label, [{ op: 'set', path: ['pdfMaxWorkers'], value: -1 }], saved.revision));
  assert.equal(read().revision, saved.revision);
  await settings.mutate(label, changes(resetAll(saved), 'en').operations, saved.revision);
  assert.deepEqual(currentConfig(live), DEFAULT_CONFIG);
  assert.deepEqual(entry.options.config.custom, untouched.custom);
  assert.equal(changes(resetAll(read()), 'zh').dirty.size, 0);
});

test('active calls drain on their original service and subsequent calls see the entire new generation', async () => {
  const closed = [];
  const service = id => ({ id, async close() { closed.push(id); } });
  const runtime = new AdapterRuntime(service(1), { readLimit: 10 }, assert.fail);
  const gate = Promise.withResolvers();
  const execute = runtime.bind(async (state, paused) => {
    if (paused) await gate.promise;
    return [state.service.id, state.caps.readLimit];
  });
  const pending = execute(true);
  runtime.replace(service(2), { readLimit: 20 });
  assert.deepEqual(await execute(false), [2, 20]);
  assert.deepEqual(closed, []);
  gate.resolve();
  assert.deepEqual(await pending, [1, 10]);
  await runtime.close();
  assert.deepEqual(closed, [1, 2]);
});
