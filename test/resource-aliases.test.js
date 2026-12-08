import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { ResourceRegistry, hash, jsonBytes, parseResourceUri } from '../dist/resource-registry.js';
import { spawn } from 'node:child_process';

async function setup(t) {
  const workspace = await mkdtemp(join(tmpdir(), 'docio-aliases-'));
  t.after(() => rm(workspace, { recursive: true, force: true }));
  const registry = new ResourceRegistry(workspace);
  const register = async (format, path, identity = path, revision = '1', selection = null, owner = registry) => {
    const bytes = Buffer.from(revision);
    const source = { sourcePath: path, sourceIdentity: identity, sourceHash: hash(bytes), world: 'test', scope: 'session' };
    const recipe = { version: 'test', selection, intent: 'text' };
    const state = await owner.findOrCreate(hash(jsonBytes({ source, recipe })), source, format, recipe, bytes);
    return owner.assignAlias(state, async () => {});
  };
  return { workspace, registry, register };
}

test('existing registrations leave deferred snapshot bytes unopened', async t => {
  const { registry } = await setup(t), bytes = Buffer.from('frozen source');
  const source = { sourcePath: 'lazy.docx', sourceIdentity: 'lazy', sourceHash: hash(bytes), world: 'test', scope: 'session' };
  const recipe = { version: 'test', intent: 'text' }, key = hash(jsonBytes({ source, recipe }));
  let opened = 0;
  const first = await registry.findOrCreate(key, source, 'docx', recipe, async () => { opened++; return bytes; });
  const again = await registry.findOrCreate(key, source, 'docx', recipe, async () => assert.fail('Warm registry must not load a duplicate snapshot buffer'));
  assert.equal(again.mount, first.mount); assert.equal(opened, 1);
  assert.deepEqual(await registry.bytes(again, 'source.bin'), bytes);
});

test('all seven formats use visible filename aliases and escape delimiters exactly once', async t => {
  const { registry, register } = await setup(t);
  for (const format of ['pdf', 'ppt', 'pptx', 'xls', 'xlsx', 'doc', 'docx']) {
    const name = `报告 #1%?.${format}`;
    const state = await register(format, `folder/${name}`);
    const uri = registry.uri(state.mount, 'reading.txt');
    assert.equal(uri, `docio://报告%20%231%25%3F.${format}/reading.txt`);
    assert.equal(parseResourceUri(uri).mount, name);
    assert.equal((await registry.load(name)).mount, state.mount);
  }
});

test('colliding filenames use directory names and ordinals, with durable source isolation', async t => {
  const { registry, workspace, register } = await setup(t);
  const states = [];
  for (let index = 0; index < 5; index++) states.push(await register('pdf', 'folder/report.pdf', `provider-${index}`));
  assert.deepEqual(states.map(state => state.alias), ['report.pdf', 'folder — report.pdf', 'report.pdf (2)', 'report.pdf (3)', 'report.pdf (4)']);
  const restarted = new ResourceRegistry(workspace);
  for (const [index, state] of states.entries()) {
    const loaded = await restarted.load(parseResourceUri(registry.uri(state.mount, 'reading.txt')).mount);
    assert.equal(loaded.source.sourceIdentity, `provider-${index}`);
    assert.equal((await register('pdf', 'folder/report.pdf', `provider-${index}`, '1', null, restarted)).alias, state.alias);
  }
});

test('workbook registrations use a filename alias and isolate source revisions across concurrent registries', async t => {
  const { registry, workspace, register } = await setup(t);
  const other = new ResourceRegistry(workspace);
  const registrations = await Promise.all(Array.from({ length: 8 }, (_, index) =>
    register('xlsx', 'book.xlsx', 'book', '1', null, index % 2 ? other : registry)));
  const first = registrations[0];
  assert.ok(registrations.every(state => state.alias === first.alias && state.mount === first.mount));
  assert.equal(first.alias, 'book.xlsx');
  assert.equal(await registry.version(first.alias), 1);
  const revised = await register('xlsx', 'book.xlsx', 'book', '2');
  assert.equal(first.alias, revised.alias);
  assert.notEqual(first.mount, revised.mount);
  assert.equal(await other.version(revised.alias), 2);
  assert.equal((await registry.load(first.mount)).source.sourceHash, hash(Buffer.from('1')));
  assert.equal((await registry.load(revised.alias)).source.sourceHash, hash(Buffer.from('2')));
});

test('Word filename aliases still follow the current revision after ordinal collision resolution', async t => {
  const { registry, register } = await setup(t);
  await register('docx', 'folder/report.docx', 'other-1');
  await register('docx', 'folder/report.docx', 'other-2');
  const first = await register('docx', 'folder/report.docx', 'word');
  const second = await register('docx', 'folder/report.docx', 'word', '2');
  assert.equal(first.alias, 'report.docx (2)');
  assert.equal(first.alias, second.alias);
  assert.equal((await registry.load(first.alias)).source.sourceHash, hash(Buffer.from('2')));
});

test('an alias records byte changes across recipe rebindings and consumes each notice once', async t => {
  const { workspace, registry, register } = await setup(t);
  const first = await register('docx', 'report.docx', 'report');
  const { alias } = first;
  const initialHash = first.source.sourceHash;
  assert.equal(await registry.hasReadChange(alias, initialHash), false);
  assert.equal(await registry.hasSourceChanged(alias), false);
  const sameBytes = await register('docx', 'report.docx', 'report', '1', { view: 'outline' });
  assert.notEqual(sameBytes.mount, first.mount);
  assert.equal(await new ResourceRegistry(workspace).hasSourceChanged(alias), false);
  assert.equal(await registry.hasReadChange(alias, initialHash), false);

  const changed = await register('docx', 'report.docx', 'report', '2');
  const changedHash = changed.source.sourceHash;
  assert.equal(changed.alias, alias);
  assert.equal(await registry.hasSourceChanged(alias), true);
  assert.equal(await registry.hasReadChange(alias, changedHash), true);
  assert.equal(await registry.readChangeNotice(alias, changedHash), 'history-help');
  assert.equal(await registry.consumeReadChange(alias, initialHash), false);
  const controller = new AbortController();
  controller.abort();
  await assert.rejects(registry.consumeReadChange(alias, changedHash, controller.signal), { code: 'FS_ABORTED' });

  const restarted = new ResourceRegistry(workspace);
  const rebound = await register('docx', 'report.docx', 'report', '2', { view: 'outline' }, restarted);
  assert.notEqual(rebound.mount, changed.mount);
  assert.equal(await restarted.hasReadChange(alias, changedHash), true);
  const version = await registry.version(alias);
  assert.equal(await restarted.consumeReadChange(alias, changedHash, undefined, version, undefined, 'change'), false);
  const consumed = await Promise.all([
    registry.consumeReadChange(alias, changedHash, undefined, version, undefined, 'history-help'),
    restarted.consumeReadChange(alias, changedHash, undefined, version, undefined, 'history-help'),
  ]);
  assert.deepEqual(consumed.sort(), [false, true]);
  assert.equal(await new ResourceRegistry(workspace).hasReadChange(alias, changedHash), false);

  await register('docx', 'report.docx', 'report', '1');
  assert.equal(await restarted.hasSourceChanged(alias), true);
  assert.equal(await restarted.readChangeNotice(alias, initialHash), 'change');
  assert.equal(await restarted.consumeReadChange(alias, changedHash), false);
  assert.equal(await restarted.consumeReadChange(alias, initialHash, undefined, 1), false);
  assert.equal(await restarted.consumeReadChange(alias, initialHash, undefined, await restarted.version(alias)), true);
});

test('source change inference checks existing numeric versions and survives a byte reversion', async t => {
  const { registry, workspace, register } = await setup(t);
  const first = await register('docx', 'report.docx');
  await register('docx', 'report.docx', 'report.docx', '1', { view: 'outline' });
  const key = hash(first.alias);
  const head = join(registry.root, `alias-${key}.json`);
  const clearFlags = async () => {
    const record = JSON.parse(await readFile(head, 'utf8'));
    delete record.sourceEverChanged;
    delete record.historyHelpShown;
    await writeFile(head, jsonBytes(record));
  };
  await clearFlags();
  assert.equal(await new ResourceRegistry(workspace).hasSourceChanged(first.alias), false);
  assert.equal(JSON.parse(await readFile(head, 'utf8')).sourceEverChanged, false);

  await register('docx', 'report.docx', 'report.docx', '2');
  await register('docx', 'report.docx');
  await registry.consumeReadChange(first.alias, first.source.sourceHash);
  await clearFlags();
  for (const version of [1, 2, 3, 4]) {
    const filename = join(registry.root, `version-${key}-${version}.json`);
    const record = JSON.parse(await readFile(filename, 'utf8'));
    delete record.sourceHash;
    await writeFile(filename, jsonBytes(record));
  }
  assert.equal(await new ResourceRegistry(workspace).hasSourceChanged(first.alias), true);
  assert.equal(JSON.parse(await readFile(head, 'utf8')).sourceEverChanged, true);
});

test('an existing alias record uses its registered source bytes as the change baseline', async t => {
  const { registry, workspace, register } = await setup(t);
  const first = await register('pdf', 'report.pdf', 'report');
  const filename = join(registry.root, `alias-${hash(first.alias)}.json`);
  const record = JSON.parse(await readFile(filename, 'utf8'));
  delete record.sourceHash;
  delete record.version;
  await writeFile(filename, jsonBytes(record));
  await rm(join(registry.root, `version-${hash(first.alias)}-1.json`));

  const restarted = new ResourceRegistry(workspace);
  assert.equal(await restarted.hasReadChange(first.alias, first.source.sourceHash), false);
  assert.deepEqual(await restarted.resolveVersion(first.alias, 1), { mount: first.mount, version: 1 });
  const revised = await register('pdf', 'report.pdf', 'report', '2', null, restarted);
  assert.equal(revised.alias, first.alias);
  assert.equal(await restarted.version(first.alias), 2);
  assert.deepEqual(await restarted.resolveVersion(first.alias, 1), { mount: first.mount, version: 1 });
  assert.equal(await restarted.consumeReadChange(first.alias, revised.source.sourceHash), true);
});

test('a failed final verification leaves the change notice available for a successful read', async t => {
  const { registry, workspace, register } = await setup(t);
  await register('docx', 'report.docx', 'report');
  const changed = await register('docx', 'report.docx', 'report', '2');
  const { alias, source: { sourceHash } } = changed;
  const version = await registry.version(alias);
  const failure = new Error('Source changed before delivery');
  await assert.rejects(registry.consumeReadChange(alias, sourceHash, undefined, version, async () => {
    throw failure;
  }), error => error === failure);

  const restarted = new ResourceRegistry(workspace);
  assert.equal(await restarted.hasReadChange(alias, sourceHash, undefined, version), true);
  assert.equal(await restarted.readChangeNotice(alias, sourceHash, undefined, version), 'history-help');
  let verified = false;
  assert.equal(await restarted.consumeReadChange(alias, sourceHash, undefined, version, async () => { verified = true; }), true);
  assert.equal(verified, true);
  assert.equal(await registry.consumeReadChange(alias, sourceHash, undefined, version), false);
});

test('alias versions archive recipe changes and can share a private mount after a reversion', async t => {
  const { registry, workspace, register } = await setup(t);
  const first = await register('docx', 'report.docx', 'report');
  const other = new ResourceRegistry(workspace);
  const second = await register('docx', 'report.docx', 'report', '1', { view: 'outline' }, other);
  const third = await register('docx', 'report.docx', 'report', '2');
  const fourth = await register('docx', 'report.docx', 'report', '1', null, other);
  assert.equal(first.mount, fourth.mount);
  assert.notEqual(first.mount, second.mount);
  assert.notEqual(second.mount, third.mount);

  const restarted = new ResourceRegistry(workspace);
  assert.deepEqual(await restarted.resolveVersion(first.alias), { mount: first.mount, version: 4 });
  const page2 = await restarted.listVersions(first.alias, 2, 2);
  assert.equal(page2.total, 4);
  assert.equal(page2.currentVersion, 4);
  assert.deepEqual(page2.versions.map(({ mount, version, current }) => ({ mount, version, current })), [
    { mount: second.mount, version: 2, current: false },
    { mount: third.mount, version: 3, current: false },
  ]);
  const page4 = await restarted.listVersions(first.alias, 4, 2);
  assert.equal(page4.total, 4);
  assert.equal(page4.currentVersion, 4);
  assert.deepEqual(page4.versions.map(({ mount, version, current }) => ({ mount, version, current })), [
    { mount: fourth.mount, version: 4, current: true },
  ]);
  assert.deepEqual(await restarted.listVersions(first.alias, 5, 2), { total: 4, currentVersion: 4, versions: [] });
  await assert.rejects(restarted.listVersions(first.alias, 0, 2), { code: 'DOCUMENT_INVALID_ARGUMENT' });
  for (const [index, state] of [first, second, third, fourth].entries()) {
    const version = index + 1;
    const binding = await restarted.resolveVersion(first.alias, version);
    assert.deepEqual(binding, { mount: state.mount, version });
    assert.equal((await restarted.load(binding.mount)).key, state.key);
  }
  const republished = await restarted.assignAliasVersion(fourth, async () => {});
  assert.equal(republished.version, 4);
  await assert.rejects(restarted.resolveVersion(first.alias, 5), { code: 'DOCUMENT_RESOURCE_NOT_FOUND', reason: 'alias-version-not-registered' });
  await assert.rejects(restarted.resolveVersion(first.alias, 0), { code: 'DOCUMENT_INVALID_URI' });
});

test('a failed publication leaves a prepared version invisible and a retry reuses its number', async t => {
  const { registry, workspace, register } = await setup(t);
  const first = await register('docx', 'report.docx', 'report');
  const bytes = Buffer.from('failed candidate');
  const source = { ...first.source, sourceHash: hash(bytes) };
  const candidate = await registry.findOrCreate(hash(jsonBytes({ source, recipe: first.recipe })), source, first.format, first.recipe, bytes);
  let validations = 0;
  await assert.rejects(registry.assignAliasVersion(candidate, async () => {
    if (++validations === 2) throw Error('Source replaced before publication');
  }), /Source replaced before publication/);

  const restarted = new ResourceRegistry(workspace);
  assert.equal(await restarted.version(first.alias), 1);
  assert.deepEqual(await restarted.listVersions(first.alias, 2, 1), { total: 1, currentVersion: 1, versions: [] });
  await assert.rejects(restarted.resolveVersion(first.alias, 2), { code: 'DOCUMENT_RESOURCE_NOT_FOUND', reason: 'alias-version-not-registered' });
  const replacement = await register('docx', 'report.docx', 'report', 'replacement', null, restarted);
  assert.notEqual(replacement.mount, candidate.mount);
  assert.deepEqual(await restarted.resolveVersion(first.alias, 2), { mount: replacement.mount, version: 2 });
  await register('docx', 'report.docx', 'report', 'replacement 2');
  assert.deepEqual(await restarted.resolveVersion(first.alias, 2), { mount: replacement.mount, version: 2 });
});

test('an embedded version discovered through an archived parent preserves the live alias head', async t => {
  const { workspace, registry } = await setup(t);
  const register = async (value, archived = false, owner = registry) => {
    const bytes = Buffer.from(value);
    const source = { sourcePath: 'child.xlsx', sourceIdentity: 'child', sourceHash: hash(bytes), world: 'test', scope: 'session',
      embedding: { root: { sourcePath: 'deck.pptx', sourceIdentity: 'root', sourceHash: hash(`parent-${value}`), world: 'test' },
        depth: 1, bytes: bytes.length, parentAlias: 'deck.pptx', filename: 'child.xlsx' } };
    const recipe = { version: 'test', intent: 'text' };
    const state = await owner.findOrCreate(hash(jsonBytes({ source, recipe })), source, 'xlsx', recipe, bytes);
    return owner.assignAliasVersion(state, async () => {}, undefined, false, archived);
  };
  const first = await register('first');
  const second = await register('second');
  const historical = await register('historical', true);
  const alias = first.state.alias;
  assert.equal(second.state.alias, alias);
  assert.equal(historical.state.alias, alias);
  assert.deepEqual([first.version, second.version, historical.version], [1, 2, 3]);

  const restarted = new ResourceRegistry(workspace);
  assert.deepEqual(await restarted.resolveVersion(alias), { mount: second.state.mount, version: 2 });
  assert.deepEqual(await restarted.resolveVersion(alias, 3), { mount: historical.state.mount, version: 3 });
  const embeddedPage = await restarted.listVersions(alias, 2, 2);
  assert.equal(embeddedPage.total, 3);
  assert.equal(embeddedPage.currentVersion, 2);
  assert.deepEqual(embeddedPage.versions.map(({ mount, version, current }) => ({ mount, version, current })), [
    { mount: second.state.mount, version: 2, current: true },
    { mount: historical.state.mount, version: 3, current: false },
  ]);
  assert.equal((await register('first', true, restarted)).version, 1);
  assert.equal((await register('historical', true, restarted)).version, 3);
  assert.equal(await restarted.hasReadChange(alias, second.state.source.sourceHash, undefined, 2), true);
  assert.equal(await restarted.consumeReadChange(alias, historical.state.source.sourceHash, undefined, 3), false);

  const fourth = await register('fourth', false, restarted);
  assert.equal(fourth.version, 4);
  assert.deepEqual(await restarted.resolveVersion(alias), { mount: fourth.state.mount, version: 4 });
  assert.deepEqual(await restarted.resolveVersion(alias, 3), { mount: historical.state.mount, version: 3 });
});

test('independent processes can publish colliding aliases while lock names are replaced', { timeout: 60000 }, async t => {
  const { workspace, registry } = await setup(t);
  const moduleUrl = new URL('../dist/resource-registry.js', import.meta.url).href;
  const script = `
    import {ResourceRegistry, hash} from ${JSON.stringify(moduleUrl)};
    const registry=new ResourceRegistry(process.argv[1]);
    for(let index=0;index<35;index++) {
      const identity=process.argv[2]+':'+index;
      const source={sourcePath:'folder/fixture-'+index+'.pdf',sourceIdentity:identity,sourceHash:hash(identity),scope:'test',world:'test'};
      const state=await registry.findOrCreate(hash(identity),source,'pdf',{version:'pdf-document-text-v1',selection:null},Buffer.from('%PDF-fixture'));
      const published=await registry.assignAlias(state,async()=>{});
      if((await registry.load(published.alias)).source.sourceIdentity!==identity)throw new Error('Alias crossed source identity');
    }
  `;
  const run = writer => new Promise((resolve, reject) => {
    const child = spawn(process.execPath, ['--input-type=module', '-e', script, workspace, writer], { windowsHide: true, stdio: ['ignore', 'ignore', 'pipe'] });
    let stderr = '';
    child.stderr.on('data', chunk => { stderr += chunk; });
    child.on('error', reject);
    child.on('exit', code => code === 0 ? resolve() : reject(new Error(`Concurrent alias publisher failed (${code}): ${stderr}`)));
  });
  await registry.ready;
  await Promise.all(['a', 'b', 'c'].map(run));
});
