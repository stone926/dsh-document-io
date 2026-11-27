import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, rm } from 'node:fs/promises';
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

test('workbook selections and revisions retain separate semantic aliases across concurrent registries', async t => {
  const { registry, workspace, register } = await setup(t);
  const other = new ResourceRegistry(workspace);
  const selection = { sheet: '销售 #1', range: 'A1:B2' };
  const registrations = await Promise.all(Array.from({ length: 8 }, (_, index) =>
    register('xlsx', 'book.xlsx', 'book', '1', selection, index % 2 ? other : registry)));
  const first = registrations[0];
  assert.ok(registrations.every(state => state.alias === first.alias && state.mount === first.mount));
  assert.equal(first.alias, 'book.xlsx (sheet 销售 #1; range A1-B2)');
  const revised = await register('xlsx', 'book.xlsx', 'book', '2', selection);
  const selected = await register('xlsx', 'book.xlsx', 'book', '1', { sheet: '支出' });
  assert.notEqual(first.alias, revised.alias);
  assert.notEqual(first.alias, selected.alias);
  assert.equal((await registry.load(first.alias)).source.sourceHash, hash(Buffer.from('1')));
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
