import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdir, mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';

const runner = fileURLToPath(new URL('../scripts/test-runner.mjs', import.meta.url));
const nativeScratch = new URL('./native-office-scratch.js', import.meta.url).href;
const workspace = new URL('./workspace-temporary.js', import.meta.url).href;

async function fixture(t) {
  const root = await mkdtemp(join(tmpdir(), 'docio-test-launch-'));
  t.after(() => rm(root, { recursive: true, force: true }));
  const scratch = join(root, 'office');
  await mkdir(scratch);
  const marker = join(scratch, 'marker');
  await writeFile(marker, 'existing file');
  const env = Object.fromEntries(Object.entries(process.env).filter(([name]) => !/^(?:path|node_options|node_test_context)$/i.test(name)));
  env.PATH = root;
  const child = join(root, 'fixture.mjs');
  async function run(source, officeRoot) {
    await writeFile(child, source);
    const result = spawnSync(process.execPath, [runner, '--test', '--test-reporter=tap', child], {
      cwd: root, encoding: 'utf8', windowsHide: true,
      env: { ...env, DSH_DOCUMENT_TEST_TEMP_ROOT: officeRoot },
    });
    if (result.error) throw result.error;
    return { status: result.status, output: result.stdout + result.stderr };
  }
  return { marker, scratch, run };
}

test('the ordinary Node entry works with no PowerShell on PATH or native scratch', async t => {
  const { marker, run } = await fixture(t);
  const result = await run(`
    import test from 'node:test';
    import { rm } from 'node:fs/promises';
    import { workspaceTemporary } from ${JSON.stringify(workspace)};
    test('ordinary test started', async () => {
      await rm(await workspaceTemporary('docio-normal-workspace-'), { recursive: true });
    });
  `, marker);
  assert.equal(result.status, 0, result.output);
  assert.match(result.output, /ordinary test started/);
  assert.equal(await readFile(marker, 'utf8'), 'existing file');
});

test('workspace cleanup removes nested directories after a transient Windows lock', { skip: process.platform !== 'win32' }, async t => {
  const { scratch, run } = await fixture(t);
  const result = await run(`
    import assert from 'node:assert/strict';
    import { mkdir, stat } from 'node:fs/promises';
    import { join } from 'node:path';
    import test from 'node:test';
    import { removeTemporaryWorkspace } from ${JSON.stringify(workspace)};
    test('release the working directory during cleanup', async () => {
      const original = process.cwd();
      const directory = join(original, 'workspace');
      const resources = join(directory, '.agents', 'docio', 'resources');
      await mkdir(resources, { recursive: true });
      process.chdir(resources);
      const release = setTimeout(() => process.chdir(original), 40);
      try {
        await removeTemporaryWorkspace(directory);
        await assert.rejects(stat(directory), { code: 'ENOENT' });
      } finally {
        clearTimeout(release);
        process.chdir(original);
      }
    });
  `, scratch);
  assert.equal(result.status, 0, result.output);
});

test('native Office scratch isolates temp paths, restores the environment, and retains the supplied directory', async t => {
  const { scratch, run } = await fixture(t);
  const result = await run(`
    import assert from 'node:assert/strict';
    import { spawnSync } from 'node:child_process';
    import { tmpdir } from 'node:os';
    import { dirname, join } from 'node:path';
    import { realpath, writeFile } from 'node:fs/promises';
    import test from 'node:test';
    import { nativeOfficeTest } from ${JSON.stringify(nativeScratch)};
    const original = tmpdir();
    let created;
    nativeOfficeTest('native test started', {}, async (t, root) => {
      created = root;
      assert.equal(dirname(root), await realpath(process.env.DSH_DOCUMENT_TEST_TEMP_ROOT));
      assert.equal(tmpdir(), root);
      const child = spawnSync(process.execPath, ['-e', 'console.log(require("node:os").tmpdir())'], { encoding: 'utf8' });
      assert.equal(child.status, 0, child.stderr);
      assert.equal(child.stdout.trim(), root);
      t.after(() => writeFile(join(root, 'provider-closed'), 'provider teardown can still write'));
    });
    test('regular work resumes under the original temp directory', () => {
      assert.ok(created);
      assert.equal(tmpdir(), original);
    });
  `, scratch);
  assert.equal(result.status, 0, result.output);
  assert.deepEqual(await readdir(scratch), ['marker']);
});

test('bad native scratch or denied engine writes give an actionable diagnostic without touching existing files', async t => {
  const { marker, scratch, run } = await fixture(t);
  const fixtureSource = `import { nativeOfficeTest } from ${JSON.stringify(nativeScratch)};
    nativeOfficeTest('native test', {}, () => { throw Object.assign(new Error('engine cannot create its file'), { code: 'EACCES' }); });`;
  const invalidRoot = await run(fixtureSource, marker);
  assert.equal(invalidRoot.status, 1, invalidRoot.output);
  assert.match(invalidRoot.output, /DSH_DOCUMENT_TEST_TEMP_ROOT/);
  assert.match(invalidRoot.output, /writable by Node and the Office engine/);
  assert.doesNotMatch(invalidRoot.output, /engine cannot create its file/);
  const deniedEngine = await run(fixtureSource, scratch);
  assert.equal(deniedEngine.status, 1, deniedEngine.output);
  assert.match(deniedEngine.output, /DSH_DOCUMENT_TEST_TEMP_ROOT/);
  assert.match(deniedEngine.output, /engine cannot create its file/);
  assert.equal(await readFile(marker, 'utf8'), 'existing file');
  assert.deepEqual(await readdir(scratch), ['marker']);
});
