import assert from 'node:assert/strict';
import test from 'node:test';
import { createHash } from 'node:crypto';
import { cp, lstat, mkdir, mkdtemp, readFile, readdir, realpath, rm, symlink, unlink, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { basename, dirname, join, relative, resolve, isAbsolute } from 'node:path';
import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const sourceRoot = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');

async function copyFile(source, target) {
  await mkdir(dirname(target), { recursive: true });
  await cp(source, target);
}

async function copyTree(source, target) {
  await mkdir(target, { recursive: true });
  for (const entry of await readdir(source, { withFileTypes: true })) {
    const from = join(source, entry.name);
    const to = join(target, entry.name);
    if (entry.isDirectory()) await copyTree(from, to);
    else if (entry.isFile()) await copyFile(from, to);
    else throw new Error(`Unexpected source entry: ${from}`);
  }
}

async function copyPythonFiles(source, target) {
  await mkdir(target, { recursive: true });
  for (const entry of await readdir(source, { withFileTypes: true })) {
    const from = join(source, entry.name);
    const to = join(target, entry.name);
    if (entry.isDirectory()) await copyPythonFiles(from, to);
    else if (entry.isFile() && entry.name.endsWith('.py')) await copyFile(from, to);
    else if (!entry.isFile()) throw new Error(`Unexpected type dependency entry: ${from}`);
  }
}

async function treeHashes(directory) {
  const result = new Map();
  async function visit(current, prefix = '') {
    for (const entry of await readdir(current, { withFileTypes: true })) {
      const name = `${prefix}${entry.name}`;
      const path = join(current, entry.name);
      if (entry.isDirectory()) await visit(path, `${name}/`);
      else if (entry.isFile()) result.set(name, sha256(await readFile(path)));
      else throw new Error(`Unexpected output entry: ${path}`);
    }
  }
  await visit(directory);
  return result;
}

function run(node, args, cwd) {
  return new Promise((resolveRun, reject) => {
    const child = spawn(node, args, { cwd, windowsHide: true, stdio: ['ignore', 'pipe', 'pipe'] });
    let stdout = '';
    let stderr = '';
    child.stdout.setEncoding('utf8').on('data', chunk => { stdout += chunk; });
    child.stderr.setEncoding('utf8').on('data', chunk => { stderr += chunk; });
    child.once('error', reject);
    child.once('close', code => resolveRun({ code, stdout, stderr }));
  });
}

async function assertRequiredFiles(root) {
  const names = [
    'package.json', 'package-lock.json', 'tsconfig.json', 'scripts/build.mjs',
    'scripts/setup.py', 'worker/pyproject.toml',
    'worker/uv.lock', 'worker/setup-policy.json', 'worker/verify-environment.py', 'README.md', 'LICENSE',
    'THIRD_PARTY_NOTICES.md', 'cordis.patch.yml',
  ];
  for (const name of names) assert.equal((await lstat(join(root, name))).isFile(), true, name);
  assert.ok((await readdir(join(root, 'worker/dsh_document_worker'))).some(name => name.endsWith('.py')));
}

test('production build is independent of dist, emits a closed package, and protects redirected output', { timeout: 300000 }, async t => {
  const temporaryParent = await mkdtemp(join(tmpdir(), 'dsh-document-build-test-'));
  const checkout = join(temporaryParent, 'checkout');
  const external = join(temporaryParent, 'external-target');
  const nodeModules = join(checkout, 'node_modules');
  let dependenciesJunctionCreated = false;
  let junctionCreated = false;
  try {
    await mkdir(checkout);
    await mkdir(external);
    await copyTree(join(sourceRoot, 'src'), join(checkout, 'src'));
    await copyPythonFiles(join(sourceRoot, 'worker/dsh_document_worker'), join(checkout, 'worker/dsh_document_worker'));
    for (const name of ['build.mjs', 'setup.py']) await copyFile(join(sourceRoot, 'scripts', name), join(checkout, 'scripts', name));
    for (const name of ['pyproject.toml', 'uv.lock', 'setup-policy.json', 'verify-environment.py']) await copyFile(join(sourceRoot, 'worker', name), join(checkout, 'worker', name));
    for (const name of ['package.json', 'package-lock.json', 'tsconfig.json', 'README.md', 'LICENSE', 'THIRD_PARTY_NOTICES.md', 'cordis.patch.yml']) {
      await copyFile(join(sourceRoot, name), join(checkout, name));
    }
    await symlink(join(sourceRoot, 'node_modules'), nodeModules, process.platform === 'win32' ? 'junction' : 'dir');
    dependenciesJunctionCreated = true;

    await assertRequiredFiles(checkout);
    assert.equal(await lstat(join(checkout, 'dist')).then(() => true, error => error.code === 'ENOENT' ? false : Promise.reject(error)), false,
      'scratch checkout must start without a dist directory');

    const firstBuild = await run(process.execPath, ['scripts/build.mjs', '--prod'], checkout);
    assert.equal(firstBuild.code, 0, `${firstBuild.stdout}\n${firstBuild.stderr}`);
    const production = join(checkout, '.local/production');
    const packageRoot = join(production, 'package');
    const dist = join(packageRoot, 'dist');
    const shippedFiles = await treeHashes(packageRoot);
    const jsFiles = [...shippedFiles.keys()].filter(name => name.endsWith('.js'));
    assert.deepEqual(jsFiles.sort(), ['dist/cli.js', 'dist/client.js', 'dist/ebook-worker.js', 'dist/index.js', 'dist/pdf-worker.js', 'dist/setup-remote.js', 'dist/word-worker.js', 'dist/xlsx-worker.js']);
    assert.ok(shippedFiles.has('dist/index.d.ts'));
    assert.ok(shippedFiles.has('dist/cli.d.ts'));
    assert.ok(shippedFiles.has('dist/setup-remote.d.ts'));
    assert.ok(shippedFiles.has('worker/setup-policy.json'));
    assert.ok(shippedFiles.has('worker/verify-environment.py'));
    const shippedManifest = JSON.parse(await readFile(join(packageRoot, 'package.json'), 'utf8'));
    assert.equal(shippedManifest.bin.docio, 'dist/cli.js');
    assert.equal(shippedManifest.exports['./client'], './dist/client.js');
    assert.ok([...shippedFiles.keys()].some(name => name.startsWith('dist/contracts/') && name.endsWith('.json')));
    assert.ok([...shippedFiles.keys()].some(name => name.startsWith('worker/dsh_document_worker/') && name.endsWith('.py')));
    assert.ok(shippedFiles.has('scripts/setup.py'));
    assert.ok(shippedFiles.has('dist/xlsx-worker.js'));
    assert.ok(![...shippedFiles.keys()].some(name => /(^|\/)(node_modules|maps|devDependencies)(\/|$)/i.test(name)));
    assert.deepEqual([...shippedFiles.keys()].filter(name => name.startsWith('scripts/')).sort(), [
      'scripts/setup.py',
    ]);

    const manifest = JSON.parse(await readFile(join(production, 'build-manifest.json'), 'utf8'));
    const metafile = JSON.parse(await readFile(join(production, 'bundle-metafile.json'), 'utf8'));
    assert.deepEqual(Object.keys(metafile.inputs).sort(), Object.keys(metafile.inputs).filter(name => name.startsWith('src/')).sort());
    assert.ok(Object.keys(metafile.inputs).length > 0);
    for (const [name, info] of Object.entries(metafile.outputs)) {
      if (name.endsWith('.js')) assert.ok(['package/dist/index.js', 'package/dist/cli.js', 'package/dist/client.js', 'package/dist/ebook-worker.js', 'package/dist/pdf-worker.js', 'package/dist/setup-remote.js', 'package/dist/word-worker.js', 'package/dist/xlsx-worker.js'].includes(name), name);
      for (const imported of info.imports) {
        assert.equal(imported.external, true, `${name}: ${imported.path}`);
        assert.doesNotMatch(imported.path, /^@deepseek-ai\/libreoffice-kit(?:$|[-/])/);
      }
    }
    const packageBundleNames = Object.keys(manifest.bundles).filter(name => name.endsWith('.js')).sort();
    assert.deepEqual(packageBundleNames, ['package/dist/cli.js', 'package/dist/client.js', 'package/dist/ebook-worker.js', 'package/dist/index.js', 'package/dist/pdf-worker.js', 'package/dist/setup-remote.js', 'package/dist/word-worker.js', 'package/dist/xlsx-worker.js']);
    const actualMapFiles = ['maps/index.js.map', 'maps/cli.js.map', 'maps/client.js.map', 'maps/setup-remote.js.map', 'maps/ebook-worker.js.map', 'maps/xlsx-worker.js.map', 'maps/word-worker.js.map', 'maps/pdf-worker.js.map'];
    assert.deepEqual(manifest.sourceMaps.map(item => item.path).sort(), actualMapFiles.sort());
    for (const entry of manifest.sourceMaps) {
      const bytes = await readFile(join(production, entry.path));
      assert.equal(sha256(bytes), entry.sha256, `${entry.path} hash`);
      assert.equal(bytes.length, entry.size, `${entry.path} size`);
      const map = JSON.parse(bytes.toString('utf8'));
      assert.equal(map.sourceRoot, '');
      assert.ok(map.sources.length > 0);
      assert.ok(map.sources.every(source => source.startsWith('src/')), `${entry.path} sources`);
      assert.equal(map.sources.length, map.sourcesContent.length);
    }

    const arbitraryCwd = join(temporaryParent, 'unrelated-cwd');
    await mkdir(arbitraryCwd);
    const help = await run(process.execPath, [join(dist, 'cli.js'), '--help'], arbitraryCwd);
    assert.equal(help.code, 0, `${help.stdout}\n${help.stderr}`);
    assert.match(help.stdout, /Usage: docio status/);
    assert.match(help.stdout, /docio setup/);
    const doctorHelp = await run(process.execPath, [join(dist, 'cli.js'), 'doctor', '--help'], arbitraryCwd);
    assert.equal(doctorHelp.code, 0, `${doctorHelp.stdout}\n${doctorHelp.stderr}`);
    assert.match(doctorHelp.stdout, /Usage: docio doctor/);
    assert.match(doctorHelp.stdout, /target DSH Host's Office service/);
    assert.doesNotMatch(doctorHelp.stdout, /--(?:office-mode|office-epoch|office-smoke|range-smoke)/);
    assert.doesNotMatch(help.stdout, /Python worker|temporary directory/i);

    const devBuild = await run(process.execPath, ['scripts/build.mjs', '--dev'], checkout);
    assert.equal(devBuild.code, 0, `${devBuild.stdout}\n${devBuild.stderr}`);
    await writeFile(join(checkout, 'dist/build-test-sentinel.js'), 'never read by production build\n');
    const devBefore = await treeHashes(join(checkout, 'dist'));
    const productionAgain = await run(process.execPath, ['scripts/build.mjs', '--prod'], checkout);
    assert.equal(productionAgain.code, 0, `${productionAgain.stdout}\n${productionAgain.stderr}`);
    assert.deepEqual(await treeHashes(join(checkout, 'dist')), devBefore, 'production build must leave development dist byte-for-byte intact');
    assert.equal(await readFile(join(checkout, 'dist/build-test-sentinel.js'), 'utf8'), 'never read by production build\n');

    const safeProduction = join(checkout, '.local/production');
    const productionInfo = await lstat(safeProduction);
    assert.ok(productionInfo.isDirectory() && !productionInfo.isSymbolicLink(), 'production cleanup target must be a real directory');
    const canonicalCheckout = await realpath(checkout);
    const canonicalProduction = await realpath(safeProduction);
    const expectedProduction = join(canonicalCheckout, '.local', 'production');
    assert.equal(process.platform === 'win32' ? canonicalProduction.toLowerCase() : canonicalProduction,
      process.platform === 'win32' ? expectedProduction.toLowerCase() : expectedProduction,
      'production cleanup target must remain inside the scratch checkout');
    await rm(safeProduction, { recursive: true, force: true });
    const externalMarker = join(external, 'sentinel.txt');
    await writeFile(externalMarker, 'external file must survive\n');
    await writeFile(join(external, 'nested.txt'), 'also retained\n');
    await symlink(external, safeProduction, process.platform === 'win32' ? 'junction' : 'dir');
    junctionCreated = true;
    const redirected = await run(process.execPath, ['scripts/build.mjs', '--prod'], checkout);
    assert.notEqual(redirected.code, 0, `${redirected.stdout}\n${redirected.stderr}`);
    assert.match(`${redirected.stdout}\n${redirected.stderr}`, /symlink|redirect|directory/i);
    assert.equal(await readFile(externalMarker, 'utf8'), 'external file must survive\n');
    assert.equal(await readFile(join(external, 'nested.txt'), 'utf8'), 'also retained\n');
    assert.equal((await lstat(safeProduction)).isSymbolicLink(), true);
    t.diagnostic(`production output validated at ${relative(temporaryParent, production)}`);
  } finally {
    if (junctionCreated) await unlink(join(checkout, '.local/production')).catch(error => { if (error.code !== 'ENOENT') throw error; });
    if (dependenciesJunctionCreated) await unlink(nodeModules);
    const canonicalParent = await realpath(temporaryParent);
    const canonicalTempRoot = await realpath(tmpdir());
    assert.equal(dirname(canonicalParent), canonicalTempRoot, 'temporary cleanup root must be a direct child of the OS temp directory');
    assert.match(basename(canonicalParent), /^dsh-document-build-test-/);
    const canonicalCheckout = await realpath(checkout);
    const pathFromParent = relative(canonicalParent, canonicalCheckout);
    assert.ok(pathFromParent === 'checkout' && !isAbsolute(pathFromParent), 'cleanup target must be the isolated scratch checkout');
    const canonicalExternal = await realpath(external);
    assert.equal(relative(canonicalParent, canonicalExternal), 'external-target', 'external test target must remain inside the isolated temp root');
    await rm(temporaryParent, { recursive: true, force: true });
  }
});
