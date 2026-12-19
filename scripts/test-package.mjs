import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { createRequire, findPackageJSON } from 'node:module';
import { tmpdir } from 'node:os';
import { copyFile, mkdtemp, mkdir, readFile, readdir, realpath, rename, rm, writeFile } from 'node:fs/promises';
import { dirname, isAbsolute, join, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { fixtureWorkbook } from './fixture-workbook.mjs';
const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const npmCli = process.env.npm_execpath;
const require = createRequire(import.meta.url);
if (!npmCli || !/npm-cli\.(?:js|cjs)$/.test(npmCli)) throw new Error('Run this check with npm run test:package -- [tarball]');
const args = process.argv.slice(2);
if (args.length > 1 || args.some(arg => arg.startsWith('-'))) throw new Error('Usage: npm run test:package -- [tarball]');
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
function node(args, cwd, env = process.env) {
  const result = spawnSync(process.execPath, args, { cwd, env: { ...env, NODE_PATH: '' }, encoding: 'utf8', windowsHide: true, maxBuffer: 16 * 1024 * 1024 });
  if (result.error) throw result.error;
  assert.equal(result.status, 0, [result.stdout, result.stderr].filter(Boolean).join('\n') || 'Package check failed');
  return result.stdout;
}
const npm = (args, cwd = root) => node([
  npmCli, '--cache', process.env.DSH_DOCUMENT_TEST_NPM_CACHE || join(directory, 'npm-cache'),
  '--fetch-retries=1', '--fetch-retry-mintimeout=1000', '--fetch-timeout=20000', ...args,
], cwd);
const sourceManifest = JSON.parse(await readFile(join(root, 'package.json'), 'utf8'));
const tempRoot = resolve(tmpdir());
await mkdir(tempRoot, { recursive: true });
// Native modules in require.cache and child process.cwd() use physical paths.
const scratch = await realpath(tempRoot);
const directory = await mkdtemp(join(scratch, 'docio-package-test-'));
try {
  let tarball;
  if (args.length) {
    tarball = resolve(process.env.INIT_CWD ?? process.cwd(), args[0]);
  } else {
    npm(['--ignore-scripts', 'run', 'build:prod']);
    const packageRoot = join(root, '.local/production/package');
    const build = JSON.parse(await readFile(join(root, '.local/production/build-manifest.json'), 'utf8'));
    assert.equal(build.mode, 'production');
    assert.equal(build.package?.name, sourceManifest.name);
    assert.equal(build.package?.version, sourceManifest.version);
    const destination = directory;
    const packed = JSON.parse(npm(['pack', '--ignore-scripts', '--json', '--pack-destination', destination], packageRoot));
    const entries = Array.isArray(packed) ? packed : Object.values(packed);
    assert.equal(entries.length, 1);
    const temporary = join(destination, entries[0].filename);
    const candidateBytes = await readFile(temporary);
    tarball = join(root, '.local/candidates', hash(candidateBytes), entries[0].filename);
    await mkdir(dirname(tarball), { recursive: true });
    await writeFile(tarball, candidateBytes);
  }
  const original = await readFile(tarball);
  const sha256 = hash(original);
  const evidencePath = join(root, '.local/verification', sha256, 'package.json');
  await rm(evidencePath, { force: true });
  const candidate = join(directory, 'candidate.tgz');
  await writeFile(candidate, original);
  const consumer = join(directory, 'consumer');
  await mkdir(consumer);
  await writeFile(join(consumer, 'package.json'), JSON.stringify({ name: 'docio-package-consumer', private: true, type: 'module' }));
  npm(['install', '--ignore-scripts', '--no-audit', '--no-fund', '--omit=dev', candidate], consumer);
  const installed = join(consumer, 'node_modules', sourceManifest.name);
  const installedManifest = join(installed, 'package.json');
  const manifest = JSON.parse(await readFile(installedManifest, 'utf8'));
  assert.equal(manifest.name, sourceManifest.name);
  assert.equal(typeof manifest.version, 'string');
  if (!args.length) assert.equal(manifest.version, sourceManifest.version);
  assert.equal(Object.keys(manifest.devDependencies ?? {}).length, 0, 'Production manifest contains development dependencies');
  for (const dependencies of [manifest.dependencies, manifest.optionalDependencies, manifest.peerDependencies]) {
    assert.equal(Object.hasOwn(dependencies ?? {}, '@deepseek-ai/libreoffice-kit'), false, 'The Office engine must be owned by the Host provider');
  }
  assert.equal(manifest.peerDependenciesMeta?.['@deepseek-ai/dsh-office-kit']?.optional, true);
  assert.equal(manifest.main, 'dist/index.js');
  assert.equal(manifest.bin, undefined);
  assert.deepEqual(Object.keys(manifest.exports).sort(), ['.', './client', './package.json']);
  for (const name of ['prepare', 'prepack', 'install', 'postinstall']) assert.equal(manifest.scripts?.[name], undefined, `${name} lifecycle is forbidden`);
  async function inventory(path, prefix = '') {
    const files = [];
    for (const entry of await readdir(path, { withFileTypes: true })) {
      if (entry.name === 'node_modules' && !prefix) continue;
      const name = prefix + entry.name;
      assert.equal(entry.isSymbolicLink(), false, `Symlink in package: ${name}`);
      if (entry.isDirectory()) files.push(...await inventory(join(path, entry.name), name + '/'));
      else files.push(name);
    }
    return files.sort();
  }
  const files = await inventory(installed);
  const jsFiles = files.filter(name => name.endsWith('.js'));
  const entryJs = jsFiles.filter(name => !name.startsWith('dist/chunks/'));
  const chunkJs = jsFiles.filter(name => name.startsWith('dist/chunks/'));
  assert.deepEqual(entryJs, ['dist/client.js', 'dist/ebook-worker.js', 'dist/index.js', 'dist/office-worker.js', 'dist/pdf-worker.js', 'dist/word-worker.js', 'dist/xlsx-worker.js']);
  assert.ok(chunkJs.length > 0 && chunkJs.every(name => /^dist\/chunks\/[A-Za-z0-9._-]+\.js$/.test(name)), 'Expected shared production ESM chunks under dist/chunks/');
  for (const needed of [
    'dist/index.d.ts', 'dist/assets/symbol-maps.json', 'dist/assets/adobe-glyph-list.json', 'LICENSE', 'THIRD_PARTY_NOTICES.md',
  ]) assert.ok(files.includes(needed), `Missing package file: ${needed}`);
  assert.ok(!files.some(name => name.startsWith('worker/') || /(?:\.py[co]?$|(?:pyproject\.toml|uv\.lock)$)/.test(name)));
  assert.deepEqual(files.filter(name => name.startsWith('dist/contracts/')), [
    'dist/contracts/error.schema.json',
    'dist/contracts/export-arguments.schema.json',
    'dist/contracts/export.schema.json',
    'dist/contracts/read-arguments.schema.json',
    'dist/contracts/read.schema.json',
  ]);
  assert.equal(files.some(name => /^(src|test|docs|node_modules|\.local|\.agents)\//.test(name) || /(?:^|\/)(?:\.env(?:\.|$)|__pycache__|\.venv|.*\.map$)/.test(name)), false, 'Development or private files entered the package');
  for (const name of ['scripts/build.mjs', 'scripts/test-package.mjs', 'scripts/test-runner.mjs', 'tsconfig.json']) assert.ok(!files.includes(name), `${name} should not be shipped`);
  await writeFile(join(consumer, 'smoke.mjs'), `
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { dirname, join, relative, isAbsolute } from 'node:path';
import { readFile } from 'node:fs/promises';
import * as plugin from 'dsh-document-io';
const require = createRequire(import.meta.url);
const root = dirname(require.resolve('dsh-document-io/package.json'));
assert.equal(root, join(process.cwd(), 'node_modules/dsh-document-io'));
const runtimeRequire = createRequire(join(root, 'package.json'));
const manifest = runtimeRequire('./package.json');
for (const dependency of [...Object.keys(manifest.dependencies ?? {}), ...Object.keys(manifest.peerDependencies ?? {}).filter(name => !manifest.peerDependenciesMeta?.[name]?.optional)]) {
  const inside = relative(join(process.cwd(), 'node_modules'), runtimeRequire.resolve(dependency));
  assert.ok(inside && !inside.startsWith('..') && !isAbsolute(inside), dependency + ' escaped the clean installation');
}
assert.deepEqual(Object.keys(plugin).sort(), ['Config', 'DocumentSchema', 'apply', 'inject', 'mountAdapters', 'name']);
assert.equal(plugin.name, 'document-io');
const { readMaxLineLength } = plugin.Config({});
assert.ok(Number.isSafeInteger(readMaxLineLength.get()) && readMaxLineLength.get() >= 2);
assert.equal(plugin.Config({ readMaxLineLength: 128 }).readMaxLineLength.get(), 128);
assert.equal(typeof plugin.apply, 'function');
`);
  node(['smoke.mjs'], consumer);
  await writeFile(join(consumer, 'smoke.ts'), `
import { Config, apply } from 'dsh-document-io';
import type { Context } from '@deepseek-ai/cordis';
declare const context: Context;
apply(context, Config({ renderDpi: 96 }));
`);
  await writeFile(join(consumer, 'tsconfig.json'), JSON.stringify({ compilerOptions: {
    target: 'ES2022', module: 'NodeNext', moduleResolution: 'NodeNext', strict: true,
    noEmit: true, skipLibCheck: false, types: ['node'], typeRoots: [join(root, 'node_modules/@types')],
  }, include: ['smoke.ts'] }));
  const compiler = join(dirname(require.resolve('typescript/package.json')), 'bin/tsc');
  node([compiler, '-p', join(consumer, 'tsconfig.json')], consumer);
  const hostFixtures = ['@deepseek-ai/dsh-tool-registry-native', '@deepseek-ai/dsh-system-prompt', '@deepseek-ai/dsh-fs-local', '@deepseek-ai/dsh-attachment-local', '@deepseek-ai/dsh-fs-observation-policy', '@deepseek-ai/dsh-office-kit', '@deepseek-ai/dsh-package-manifest', '@deepseek-ai/dsh-api-workspace-files'];
  npm(['install', '--ignore-scripts', '--no-audit', '--no-fund', ...hostFixtures.map(name => {
    const version = manifest.peerDependencies?.[name] ?? sourceManifest.devDependencies?.[name];
    assert.ok(version, `Missing test host fixture version: ${name}`);
    return `${name}@${version}`;
  })], consumer);
  await writeFile(join(consumer, 'provider.ts'), `
import type { Context } from '@deepseek-ai/cordis';
import type { OfficeKit } from '@deepseek-ai/dsh-office-kit';
import { apply } from 'dsh-document-io';
declare const context: Context;
const provider: OfficeKit = context.officeKit;
apply(context, {});
void provider;
`);
  const consumerConfig = JSON.parse(await readFile(join(consumer, 'tsconfig.json'), 'utf8'));
  consumerConfig.include.push('provider.ts');
  await writeFile(join(consumer, 'tsconfig.json'), JSON.stringify(consumerConfig));
  node([compiler, '-p', join(consumer, 'tsconfig.json')], consumer);
  await copyFile(join(root, 'test/pdf-native-fixture.js'), join(consumer, 'pdf-native-fixture.js'));
  await copyFile(join(root, 'test/cfb-fixture.js'), join(consumer, 'cfb-fixture.js'));
  await copyFile(join(root, 'test/office-image-fixtures.js'), join(consumer, 'office-image-fixtures.js'));
  for (const name of ['simple.doc', 'SimpleWithFormula.xls', 'basic_test_ppt_file.ppt']) {
    await copyFile(join(root, 'test/fixtures/office', name), join(consumer, name));
  }
  await copyFile(join(root, 'test/package-host-smoke.mjs'), join(consumer, 'host-smoke.mjs'));
  const hostResult = JSON.parse(node(['host-smoke.mjs'], consumer, { ...process.env, PATH: dirname(process.execPath) }).trim().split(/\r?\n/).at(-1));
  await writeFile(join(consumer, 'workspace', 'installed.xlsx'), fixtureWorkbook([{ name: 'Budget', rows: [
    { cells: ['Item', 'Amount', 'Tax'] }, { cells: ['Equipment', 1000, { formula: 'B2*0.13', cache: 130 }] },
  ] }]));
  const sharpEntry = createRequire(installedManifest).resolve('sharp');
  const sharpManifest = findPackageJSON('sharp', installedManifest);
  assert.ok(sharpManifest, 'Expected a package manifest for the installed Sharp entry');
  // Load in a child so Windows releases the native library before we move it.
  const bindings = JSON.parse(node(['-e', `
    require(process.argv[1]);
    console.log(JSON.stringify(Object.keys(require.cache).filter(file => file.endsWith('.node'))));
  `, sharpEntry], consumer));
  // Some npm layouts also install Sharp's working WebAssembly fallback.
  try {
    bindings.push(createRequire(sharpEntry).resolve('@img/sharp-wasm32/sharp.node'));
  } catch (error) {
    if (error.code !== 'MODULE_NOT_FOUND') throw error;
  }
  assert.ok(bindings.length, 'Expected a native or WebAssembly binding for Sharp');
  const sharpCases = { 'missing-package': [dirname(sharpManifest)], 'missing-binding': bindings };
  const textWithoutSharp = [];
  for (const [failure, paths] of Object.entries(sharpCases)) {
    const moved = [];
    try {
      for (const path of paths) {
        const inside = relative(join(consumer, 'node_modules'), path);
        assert.ok(inside && !inside.startsWith('..') && !isAbsolute(inside), 'Expected Sharp inside the test installation');
        const held = join(directory, `${failure}-${moved.length}`);
        await rename(path, held);
        moved.push({ held, path });
      }
      const output = node(['host-smoke.mjs', failure], consumer, { ...process.env, PATH: dirname(process.execPath) });
      textWithoutSharp.push(JSON.parse(output.trim().split(/\r?\n/).at(-1)));
    } finally {
      for (const { held, path } of moved.reverse()) await rename(held, path);
    }
  }
  assert.equal(hash(await readFile(candidate)), sha256, 'The installed candidate changed during acceptance');
  assert.equal(hash(await readFile(tarball)), sha256, 'The supplied tarball changed during acceptance');
  const evidence = { schemaVersion: 1, mode: 'installed-package', tarball: { path: tarball, sha256, bytes: original.length }, package: { name: manifest.name, version: manifest.version },
    completedAt: new Date().toISOString(), checks: { cleanPublicImport: true, publicDeclarations: true, officialProviderCoexistence: true, hostTools: hostResult, textWithoutSharp, resourceFiles: true } };
  await mkdir(dirname(evidencePath), { recursive: true });
  await writeFile(evidencePath, JSON.stringify(evidence, null, 2) + '\n');
  console.log(`Package check: ${manifest.name}@${manifest.version}; SHA-256 ${sha256}; ${files.length} files; public entry, installed declarations, and Host tools passed.`);
} finally {
  const inside = relative(scratch, directory);
  if (!inside || inside.startsWith('..') || isAbsolute(inside) || !inside.startsWith('docio-package-test-')) throw new Error('Refusing unsafe package-test cleanup');
  await rm(directory, { recursive: true, force: true });
}
