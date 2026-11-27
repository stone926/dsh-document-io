import { cp, mkdir, readdir, rm, readFile, writeFile, lstat, realpath, unlink, rmdir } from 'node:fs/promises';
import { watch } from 'node:fs';
import { spawn, spawnSync } from 'node:child_process';
import { createRequire, isBuiltin } from 'node:module';
import { createHash } from 'node:crypto';
import { dirname, join, resolve, relative, isAbsolute } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const require = createRequire(import.meta.url);
const args = process.argv.slice(2);
if (args.some(arg => !['--dev', '--prod', '--watch'].includes(arg)) ||
    (args.includes('--dev') && args.includes('--prod')) || (args.includes('--watch') && !args.includes('--dev'))) {
  throw new Error('Usage: build.mjs [--prod | --dev [--watch]]');
}
const development = args.includes('--dev');
const compiler = join(dirname(require.resolve('typescript/package.json')), 'bin/tsc');
const production = join(root, '.local/production');
const output = development ? join(root, 'dist') : join(production, 'package/dist');
const nodeEntries = ['index', 'cli', 'setup-remote', 'ebook-worker', 'xlsx-worker', 'word-worker', 'pdf-worker', 'office-worker'];
const bundles = [...nodeEntries, 'client'];
const pythonWorkerFiles = [
  '__init__.py', '__main__.py', 'errors.py', 'exhaustion.py', 'latex_readability.py', 'omml_latex.py',
  'process_owner.py', 'symbol_maps.py', 'symbol_maps.json', 'worker_input.py',
  'word_artifacts.py', 'word_axmath.py', 'word_binary.py', 'word_binary_bookmarks.py', 'word_binary_eq.py',
  'word_binary_fields.py', 'word_binary_pictures.py', 'word_binary_styles.py', 'word_context.py', 'word_eq.py',
  'word_field_pictures.py', 'word_materializers.py', 'word_mtef.py', 'word_mtef_v3.py', 'word_protocol.py',
];
const slash = value => value.replaceAll('\\', '/');
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const json = async file => JSON.parse(await readFile(file, 'utf8'));

async function safeDirectory(directory) {
  const inside = relative(root, directory);
  if (!inside || inside.startsWith('..') || isAbsolute(inside)) throw new Error('Build directory escapes plugin');
  let current = root;
  for (const part of inside.split(/[\\/]/)) {
    current = join(current, part);
    await mkdir(current).catch(error => { if (error.code !== 'EEXIST') throw error; });
    const info = await lstat(current);
    if (!info.isDirectory() || info.isSymbolicLink()) throw new Error('Build directory contains a symlink or non-directory');
  }
  const expected = join(await realpath(root), inside);
  const canonical = value => process.platform === 'win32' ? value.toLowerCase() : value;
  if (canonical(await realpath(directory)) !== canonical(expected)) throw new Error('Build directory is redirected');
}
async function filesIn(directory, prefix = '') {
  const files = [];
  for (const entry of await readdir(directory, { withFileTypes: true })) {
    const name = prefix + entry.name;
    if (entry.isSymbolicLink()) throw new Error(`Build input/output contains symlink: ${name}`);
    if (entry.isDirectory()) files.push(...await filesIn(join(directory, entry.name), `${name}/`));
    else if (entry.isFile()) files.push(name);
    else throw new Error(`Unsupported build file: ${name}`);
  }
  return files.sort();
}
function tsc(extra) {
  const result = spawnSync(process.execPath, [compiler, ...extra], { cwd: root, stdio: 'inherit', windowsHide: true });
  if (result.error) throw result.error;
  if (result.status !== 0) throw new Error(`TypeScript build failed (${result.status})`);
}
async function contracts() {
  const target = join(output, 'contracts');
  await mkdir(target, { recursive: true });
  const names = (await readdir(join(root, 'src/contracts'))).filter(name => name.endsWith('.json'));
  for (const name of names) await cp(join(root, 'src/contracts', name), join(target, name));
  for (const name of await readdir(target)) if (name.endsWith('.json') && !names.includes(name)) await unlink(join(target, name));
}
async function inventory(base, names) {
  return Promise.all(names.map(async path => {
    const bytes = await readFile(join(base, path));
    return { path, sha256: hash(bytes), size: bytes.length };
  }));
}

await safeDirectory(join(root, '.local'));
const lock = join(root, '.local/build.lock');
await mkdir(lock).catch(error => { throw new Error(`Build is already running, or a previous build left .local/build.lock (${error.code})`); });
try {
  const clean = development ? output : production;
  await safeDirectory(clean);
  await filesIn(clean);
  await rm(clean, { recursive: true, force: true });
  await mkdir(output, { recursive: true });
  tsc(['--noEmit']);
  tsc(development ? [] : ['--emitDeclarationOnly', '--sourceMap', 'false', '--outDir', output]);
  await contracts();
  if (development) await cp(join(root, 'src/client.js'), join(output, 'client.js'));
  if (!development) {
    const { build, version: esbuildVersion } = await import('esbuild');
    const manifest = await json(join(root, 'package.json'));
    const packageLock = await json(join(root, 'package-lock.json'));
    const typescriptVersion = require('typescript/package.json').version;
    for (const [name, version] of [['typescript', typescriptVersion], ['esbuild', esbuildVersion]]) {
      if (manifest.devDependencies[name] !== version || packageLock.packages[`node_modules/${name}`]?.version !== version) {
        throw new Error(`${name} must match its exact declared and locked build version`);
      }
    }
    const result = await build({
      absWorkingDir: root, entryPoints: Object.fromEntries(nodeEntries.map(name => [name, `src/${name}.ts`])),
      outdir: output, bundle: true, minify: true, keepNames: true, packages: 'external',
      external: ['./setup-remote.js'],
      platform: 'node', format: 'esm', target: 'node22.19', charset: 'utf8',
      sourcemap: 'external', sourcesContent: true, metafile: true, legalComments: 'inline',
    });
    const client = await build({ absWorkingDir: root, entryPoints: { client: 'src/client.js' }, outdir: output,
      bundle: true, minify: true, keepNames: true, packages: 'external', platform: 'browser', format: 'iife', target: 'es2022',
      sourcemap: 'external', sourcesContent: true, metafile: true, legalComments: 'inline' });
    Object.assign(result.metafile.inputs, client.metafile.inputs);
    Object.assign(result.metafile.outputs, client.metafile.outputs);
    const declared = { ...manifest.dependencies, ...manifest.optionalDependencies, ...manifest.peerDependencies };
    for (const input of Object.keys(result.metafile.inputs)) {
      if (!input.startsWith('src/') || input.split('/').includes('node_modules')) throw new Error(`Third-party or non-source input bundled: ${input}`);
      const resolvedInput = await realpath(join(root, input));
      const inside = relative(await realpath(join(root, 'src')), resolvedInput);
      if (inside.startsWith('..') || isAbsolute(inside)) throw new Error('Bundled source escapes src');
    }
    for (const info of Object.values(result.metafile.outputs)) {
      for (const imported of info.imports) {
        if (!imported.external) throw new Error(`Unexpected bundle import: ${imported.path}`);
        const name = imported.path.startsWith('@') ? imported.path.split('/').slice(0, 2).join('/') : imported.path.split('/')[0];
        if (!isBuiltin(imported.path) && !declared[name] && imported.path !== './setup-remote.js') throw new Error(`Undeclared external: ${imported.path}`);
      }
    }
    const packageRoot = join(production, 'package');
    for (const name of ['cordis.patch.yml', 'README.md', 'LICENSE', 'THIRD_PARTY_NOTICES.md',
      'worker/pyproject.toml', 'worker/uv.lock', 'worker/setup-policy.json', 'worker/verify-environment.py', 'scripts/setup.py']) {
      if (!(await lstat(join(root, name))).isFile()) throw new Error(`Invalid package resource: ${name}`);
      await mkdir(dirname(join(packageRoot, name)), { recursive: true });
      await cp(join(root, name), join(packageRoot, name));
    }
    await mkdir(join(packageRoot, 'worker/dsh_document_worker'), { recursive: true });
    for (const name of pythonWorkerFiles) {
      const source = join(root, 'worker/dsh_document_worker', name);
      if (!(await lstat(source)).isFile()) throw new Error(`Invalid worker resource: ${name}`);
      await cp(source, join(packageRoot, 'worker/dsh_document_worker', name));
    }
    const shipped = { ...manifest };
    for (const field of ['scripts', 'devDependencies', 'docioBuild']) delete shipped[field];
    await writeFile(join(packageRoot, 'package.json'), JSON.stringify(shipped, null, 2) + '\n');
    await mkdir(join(production, 'maps'));
    for (const entry of bundles) {
      const file = join(output, `${entry}.js.map`);
      const map = await json(file);
      map.sources = map.sources.map(source => slash(relative(root, resolve(output, source))));
      map.sourceRoot = '';
      await writeFile(join(production, 'maps', `${entry}.js.map`), JSON.stringify(map));
      await unlink(file);
    }
    const normalizedOutputs = Object.fromEntries(await Promise.all(Object.entries(result.metafile.outputs).map(async ([key, value]) => {
      const path = slash(relative(production, resolve(root, key)));
      if (!path.endsWith('.map')) return [path, value];
      const archivedPath = path.replace('package/dist/', 'maps/');
      return [archivedPath, { ...value, bytes: (await readFile(join(production, archivedPath))).length }];
    })));
    await writeFile(join(production, 'bundle-metafile.json'), JSON.stringify({ ...result.metafile, outputs: normalizedOutputs }, null, 2) + '\n');
    const hostPeers = {};
    for (const name of Object.keys(manifest.peerDependencies)) {
      const version = packageLock.packages[`node_modules/${name}`]?.version;
      if (!version && !manifest.peerDependenciesMeta?.[name]?.optional) throw new Error(`Missing locked host peer ${name}`);
      if (version) hostPeers[name] = version;
    }
    const metadata = {
      schemaVersion: 1, mode: 'production', package: { name: manifest.name, version: manifest.version },
      tools: { node: process.version, typescript: typescriptVersion, esbuild: esbuildVersion },
      locks: Object.fromEntries(await Promise.all(['package-lock.json', 'worker/uv.lock'].map(async file => [file, hash(await readFile(join(root, file)))]))),
      files: await inventory(production, (await filesIn(packageRoot)).map(name => `package/${name}`)),
      externalDependencies: { dependencies: manifest.dependencies, optionalDependencies: manifest.optionalDependencies,
        peerDependencies: manifest.peerDependencies, peerDependenciesMeta: manifest.peerDependenciesMeta },
      hostPeers,
      bundles: Object.fromEntries(Object.entries(normalizedOutputs).filter(([name]) => !name.endsWith('.map'))),
      sourceMaps: await inventory(production, bundles.map(name => `maps/${name}.js.map`)),
      audits: await inventory(production, ['bundle-metafile.json']),
    };
    await writeFile(join(production, 'build-manifest.json'), JSON.stringify(metadata, null, 2) + '\n');
    console.log('Production package: .local/production/package; manifest: .local/production/build-manifest.json');
  } else console.log('Development modules: dist/');
  if (args.includes('--watch')) {
    const watcher = watch(join(root, 'src/contracts'), () => { contracts().catch(error => { console.error(error); process.exitCode = 1; }); });
    const clientWatcher = watch(join(root, 'src/client.js'), () => { cp(join(root, 'src/client.js'), join(output, 'client.js')).catch(error => { console.error(error); process.exitCode = 1; }); });
    const child = spawn(process.execPath, [compiler, '--watch', '--preserveWatchOutput'], { cwd: root, stdio: 'inherit', windowsHide: true });
    const stop = () => child.kill();
    process.once('SIGINT', stop); process.once('SIGTERM', stop);
    try { await new Promise((resolveDone, reject) => { child.once('error', reject); child.once('exit', code => { process.exitCode = code ?? 0; resolveDone(); }); }); }
    finally { watcher.close(); clientWatcher.close(); process.removeListener('SIGINT', stop); process.removeListener('SIGTERM', stop); }
  }
} finally {
  await rmdir(lock);
}
