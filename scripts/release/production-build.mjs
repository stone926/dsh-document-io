import fs from 'node:fs';
import path from 'node:path';
import { isDeepStrictEqual } from 'node:util';
import { readRegularFile, sha256, trustedFile } from './artifact.mjs';

function inventory(root, prefix = '') {
  return fs.readdirSync(root, { withFileTypes: true }).flatMap(entry => {
    const relative = prefix ? `${prefix}/${entry.name}` : entry.name;
    const filename = trustedFile(root, entry.name);
    if (entry.isDirectory()) return inventory(filename, relative);
    if (!entry.isFile()) throw new Error(`Unsupported build entry: ${relative}`);
    const bytes = fs.readFileSync(filename);
    return [{ path: relative, sha256: sha256(bytes), size: bytes.length }];
  }).sort((a, b) => a.path.localeCompare(b.path));
}

function verifyRecords(root, records, prefix) {
  if (!Array.isArray(records)) throw new Error(`Missing build ${prefix} file inventory`);
  const seen = new Set();
  for (const record of records) {
    if (!record || typeof record.path !== 'string' || prefix && !record.path.startsWith(`${prefix}/`) || !/^[a-f0-9]{64}$/.test(record.sha256 ?? '') || !Number.isSafeInteger(record.size) || record.size < 0 || seen.has(record.path)) throw new Error(`Invalid build ${prefix} file inventory`);
    seen.add(record.path);
    const filename = trustedFile(root, record.path);
    if (!fs.existsSync(filename) || !fs.statSync(filename).isFile()) throw new Error(`Missing build file: ${record.path}`);
    const bytes = fs.readFileSync(filename);
    if (bytes.length !== record.size || sha256(bytes) !== record.sha256) throw new Error(`Build file hash mismatch: ${record.path}`);
  }
}

export function inspectProductionBuild(directory, source) {
  const { packageRoot, manifest: manifestPath } = source.docioBuild ?? {};
  if (packageRoot !== '.local/production/package' || manifestPath !== '.local/production/build-manifest.json') throw new Error('Unsupported docioBuild contract; expected .local/production package and manifest');
  const buildRoot = trustedFile(directory, '.local/production');
  const filename = trustedFile(directory, manifestPath);
  const bytes = readRegularFile(filename);
  const manifest = JSON.parse(bytes);
  if (manifest.schemaVersion !== 1 || manifest.mode !== 'production' || manifest.package?.name !== source.name || manifest.package?.version !== source.version) throw new Error('Invalid production build manifest identity or mode');
  for (const tool of ['node', 'typescript', 'esbuild']) if (typeof manifest.tools?.[tool] !== 'string' || !manifest.tools[tool]) throw new Error(`Missing build tool version: ${tool}`);
  for (const lock of ['package-lock.json', 'worker/uv.lock']) {
    if (!/^[a-f0-9]{64}$/.test(manifest.locks?.[lock] ?? '') || sha256(fs.readFileSync(trustedFile(directory, lock))) !== manifest.locks[lock]) throw new Error(`Build lock hash mismatch: ${lock}`);
  }
  const lock = JSON.parse(fs.readFileSync(trustedFile(directory, 'package-lock.json'), 'utf8'));
  for (const tool of ['typescript', 'esbuild']) if (manifest.tools[tool] !== lock.packages?.[`node_modules/${tool}`]?.version) throw new Error(`Build tool differs from lock: ${tool}`);
  if (manifest.tools.node !== process.version) throw new Error('Build Node version differs from release process');
  const hostPeers = {};
  for (const peer of Object.keys(source.peerDependencies ?? {})) {
    const version = lock.packages?.[`node_modules/${peer}`]?.version;
    if (!version && !source.peerDependenciesMeta?.[peer]?.optional) throw new Error(`Missing locked host peer: ${peer}`);
    if (version) hostPeers[peer] = version;
  }
  if (!isDeepStrictEqual(manifest.hostPeers ?? {}, hostPeers)) throw new Error('Build host peers differ from lock');
  for (const field of ['dependencies', 'peerDependencies', 'peerDependenciesMeta']) if (!isDeepStrictEqual(manifest.externalDependencies?.[field] ?? {}, source[field] ?? {})) throw new Error(`Build external dependency mismatch: ${field}`);
  verifyRecords(buildRoot, manifest.files, 'package');
  verifyRecords(buildRoot, manifest.sourceMaps, 'maps');
  verifyRecords(buildRoot, manifest.audits ?? [], '');
  const packageDirectory = trustedFile(directory, packageRoot);
  const actual = inventory(packageDirectory, 'package');
  const expected = [...manifest.files].sort((a, b) => a.path.localeCompare(b.path));
  if (!isDeepStrictEqual(actual, expected)) throw new Error('Production package differs from build file inventory');
  if (manifest.files.find(file => file.path === 'package/worker/uv.lock')?.sha256 !== manifest.locks['worker/uv.lock']) throw new Error('Packaged worker lock differs from source lock');
  if (fs.existsSync(path.join(buildRoot, 'maps')) && !isDeepStrictEqual(inventory(path.join(buildRoot, 'maps'), 'maps'), [...manifest.sourceMaps].sort((a, b) => a.path.localeCompare(b.path)))) throw new Error('Production source maps differ from build file inventory');
  const packaged = JSON.parse(fs.readFileSync(path.join(packageDirectory, 'package.json'), 'utf8'));
  if (packaged.name !== source.name || packaged.version !== source.version || packaged.devDependencies && Object.keys(packaged.devDependencies).length) throw new Error('Invalid production package identity or development dependencies');
  for (const field of ['dependencies', 'peerDependencies', 'peerDependenciesMeta']) if (!isDeepStrictEqual(packaged[field] ?? {}, manifest.externalDependencies?.[field] ?? {})) throw new Error(`Production package dependency mismatch: ${field}`);
  return { directory: packageDirectory, root: buildRoot, manifest, bytes };
}

export function stageProductionArchive(production, sourceDirectory, releaseDirectory) {
  const prefix = `build/${sha256(production.bytes)}`;
  const store = (relative, bytes) => {
    const record = { path: `${prefix}/${relative}`, sha256: sha256(bytes), size: bytes.length };
    const filename = trustedFile(releaseDirectory, record.path);
    fs.mkdirSync(path.dirname(filename), { recursive: true });
    fs.writeFileSync(filename, bytes, { flag: 'wx' });
    return record;
  };
  const manifest = store('build-manifest.json', production.bytes);
  const archives = [...production.manifest.sourceMaps, ...production.manifest.audits].map(({ path: relative }) => (
    store(relative, readRegularFile(trustedFile(production.root, relative)))
  ));
  for (const relative of Object.keys(production.manifest.locks)) archives.push(store(`locks/${relative}`, readRegularFile(trustedFile(sourceDirectory, relative))));
  return { manifest, archives };
}
