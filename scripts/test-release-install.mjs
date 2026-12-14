import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { readRegularFile, trustedFile } from './release/artifact.mjs';
import { pnpm, run, withScratch } from './release/command.mjs';
import { verifyRelease } from './release/source.mjs';

const root = fs.realpathSync(fileURLToPath(new URL('..', import.meta.url)));
const exactVersion = /^\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?(?:\+[0-9A-Za-z.-]+)?$/;

function hostDependencies({ manifest, buildManifest, locks }) {
  const requiredPeers = metadata => Object.keys(metadata.peerDependencies ?? {}).filter(name => !metadata.peerDependenciesMeta?.[name]?.optional);
  const direct = new Set(requiredPeers(manifest));
  const names = new Set(direct);
  const { packages } = JSON.parse(locks['package-lock.json']);
  const peers = {};
  for (const name of names) {
    const metadata = packages[`node_modules/${name}`];
    const version = metadata?.version;
    assert.match(version ?? '', exactVersion, `Missing exact host peer version for ${name}`);
    if (direct.has(name)) assert.equal(version, buildManifest.hostPeers?.[name], `Build host peer differs from the archived lock: ${name}`);
    peers[name] = version;
    for (const peer of requiredPeers(metadata)) names.add(peer);
  }
  return peers;
}

function smoke(candidate, directory, peers) {
  const { name, version } = candidate.manifest;
  const tarball = path.join(directory, path.basename(candidate.filename));
  fs.writeFileSync(tarball, candidate.bytes, { flag: 'wx' });
  const dependencies = { ...peers, [name]: pathToFileURL(tarball).href };
  fs.writeFileSync(path.join(directory, 'package.json'), JSON.stringify({ name: 'docio-install-consumer', private: true, type: 'module', dependencies }, null, 2));
  fs.writeFileSync(path.join(directory, 'pnpm-workspace.yaml'), 'packages:\n  - .\nnodeLinker: hoisted\nautoInstallPeers: false\n');
  const pnpmVersion = pnpm(['--version'], directory).trim();
  console.log(pnpm(['install', '--ignore-scripts', '--no-frozen-lockfile', '--strict-peer-dependencies', '--store-dir', path.join(directory, 'pnpm-store')], directory).trim());
  const expectedDependencies = [...new Set([...Object.keys(peers), ...Object.keys(candidate.manifest.dependencies ?? {})])];
  fs.writeFileSync(path.join(directory, 'smoke.mjs'), `
import assert from 'node:assert/strict';
import { readFileSync, realpathSync } from 'node:fs';
import { createRequire } from 'node:module';
import { isAbsolute, join, relative } from 'node:path';
import { fileURLToPath } from 'node:url';
import { name, Config } from ${JSON.stringify(name)};

const require = createRequire(import.meta.url);
const manifestPath = require.resolve(${JSON.stringify(`${name}/package.json`)});
const installed = JSON.parse(readFileSync(manifestPath));
const modules = realpathSync(join(process.cwd(), 'node_modules'));
const withinInstall = (file, label) => {
  const location = relative(modules, realpathSync(file));
  assert.ok(location && !location.startsWith('..') && !isAbsolute(location), label + ' escaped the temporary installation');
  return location;
};

assert.equal(name, 'document-io');
assert.equal(installed.name, ${JSON.stringify(name)});
assert.equal(installed.version, ${JSON.stringify(version)});
assert.equal(installed.main, 'dist/index.js');
assert.equal(withinInstall(fileURLToPath(import.meta.resolve(${JSON.stringify(name)})), name), join(${JSON.stringify(name)}, 'dist', 'index.js'));
assert.equal(typeof Config({}).resourceNamespace.get(), 'string');
const installedRequire = createRequire(manifestPath);
for (const dependency of ${JSON.stringify(expectedDependencies)}) withinInstall(installedRequire.resolve(dependency), dependency);
`);
  run(process.execPath, ['smoke.mjs'], directory, { env: { ...process.env, NODE_PATH: '' } });
  assert.ok(candidate.bytes.equals(readRegularFile(tarball)), 'The installed tarball changed during acceptance');
  return pnpmVersion;
}

try {
  const [input, ...extra] = process.argv.slice(2);
  if (!input || extra.length) throw new Error('Usage: npm run test:install -- <release tarball>');
  const candidate = verifyRelease(root, input);
  const peers = hostDependencies(candidate);
  const pnpmVersion = withScratch('docio-install-', directory => smoke(candidate, directory, peers));
  const verified = verifyRelease(root, input);
  assert.ok(candidate.bytes.equals(verified.bytes), 'The supplied tarball changed during acceptance');
  assert.deepEqual(candidate.provenance, verified.provenance, 'Release provenance changed during acceptance');

  const artifactDirectory = path.dirname(candidate.filename);
  const evidenceFile = trustedFile(artifactDirectory, 'acceptance/pnpm-install.json');
  fs.mkdirSync(path.dirname(evidenceFile), { recursive: true });
  const evidence = {
    schemaVersion: 1, check: 'pnpm-install', status: 'passed',
    artifact: { path: candidate.relative, sha256: candidate.digest, size: candidate.bytes.length },
    package: { name: candidate.manifest.name, version: candidate.manifest.version },
    source: candidate.provenance.source, buildManifestSha256: candidate.provenance.build.production.manifest.sha256,
    node: process.version, pnpm: pnpmVersion, hostPeers: peers, verifiedAt: new Date().toISOString(),
  };
  withScratch('.acceptance-', directory => {
    const pending = path.join(directory, 'pnpm-install.json');
    fs.writeFileSync(pending, `${JSON.stringify(evidence, null, 2)}\n`, { flag: 'wx' });
    fs.renameSync(pending, trustedFile(artifactDirectory, 'acceptance/pnpm-install.json'));
  }, path.dirname(evidenceFile));
  console.log(`pnpm install check: ${candidate.manifest.name}@${candidate.manifest.version}; SHA-256 ${candidate.digest}`);
  console.log(`Acceptance: ${evidenceFile}`);
} catch (error) {
  console.error(error.message);
  process.exitCode = 1;
}
