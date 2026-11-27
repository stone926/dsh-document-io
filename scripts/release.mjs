import fs from 'node:fs';
import path from 'node:path';
import { isDeepStrictEqual } from 'node:util';
import { fileURLToPath } from 'node:url';
import { artifactLocation, readRegularFile, sha256, trustedFile, verifyPackageFiles, verifyProductionArchive } from './release/artifact.mjs';
import { npm, withScratch } from './release/command.mjs';
import { inspectProductionBuild, stageProductionArchive } from './release/production-build.mjs';
import { checkoutSource, cleanCommit, sourceManifest, verifyRelease, verifySource } from './release/source.mjs';

const root = fs.realpathSync(fileURLToPath(new URL('..', import.meta.url)));

function build(directory) {
  const manifest = sourceManifest(directory);
  if (manifest.name !== 'dsh-document-io') throw new Error('Expected the dsh-document-io source package');
  trustedFile(directory, '.local/production/package');
  trustedFile(directory, '.local/production/build-manifest.json');
  console.log(npm(['--ignore-scripts', 'run', 'build'], directory).trim());
  return inspectProductionBuild(directory, manifest);
}

function pack(production, scratch, dryRun) {
  const parsed = JSON.parse(npm([
    '--cache', path.join(scratch, 'npm-cache'), 'pack', '--json', '--ignore-scripts',
    ...(dryRun ? ['--dry-run'] : ['--pack-destination', scratch]),
  ], production.directory));
  const [result, ...extra] = Array.isArray(parsed) ? parsed : Object.values(parsed ?? {});
  const { name, version } = production.manifest.package;
  if (extra.length || result?.filename !== `${name}-${version}.tgz` || !Array.isArray(result.files)) throw new Error('Unexpected npm pack output');
  const files = result.files.map(file => file.path).sort();
  if (!isDeepStrictEqual(files, production.manifest.files.map(file => file.path.slice('package/'.length)).sort())) throw new Error('npm package differs from production build file inventory');
  verifyPackageFiles(sourceManifest(production.directory), files);
  return { filename: result.filename, files };
}

function packRelease(scratch) {
  const commit = cleanCommit(root);
  const checkSource = stage => {
    if (cleanCommit(root) !== commit) throw new Error(`Git HEAD changed during ${stage}. Retry packing from the intended source revision.`);
  };
  const source = checkoutSource(root, commit, scratch);
  const production = build(source);
  checkSource('build');
  const packed = pack(production, scratch, false);
  checkSource('pack');
  const bytes = readRegularFile(path.join(scratch, packed.filename));
  const digest = sha256(bytes);
  const location = artifactLocation(root, `.local/releases/${digest}/${packed.filename}`);
  const destination = path.dirname(location.filename);
  const releaseDirectory = trustedFile(root, '.local/releases');
  fs.mkdirSync(releaseDirectory, { recursive: true });

  const reuse = () => {
    const candidate = verifyRelease(root, location.relative);
    if (!candidate.bytes.equals(bytes)) throw new Error('Existing release bytes differ from the newly packed tarball');
    console.log(`Reusing verified tarball built from ${candidate.provenance.source.commit}.`);
    return candidate;
  };
  if (fs.lstatSync(destination, { throwIfNoEntry: false })) return reuse();

  withScratch('.pack-', temporary => {
    const staging = path.join(temporary, 'release');
    fs.mkdirSync(staging);
    const provenance = {
      schemaVersion: 1,
      package: { id: production.manifest.package.name, path: '.', ...production.manifest.package },
      artifact: { filename: packed.filename, sha256: digest, size: bytes.length },
      source: { commit, dirty: false },
      build: {
        mode: 'production', command: 'npm --ignore-scripts run build', node: process.version,
        npm: npm(['--version'], source).trim(), production: stageProductionArchive(production, source, staging),
      },
      pack: { command: 'npm pack --json --ignore-scripts', files: packed.files },
    };
    fs.writeFileSync(path.join(staging, packed.filename), bytes, { flag: 'wx' });
    fs.writeFileSync(path.join(staging, 'provenance.json'), `${JSON.stringify(provenance, null, 2)}\n`, { flag: 'wx' });
    verifySource(root, { provenance, ...verifyProductionArchive(staging, bytes, provenance) });
    checkSource('release staging');
    try {
      fs.renameSync(staging, path.dirname(artifactLocation(root, location.relative).filename));
    } catch (error) {
      if (!fs.lstatSync(destination, { throwIfNoEntry: false })) throw error;
      reuse();
    }
  }, releaseDirectory);
  return verifyRelease(root, location.relative);
}

try {
  const [action, input, ...extra] = process.argv.slice(2);
  if (action === 'check' && !input) {
    const production = build(root);
    const packed = withScratch('docio-release-', scratch => pack(production, scratch, true));
    console.log(`Release check: ${packed.filename}, ${packed.files.length} files`);
  } else if (action === 'pack' && !input || action === 'verify' && input && !extra.length) {
    const candidate = action === 'pack' ? withScratch('docio-release-', packRelease) : verifyRelease(root, input);
    console.log(JSON.stringify({ path: candidate.relative, sha256: candidate.digest, commit: candidate.provenance.source.commit }, null, 2));
  } else {
    throw new Error('Usage: npm run release -- check | pack | verify <tarball>');
  }
} catch (error) {
  console.error(error.message);
  process.exitCode = 1;
}
