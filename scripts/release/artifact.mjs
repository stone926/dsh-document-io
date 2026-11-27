import fs from 'node:fs';
import path from 'node:path';
import { createHash } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import { gunzipSync } from 'node:zlib';

export const sha256 = data => createHash('sha256').update(data).digest('hex');
const digestPattern = /^[a-f0-9]{64}$/;
const semver = /^\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?(?:\+[0-9A-Za-z.-]+)?$/;

function relativeParts(relative) {
  if (typeof relative !== 'string' || !relative || relative.includes('\\') || relative.includes('\0') || relative.includes(':')) throw new Error(`Unsafe release path: ${relative}`);
  const parts = relative.split('/');
  if (parts.some(part => !part || part === '.' || part === '..')) throw new Error(`Unsafe release path: ${relative}`);
  return parts;
}

export function trustedFile(root, relative) {
  let target = fs.realpathSync(root);
  for (const part of relativeParts(relative)) {
    target = path.join(target, part);
    const info = fs.lstatSync(target, { throwIfNoEntry: false });
    if (info?.isSymbolicLink()) throw new Error(`Release path must not contain symbolic links: ${relative}`);
  }
  return target;
}

export function readRegularFile(filename) {
  if (!fs.lstatSync(filename).isFile()) throw new Error(`Expected a regular release file: ${filename}`);
  return fs.readFileSync(filename);
}

function readArtifactPackage(bytes) {
  const tar = gunzipSync(bytes, { maxOutputLength: 256 * 1024 * 1024 });
  const files = new Map();
  let extended = {};
  for (let offset = 0; offset + 512 <= tar.length && tar[offset];) {
    const header = tar.subarray(offset, offset + 512);
    const string = (start, length) => header.subarray(start, start + length).toString('utf8').replace(/\0.*$/s, '');
    const size = Number.parseInt(string(124, 12).trim(), 8) || 0;
    const checksum = Number.parseInt(string(148, 8).trim(), 8);
    const actualChecksum = header.reduce((sum, byte, index) => sum + (index >= 148 && index < 156 ? 32 : byte), 0);
    if (!Number.isSafeInteger(size) || size < 0 || offset + 512 + size > tar.length || checksum !== actualChecksum) throw new Error('Invalid release tar header');
    const body = tar.subarray(offset + 512, offset + 512 + size);
    const type = string(156, 1);
    offset += 512 + Math.ceil(size / 512) * 512;
    if (type === 'x') {
      extended = {};
      for (let cursor = 0; cursor < body.length;) {
        const space = body.indexOf(32, cursor);
        const length = Number(body.subarray(cursor, space).toString());
        if (space < cursor || !Number.isSafeInteger(length) || length <= space - cursor + 1 || cursor + length > body.length) throw new Error('Invalid release tar extended header');
        const record = body.subarray(space + 1, cursor + length - 1).toString();
        const equal = record.indexOf('=');
        extended[record.slice(0, equal)] = record.slice(equal + 1);
        cursor += length;
      }
      continue;
    }
    const prefix = string(345, 155);
    const name = extended.path ?? `${prefix ? `${prefix}/` : ''}${string(0, 100)}`;
    extended = {};
    if (type === '5') continue;
    if (type && type !== '0') throw new Error('Release archive must contain only regular package files');
    if (!name.startsWith('package/') || files.has(name.slice(8))) throw new Error(`Unsafe or duplicate release tar path: ${name}`);
    relativeParts(name);
    files.set(name.slice(8), body);
  }
  if (!files.has('package.json')) throw new Error('Release tarball has no package manifest');
  return files;
}

function archivedFile(directory, record) {
  if (typeof record?.path !== 'string' || !record.path.startsWith('build/') || !digestPattern.test(record.sha256 ?? '') || !Number.isSafeInteger(record.size) || record.size < 0) throw new Error('Invalid archived build file record');
  const bytes = readRegularFile(trustedFile(directory, record.path));
  if (bytes.length !== record.size || sha256(bytes) !== record.sha256) throw new Error(`Archived build file hash mismatch: ${record.path}`);
  return bytes;
}

export function verifyProductionArchive(directory, tarball, provenance) {
  const production = provenance.build?.production;
  if (provenance.build?.mode !== 'production' || !production) throw new Error('Missing production build archive');
  const bytes = archivedFile(directory, production.manifest);
  const archiveRoot = `build/${sha256(bytes)}`;
  if (production.manifest.path !== `${archiveRoot}/build-manifest.json`) throw new Error('Invalid production build archive path');
  const manifest = JSON.parse(bytes);
  if (manifest.schemaVersion !== 1 || manifest.mode !== 'production' || manifest.package?.name !== provenance.package.name || manifest.package?.version !== provenance.package.version) throw new Error('Invalid archived production manifest');
  const records = production.archives;
  if (!Array.isArray(records)) throw new Error('Missing archived build files');
  const evidence = new Map();
  for (const record of records) {
    const data = archivedFile(directory, record);
    if (evidence.has(record.path)) throw new Error('Duplicate archived build file');
    evidence.set(record.path, { ...record, data });
  }
  if (!Array.isArray(manifest.sourceMaps) || !Array.isArray(manifest.audits)) throw new Error('Missing production build evidence');
  for (const record of [...manifest.sourceMaps, ...manifest.audits]) {
    const stored = evidence.get(`${archiveRoot}/${record.path}`);
    if (!stored || stored.sha256 !== record.sha256 || stored.size !== record.size) throw new Error(`Missing archived build evidence: ${record.path}`);
  }
  const locks = {};
  for (const lock of ['package-lock.json', 'worker/uv.lock']) {
    const stored = evidence.get(`${archiveRoot}/locks/${lock}`);
    if (!stored || stored.sha256 !== manifest.locks?.[lock]) throw new Error(`Missing archived build lock: ${lock}`);
    locks[lock] = stored.data;
  }
  if (evidence.size !== manifest.sourceMaps.length + manifest.audits.length + Object.keys(locks).length) throw new Error('Archived files differ from production evidence inventory');
  const files = readArtifactPackage(tarball);
  if (!Array.isArray(manifest.files) || files.size !== manifest.files.length) throw new Error('Release tarball differs from build file inventory');
  const seen = new Set();
  for (const record of manifest.files) {
    const bytes = typeof record.path === 'string' && record.path.startsWith('package/') && files.get(record.path.slice(8));
    if (seen.has(record.path) || !bytes || bytes.length !== record.size || sha256(bytes) !== record.sha256) throw new Error(`Release tarball build file hash mismatch: ${record.path}`);
    seen.add(record.path);
  }
  const packageManifest = JSON.parse(files.get('package.json'));
  const { name, version } = provenance.package;
  if (packageManifest.name !== name || packageManifest.version !== version) throw new Error('Release tarball package identity differs from provenance');
  if (!isDeepStrictEqual([...files.keys()].sort(), provenance.pack?.files)) throw new Error('Release tarball differs from provenance file inventory');
  verifyPackageFiles(packageManifest, files.keys());
  return { buildManifest: manifest, manifest: packageManifest, locks };
}

export function verifyPackageFiles(manifest, files) {
  if (!semver.test(manifest.version ?? '') || manifest.scripts || manifest.devDependencies || manifest.docioBuild || manifest.private) throw new Error('Invalid production package metadata');
  for (const group of ['dependencies', 'peerDependencies', 'optionalDependencies']) {
    for (const [name, spec] of Object.entries(manifest[group] ?? {})) {
      if (typeof spec !== 'string' || /^(?:file:|link:|workspace:|git\+file:|\.?\.?[/\\]|[a-z]:[/\\])/i.test(spec)) throw new Error(`Local dependency reference: ${name}=${spec}`);
    }
  }
  const available = new Set(files);
  const entries = ['package.json', manifest.main, manifest.types, ...Object.values(manifest.bin ?? {})];
  const collect = value => {
    if (typeof value === 'string') entries.push(value);
    else if (value && typeof value === 'object') Object.values(value).forEach(collect);
  };
  collect(manifest.exports);
  collect(manifest.dsh?.bundle);
  for (const entry of entries) {
    const filename = relativeParts(entry?.replace(/^\.\//, '')).join('/');
    if (!available.has(filename)) throw new Error(`npm package omits ${entry}`);
  }
  for (const filename of available) {
    if (relativeParts(filename).some(part => part === '.local' || part === 'node_modules')) throw new Error(`Private file in release package: ${filename}`);
  }
}

export function artifactLocation(root, input) {
  const relative = path.relative(root, path.resolve(root, input)).split(path.sep).join('/');
  const match = /^\.local\/releases\/([a-f0-9]{64})\/([a-zA-Z0-9][a-zA-Z0-9._-]*\.tgz)$/.exec(relative ?? '');
  if (!match) throw new Error('Unsafe release artifact path: expected .local/releases/<sha256>/<package>.tgz');
  return { filename: trustedFile(root, relative), relative, digest: match[1], basename: match[2] };
}

export function verifyArtifact(root, input) {
  const { filename, relative, digest, basename } = artifactLocation(root, input);
  const bytes = readRegularFile(filename);
  if (sha256(bytes) !== digest) throw new Error('Release artifact SHA-256 mismatch; artifact was modified');
  const directory = path.dirname(filename);
  const provenance = JSON.parse(readRegularFile(trustedFile(directory, 'provenance.json')));
  if (provenance.schemaVersion !== 1 || provenance.artifact?.sha256 !== digest || provenance.artifact?.filename !== basename || provenance.artifact?.size !== bytes.length) throw new Error('Invalid release artifact provenance');
  const { name, version, id, path: packagePath } = provenance.package ?? {};
  if (name !== 'dsh-document-io' || id !== name || packagePath !== '.' || !semver.test(version ?? '') || basename !== `${name}-${version}.tgz`) throw new Error('Invalid release artifact package identity');
  if (!/^[a-f0-9]{40}$/.test(provenance.source?.commit ?? '') || provenance.source.dirty !== false) throw new Error('Stable release artifacts require clean, committed source provenance');
  return { filename, relative, digest, bytes, provenance, ...verifyProductionArchive(directory, bytes, provenance) };
}
