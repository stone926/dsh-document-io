import fs from 'node:fs';
import path from 'node:path';
import { isDeepStrictEqual } from 'node:util';
import { readRegularFile, trustedFile, verifyArtifact } from './artifact.mjs';
import { run } from './command.mjs';

function git(root, args, options) {
  return run('git', args, root, options);
}

function commitAt(root, ref) {
  const commit = git(root, ['rev-parse', '--verify', '--end-of-options', `${ref}^{commit}`]).trim();
  if (!/^[a-f0-9]{40}$/.test(commit)) throw new Error('Release source must have a full Git commit SHA');
  return commit;
}

export function cleanCommit(root) {
  const commit = commitAt(root, 'HEAD');
  if (git(root, ['status', '--porcelain', '--untracked-files=all']).trim()) throw new Error('Release packing requires a clean working tree. Commit or remove source changes and retry.');
  return commit;
}

export function checkoutSource(root, commit, scratch) {
  const directory = path.join(scratch, 'source');
  fs.mkdirSync(directory);
  const files = git(root, ['ls-tree', '-r', '-z', commit]).split('\0').filter(Boolean);
  if (files.some(file => !/^100(?:644|755) blob /.test(file))) throw new Error('Release source must contain only regular committed files');
  const env = { ...process.env, GIT_INDEX_FILE: path.join(scratch, 'index') };
  git(root, ['read-tree', commit], { env });
  git(root, ['-c', 'core.autocrlf=false', 'checkout-index', '--all', `--prefix=${directory.replaceAll('\\', '/')}/`], { env });

  const nodeModules = trustedFile(root, 'node_modules');
  if (!fs.lstatSync(nodeModules, { throwIfNoEntry: false })?.isDirectory()) throw new Error('Install the locked build dependencies with npm ci before packing');
  fs.symlinkSync(nodeModules, path.join(directory, 'node_modules'), process.platform === 'win32' ? 'junction' : 'dir');
  return directory;
}

function committedFile(root, commit, relative) {
  return git(root, ['cat-file', 'blob', `${commit}:${relative}`], { encoding: null });
}

export function verifySource(root, candidate) {
  const commit = candidate.provenance.source.commit;
  if (commitAt(root, commit) !== commit) throw new Error('Release source commit does not match its Git object');
  const source = JSON.parse(committedFile(root, commit, 'package.json'));
  for (const field of ['scripts', 'devDependencies', 'docioBuild']) delete source[field];
  if (!isDeepStrictEqual(source, candidate.manifest)) throw new Error('Release package manifest differs from its committed source');
  for (const [relative, bytes] of Object.entries(candidate.locks)) {
    if (!bytes.equals(committedFile(root, commit, relative))) throw new Error(`Archived lock differs from committed source: ${relative}`);
  }
  return candidate;
}

export function verifyRelease(root, input) {
  return verifySource(root, verifyArtifact(root, input));
}

export function sourceManifest(directory) {
  return JSON.parse(readRegularFile(trustedFile(directory, 'package.json')));
}
