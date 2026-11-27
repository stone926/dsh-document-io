import test from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const runner = fileURLToPath(new URL('./audit-documents.mjs', import.meta.url));
function rejected(args, message) {
  const env = { ...process.env, DSH_HOME: 'ambient-home-must-not-select-installed-profile' };
  delete env.DSH_DOCUMENT_AUDIT_CHILD;
  delete env.npm_execpath;
  const result = spawnSync(process.execPath, [runner, '--input', '.', ...args], { encoding: 'utf8', env, windowsHide: true });
  assert.equal(result.status, 1, result.stdout + result.stderr);
  assert.match(result.stderr, message);
}

test('installed corpus audit requires explicit Host home and profile even with ambient DSH_HOME', () => {
  for (const selection of [[], ['--home', '.'], ['--profile', 'audit']]) {
    rejected(['--mode', 'installed', '--tarball', 'candidate.tgz', ...selection], /requires explicit --home and --profile/);
  }
});

test('installed corpus audit rejects the development interpreter override', () => {
  rejected(['--mode', 'installed', '--tarball', 'candidate.tgz', '--home', '.', '--profile', 'audit', '--python', '.'], /is development-only/);
});

test('installed corpus audit rejects a profile path before installing the artifact', () => {
  for (const profile of ['..', '../other', 'nested/profile', 'nested\\profile']) {
    rejected(['--mode', 'installed', '--tarball', 'candidate.tgz', '--home', '.', '--profile', profile], /one valid Host profile directory name/);
  }
});

test('development corpus audit rejects installed profile selection', () => {
  for (const selection of [['--home', '.'], ['--profile', 'audit']]) rejected(selection, /require --mode installed/);
});
