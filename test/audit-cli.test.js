import test from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const runner = fileURLToPath(new URL('./audit-documents.mjs', import.meta.url));
function rejected(args, message) {
  const env = { ...process.env };
  delete env.DSH_DOCUMENT_AUDIT_CHILD;
  delete env.npm_execpath;
  const result = spawnSync(process.execPath, [runner, '--input', '.', ...args], { encoding: 'utf8', env, windowsHide: true });
  assert.equal(result.status, 1, result.stdout + result.stderr);
  assert.match(result.stderr, message);
}

test('installed corpus audit requires an explicit tarball', () => {
  rejected(['--mode', 'installed'], /requires --tarball/);
});

test('development corpus audit rejects a tarball', () => {
  rejected(['--tarball', 'candidate.tgz'], /requires --mode installed/);
});
