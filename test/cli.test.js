import assert from 'node:assert/strict';
import test from 'node:test';
import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';

const cli = fileURLToPath(new URL('../dist/cli.js', import.meta.url));
const run = (...args) => promisify(execFile)(process.execPath, [cli, ...args]);

test('CLI gives help, package version and an actionable usage error', async () => {
  assert.match((await run('--help')).stdout, /docio doctor/);
  assert.match((await run('doctor', '--help')).stdout, /target DSH Host/);
  const manifest = JSON.parse(await readFile(new URL('../package.json', import.meta.url)));
  assert.equal((await run('--version')).stdout.trim(), manifest.version);
  await assert.rejects(run('unknown'), { code: 2 });
});
