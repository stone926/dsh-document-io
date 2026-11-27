import { spawnSync } from 'node:child_process';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const python = process.env.DSH_DOCUMENT_PYTHON;
const result = spawnSync(python || 'uv', python ? ['-m', 'pytest', 'worker/tests', '-q'] : ['run', '--project', 'worker', '--frozen', '--group', 'dev', 'python', '-m', 'pytest', 'worker/tests', '-q'], { cwd: root, stdio: 'inherit', windowsHide: true });
if (result.error) throw result.error;
process.exitCode = result.status ?? 1;
