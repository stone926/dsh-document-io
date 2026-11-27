import { execFileSync } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, realpathSync, rmSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';

export function run(command, args, cwd, options = {}) {
  try {
    return execFileSync(command, args, {
      cwd, encoding: 'utf8', windowsHide: true, maxBuffer: 32 * 1024 * 1024,
      stdio: ['ignore', 'pipe', 'pipe'], ...options,
    });
  } catch (error) {
    const details = [error.stdout, error.stderr].filter(Boolean).map(output => output.toString().trim()).filter(Boolean);
    throw new Error(`${path.basename(command)} ${args[0] ?? ''} failed: ${details.join('\n') || error.message}`, { cause: error });
  }
}

export function npm(args, cwd) {
  const cli = process.env.npm_execpath;
  if (cli && /npm-cli\.(?:js|cjs)$/.test(cli) && existsSync(cli)) return run(process.execPath, [cli, ...args], cwd);
  if (process.platform === 'win32') throw new Error('Run the release command through npm run release');
  return run('npm', args, cwd);
}

export function pnpm(args, cwd) {
  const options = { env: { ...process.env, NODE_PATH: '' } };
  if (process.platform !== 'win32') return run('pnpm', args, cwd, options);
  const executable = run('where.exe', ['pnpm'], cwd).trim().split(/\r?\n/).find(candidate => /\.(?:exe|cmd)$/i.test(candidate));
  if (!executable) throw new Error('pnpm.exe or pnpm.cmd must be on PATH');
  if (/\.exe$/i.test(executable)) return run(executable, args, cwd, options);
  const shim = readFileSync(executable, 'utf8');
  const binary = shim.match(/"%~dp0([^"\r\n]+\.exe)"/i)?.[1];
  const script = shim.match(/"%(?:dp0%|~dp0)\\([^"\r\n]+\.(?:c?js|mjs))"/i)?.[1];
  if (binary) return run(path.resolve(path.dirname(executable), binary.replace(/^[\\/]+/, '')), args, cwd, options);
  if (script) return run(process.execPath, [path.resolve(path.dirname(executable), script), ...args], cwd, options);
  const quote = value => `'${value.replaceAll("'", "''")}'`;
  const command = `& ${[executable, ...args].map(quote).join(' ')}; exit $LASTEXITCODE`;
  return run('powershell.exe', ['-NoLogo', '-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(command, 'utf16le').toString('base64')], cwd, options);
}

export function withScratch(prefix, callback, base = realpathSync(os.tmpdir())) {
  const parent = realpathSync(base);
  const directory = mkdtempSync(path.join(parent, prefix));
  try {
    return callback(directory);
  } finally {
    const actual = realpathSync(directory);
    if (path.relative(directory, actual) || path.dirname(actual) !== parent || !path.basename(actual).startsWith(prefix)) throw new Error('Refusing unsafe temporary directory cleanup');
    rmSync(actual, { recursive: true, force: true });
  }
}
