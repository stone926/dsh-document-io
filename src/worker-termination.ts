import { spawn, type ChildProcess } from 'node:child_process';
import { once } from 'node:events';
import { setTimeout as delay } from 'node:timers/promises';
import { DocumentError } from './errors.js';

const EXIT_TIMEOUT_MS = 10_000;

function exited(child: ChildProcess): boolean {
  return child.exitCode !== null || child.signalCode !== null;
}

async function terminateWindowsTree(child: ChildProcess, pid: number) {
  const killer = spawn('taskkill.exe', ['/PID', String(pid), '/T', '/F'], {
    windowsHide: true, stdio: 'ignore', timeout: 5000,
  });
  const [code] = await once(killer, 'exit').catch(() => [null]);
  if (code !== 0 && !exited(child)) child.kill();
}

function processGroupExists(pid: number): boolean {
  try {
    process.kill(-pid, 0);
    return true;
  } catch (error) {
    const code = (error as NodeJS.ErrnoException).code;
    if (code === 'ESRCH') return false;
    // macOS can deny a signal-0 probe during teardown. Keep waiting for ESRCH
    // under the same deadline; permission errors sending SIGKILL still fail.
    if (code === 'EPERM') return true;
    throw error;
  }
}

export async function terminateWorker(child: ChildProcess, windowsProcessTree = true): Promise<void> {
  const { pid } = child;
  if (!pid) return;
  try {
    if (process.platform === 'win32') {
      if (exited(child)) return;
      if (windowsProcessTree) await terminateWindowsTree(child, pid);
      else child.kill();
    } else {
      // The detached worker leads its own group. Descendants can outlive the leader's exit event.
      try { process.kill(-pid, 'SIGKILL'); }
      catch (error) {
        if ((error as NodeJS.ErrnoException).code !== 'ESRCH') throw error;
        if (!exited(child)) child.kill('SIGKILL');
      }
    }
    const signal = AbortSignal.timeout(EXIT_TIMEOUT_MS);
    if (!exited(child)) await once(child, 'exit', { signal });
    if (process.platform !== 'win32') {
      while (processGroupExists(pid)) await delay(10, undefined, { signal });
    }
  } catch (cause) {
    const failure = new DocumentError('DOCUMENT_PROCESS_CLEANUP_FAILED',
      'Owned worker did not exit after termination; its private artifacts were retained for cleanup.');
    Object.defineProperty(failure, 'cause', { value: cause });
    throw failure;
  }
}
