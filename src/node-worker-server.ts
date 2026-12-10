import { realpath } from 'node:fs/promises';
import { dirname, basename, isAbsolute, join, relative, sep } from 'node:path';
import { createInterface } from 'node:readline';
import { DocumentError, memoryFailure, MEMORY_EXHAUSTED } from './errors.js';
import { WORKER_PROTOCOL_VERSION } from './worker-supervisor.js';
import { withRecoveryMode, type RecoveryMode } from './recovery-policy.js';

export async function ownedPath(root: string, path: string | undefined, allowMissing: boolean): Promise<string> {
  if (!path || !isAbsolute(path)) throw new DocumentError('DOCUMENT_PROTOCOL_ERROR', 'Invalid worker path.', { stage: 'ipc' });
  const canonical = await realpath(path).catch(async (error: NodeJS.ErrnoException) => {
    if (!allowMissing || error.code !== 'ENOENT') throw error;
    return join(await realpath(dirname(path)), basename(path));
  });
  const inside = relative(root, canonical);
  if (!inside || inside === '..' || inside.startsWith('..' + sep) || isAbsolute(inside)) throw new DocumentError('DOCUMENT_PROTOCOL_ERROR', 'Invalid worker path.', { stage: 'ipc' });
  return canonical;
}

export interface WorkerFrame { id: string; protocolVersion: number; op: string; recoveryMode?: RecoveryMode }
export async function serveWorker<Request extends WorkerFrame>(name: string, run: (task: Request, root: string) => Promise<unknown>) {
  const root = await realpath(process.env.DSH_DOCUMENT_WORKER_ROOT!);
  const protocolError = () => new DocumentError('DOCUMENT_PROTOCOL_ERROR', 'Invalid ' + name + ' worker request.', { stage: 'ipc' });
  for await (const line of createInterface({ input: process.stdin, crlfDelay: Infinity })) {
    let id: string | undefined;
    try {
      if (Buffer.byteLength(line) > 65536) throw protocolError();
      const task = JSON.parse(line) as Request;
      id = task.id;
      if (!id || task.protocolVersion !== WORKER_PROTOCOL_VERSION) throw protocolError();
      if (task.recoveryMode !== undefined && task.recoveryMode !== 'strict' && task.recoveryMode !== 'heuristic') throw protocolError();
      const result = await withRecoveryMode(task.recoveryMode ?? 'strict', () => run(task, root));
      process.stdout.write(JSON.stringify({ id, protocolVersion: WORKER_PROTOCOL_VERSION, ok: true, result }) + '\n');
    } catch (error) {
      const failure = memoryFailure(error) ?? (error instanceof DocumentError ? error
        : new DocumentError('DOCUMENT_OPERATION_FAILED', name + ' worker operation failed.', { stage: 'document' }));
      process.stdout.write(JSON.stringify({ id, protocolVersion: WORKER_PROTOCOL_VERSION, ok: false,
        retireWorker: failure.reason === MEMORY_EXHAUSTED,
        error: { ...failure.details, stage: failure.stage, retryable: failure.retryable, code: failure.code, message: failure.message } }) + '\n');
      if (failure.reason === MEMORY_EXHAUSTED) return;
    }
  }
}
