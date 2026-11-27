import { resolve, join, isAbsolute } from 'node:path';
import { mkdir, lstat, realpath } from 'node:fs/promises';
import { DocumentError } from './errors.js';

export function workspacePaths(workspace: string) {
  if (typeof workspace !== 'string' || !isAbsolute(workspace)) {
    throw new DocumentError('DOCUMENT_WORKSPACE_REQUIRED', 'Document tools require an absolute workspace from the calling DSH session.');
  }
  const root = join(resolve(workspace), '.agents', 'docio');
  return { root, cache: join(root, 'cache'), exports: join(root, 'export') };
}

export async function prepareWorkspaceCache(workspace: string, namespace: string) {
  workspacePaths(workspace);
  await mkdir(workspace, { recursive: true, mode: 0o700 });
  let directory = workspace;
  for (const part of ['.agents', 'docio', 'cache']) {
    directory = join(directory, part);
    await mkdir(directory, { mode: 0o700 }).catch(error => { if (!(error instanceof Error && 'code' in error && error.code === 'EEXIST')) throw error; });
    const info = await lstat(directory);
    if (info.isSymbolicLink() || !info.isDirectory()) throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Workspace document cache must contain only real directories.');
  }
  const expected = join(await realpath(workspace), '.agents', 'docio', 'cache');
  const canonical = (value: string) => process.platform === 'win32' ? resolve(value).toLowerCase() : resolve(value);
  if (canonical(await realpath(directory)) !== canonical(expected)) throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Workspace document cache escaped its workspace.');
  await mkdir(namespace, { mode: 0o700 });
  await mkdir(join(namespace, 'jobs'), { mode: 0o700 });
}
