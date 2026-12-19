import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

export function workspaceTemporary(prefix) {
  return mkdtemp(join(tmpdir(), prefix));
}

export function removeTemporaryWorkspace(directory) {
  // Windows can report ENOTEMPTY while a child directory is pending deletion.
  return rm(directory, { recursive: true, force: true, maxRetries: 3 });
}
