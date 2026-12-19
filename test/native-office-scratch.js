import { mkdir, mkdtemp, realpath } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import test from 'node:test';
import { removeTemporaryWorkspace } from './workspace-temporary.js';

const tempVariables = ['TMPDIR', 'TEMP', 'TMP'];
const accessCodes = new Set(['EACCES', 'EPERM', 'EROFS', 'DOCUMENT_STORAGE_UNAVAILABLE']);
const accessMessage = /\b(?:0x507|office-store-io-access-failed|permission denied|access is denied)\b/i;

function hasScratchAccessError(error) {
  const seen = new Set();
  for (let cause = error; cause && !seen.has(cause); cause = cause.cause) {
    seen.add(cause);
    if (accessCodes.has(cause.code) || accessMessage.test(`${cause.message ?? ''}\n${cause.stderr ?? ''}`)) {
      return true;
    }
  }
  return false;
}

function scratchError(path, cause) {
  const location = `Native Office test could not use scratch storage at ${JSON.stringify(path)}.`;
  const configuration = 'Set DSH_DOCUMENT_TEST_TEMP_ROOT to a private directory writable by Node and the Office engine.';
  const windows = process.platform === 'win32'
    ? ' On Windows, run the test from a normal Medium-integrity terminal and use an Office engine installation accessible from that terminal.'
    : '';
  // The Node 22 TAP reporter prints the top-level message without Error.cause.
  const detail = cause instanceof Error && cause.message ? ` ${cause.message}` : '';
  return new Error(`${location}${detail} ${configuration}${windows}`, { cause });
}

export function nativeOfficeTest(name, options, run) {
  return test(name, options, async t => {
    const base = resolve(process.env.DSH_DOCUMENT_TEST_TEMP_ROOT || tmpdir());
    let root;
    try {
      await mkdir(base, { recursive: true, mode: 0o700 });
      root = await mkdtemp(join(await realpath(base), 'docio-office-test-'));
    } catch (error) {
      throw scratchError(base, error);
    }

    const previous = tempVariables.map(key => [key, process.env[key]]);
    for (const key of tempVariables) process.env[key] = root;
    try {
      await run(t, root);
    } catch (error) {
      if (hasScratchAccessError(error)) throw scratchError(root, error);
      throw error;
    } finally {
      t.after(async () => {
        for (const [key, value] of previous) {
          if (value === undefined) delete process.env[key];
          else process.env[key] = value;
        }
        await removeTemporaryWorkspace(root);
      });
    }
  });
}
