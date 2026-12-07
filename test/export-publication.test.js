import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdtemp, readFile, readdir, rename, rm, utimes, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Context } from '@deepseek-ai/cordis';
import { FsError } from '@deepseek-ai/dsh-fs';
import { HarnessError } from '@deepseek-ai/dsh-llm';
import { HostDocumentError } from '../dist/host/errors.js';
import { LocalFileSystem } from '@deepseek-ai/dsh-fs-local';
import { publishExport } from '../dist/host/export-publisher.js';

async function fixture(t, data) {
  const workspace = await mkdtemp(join(tmpdir(), 'docio-publication-'));
  const host = new Context();
  const fs = new LocalFileSystem(host, LocalFileSystem.Config({ cwd: workspace }));
  t.after(async () => {
    await host.fiber.dispose();
    await rm(workspace, { recursive: true, force: true });
  });
  const outputDir = join(workspace, 'export');
  const ctx = {
    fs: new Proxy(fs, {
      get(provider, property) {
        if (property === 'constructor') return provider.constructor;
        if (property === 'withLock') return undefined;
        const value = Reflect.get(provider, property);
        return typeof value === 'function' ? value.bind(provider) : value;
      },
    }),
    emit() {},
    waterfall() {},
  };
  const options = {
    source: { path: 'input.pdf' },
    workspace,
    outputPlan: {
      kind: 'directory',
      rawOutput: outputDir,
      assets: { enabled: false },
      evidence: { enabled: true },
      preferDirectoryWhenManaged: false,
    },
    assertFresh() {},
    prepared: {
      format: 'png',
      category: 'render',
      main: 'page.png',
      defaultFileName: 'page.png',
      source: { displayPath: 'input.pdf', format: 'pdf', mount: 'input.pdf', locationKind: 'rendered-page' },
      mainFiles: [{ name: 'page.png', data, encoding: 'binary' }],
      assetFiles: [],
      assetRecords: [],
      evidenceFiles: [],
      alerts: [],
      selection: 'page 1',
      representation: 'page image',
      coverage: { selectedProcessingComplete: true, projectionComplete: true, assets: 'not-applicable', semanticQuality: 'not-verified' },
    },
  };
  return { ctx, fs, options, outputDir, save: () => publishExport(ctx, {}, options) };
}

test('binary publication through the public local filesystem preserves exact bytes', async t => {
  const data = Buffer.from([0, 255, 128, 13, 10]);
  const { save, outputDir } = await fixture(t, data);
  const result = await save();
  assert.equal(result.status, 'complete');
  assert.deepEqual(await readFile(join(outputDir, 'page.png')), data);
  assert.deepEqual((await readdir(outputDir)).sort(), ['evidence', 'page.png']);
  assert.deepEqual(await readdir(join(outputDir, 'evidence')), ['manifest.json']);
});

test('a competing guarded text create keeps its file even when its bytes equal the proposed binary', async t => {
  const data = Buffer.from('same bytes');
  const { ctx, fs, save, outputDir } = await fixture(t, data);
  ctx.waterfall = async (_event, target) => {
    await fs.writeText(target, data.toString(), { kind: 'createIfAbsent' });
    return { kind: 'createIfAbsent' };
  };
  await assert.rejects(save(), { code: 'FS_NOT_OBSERVED' });
  assert.deepEqual(await readdir(outputDir), ['page.png']);
  assert.deepEqual(await readFile(join(outputDir, 'page.png')), data);
});

test('a competing guarded create of a text payload also keeps its file', async t => {
  const data = Buffer.from('text payload');
  const { ctx, fs, options, save, outputDir } = await fixture(t, data);
  options.prepared.mainFiles[0].encoding = 'utf8';
  ctx.waterfall = async (_event, target) => {
    await fs.writeText(target, data.toString(), { kind: 'createIfAbsent' });
    return { kind: 'createIfAbsent' };
  };
  await assert.rejects(save(), { code: 'FS_NOT_OBSERVED' });
  assert.deepEqual(await readdir(outputDir), ['page.png']);
  assert.deepEqual(await readFile(join(outputDir, 'page.png')), data);
});

test('rollback preserves a concurrent replacement with identical bytes', async t => {
  const data = Buffer.from('identical replacement');
  const { ctx, save, outputDir } = await fixture(t, data);
  ctx.waterfall = async (_event, target) => {
    if (target.displayPath.endsWith('manifest.json')) {
      const path = join(outputDir, 'page.png');
      const replacement = join(outputDir, 'replacement');
      await writeFile(replacement, data);
      await rename(replacement, path);
      throw new Error('stop before commit');
    }
    return { kind: 'createIfAbsent' };
  };
  await assert.rejects(save(), /stop before commit/);
  assert.deepEqual(await readdir(outputDir), ['page.png']);
  assert.deepEqual(await readFile(join(outputDir, 'page.png')), data);
});

test('rollback preserves a published file observed at a later writer version', async t => {
  const data = Buffer.from('retained by another writer');
  const { ctx, save, outputDir } = await fixture(t, data);
  ctx.waterfall = async (_event, target) => {
    if (target.displayPath.endsWith('manifest.json')) {
      const path = join(outputDir, 'page.png');
      await writeFile(path, data);
      await utimes(path, 1000000000, 1000000000);
      throw new Error('stop after concurrent write');
    }
    return { kind: 'createIfAbsent' };
  };
  await assert.rejects(save(), /stop after concurrent write/);
  assert.deepEqual(await readFile(join(outputDir, 'page.png')), data);
});

test('a post-publication observer failure rolls back the owned binary and uncommitted directory', async t => {
  const { ctx, save, outputDir } = await fixture(t, Buffer.from([0, 255]));
  ctx.emit = (_event, target, observed) => {
    if (target.displayPath.endsWith('page.png') && observed.kind === 'present') throw new Error('observer failed');
  };
  await assert.rejects(save(), /observer failed/);
  await assert.rejects(readdir(outputDir), { code: 'ENOENT' });
});

test('export exposes validation, capability, policy and filesystem errors through their own contracts', async t => {
  const { ctx, options, fs } = await fixture(t, Buffer.from([1]));
  await assert.rejects(publishExport(ctx, {}, { ...options, workspace: '' }), error =>
    error instanceof HostDocumentError && error.code === 'INVALID_ARGS');
  await assert.rejects(publishExport({ ...ctx, fs: { resolve: async p => ({ targetKey: p, displayPath: p }), contains: () => false, stat: async () => undefined } }, {}, options), error =>
    error instanceof HostDocumentError && error.code === 'DOCUMENT_BACKEND_UNAVAILABLE');
  Object.defineProperty(fs, 'sandboxMode', { value: 'workspace-write' });
  await assert.rejects(publishExport(ctx, {}, options), error =>
    error instanceof HarnessError && !(error instanceof FsError) && error.code === 'FS_SANDBOX_UNAVAILABLE');
  await assert.rejects(publishExport({ ...ctx, get: () => ({ resolve: () => ({ mode: 'read-only' }) }) }, {}, options), error =>
    error instanceof FsError && error.code === 'FS_SANDBOX_DENIED');
});
