import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Context, Service } from '@deepseek-ai/cordis';
import { LocalAttachmentStore } from '@deepseek-ai/dsh-attachment-local';
import { FsError } from '@deepseek-ai/dsh-fs';
import { LocalFileSystem } from '@deepseek-ai/dsh-fs-local';
import { apply as applyObservations } from '@deepseek-ai/dsh-fs-observation-policy';
import { createScope } from '@deepseek-ai/dsh-scope';
import { SystemPrompt } from '@deepseek-ai/dsh-system-prompt';
import { apply as applyNativeExecutor } from '@deepseek-ai/dsh-tool-executor-native';
import { apply as applyFs, Config as FsConfig } from '@deepseek-ai/dsh-tool-fs';
import { apply as applyEditor } from '@deepseek-ai/dsh-tool-str-replace-editor';
import { ToolRuntime, validateJsonSchemaValue } from '@deepseek-ai/dsh-tools';
import { PDFDocument, StandardFonts } from '@cantoo/pdf-lib';
import { errorV5Schema } from '../dist/contracts.js';
import { mountAdapters } from '../dist/host/mount.js';
import { resolveSource } from '../dist/host/source.js';
import { OfficeHost } from '../dist/office-host.js';
import { WorkspaceServices } from '../dist/workspace-services.js';

async function makePdf(lines) {
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);
  for (const text of lines) {
    const page = doc.addPage([360, 200]);
    page.drawText(text, { x: 24, y: 120, size: 16, font });
  }
  return Buffer.from(await doc.save());
}

async function createHost(t, { modalities = ['text', 'image'], provider, subagents } = {}) {
  const directory = await mkdtemp(join(tmpdir(), 'dsh-fast-path-'));
  const ctx = new Context();
  const service = new WorkspaceServices({}, { getOfficeProvider: () => provider });
  t.after(async () => {
    await ctx.fiber.dispose();
    await service.close();
    await rm(directory, { recursive: true, force: true });
  });
  new SystemPrompt(ctx, {});
  new ToolRuntime(ctx);
  applyNativeExecutor(ctx);
  const fs = new LocalFileSystem(ctx, LocalFileSystem.Config({ cwd: directory }));
  new LocalAttachmentStore(ctx, LocalAttachmentStore.Config({ dshHome: directory }));
  const llm = new Service(ctx, 'llm');
  llm.resolveModelInfo = async () => ({ inputModalities: modalities });
  if (subagents) {
    const sub = new Service(ctx, 'subagents');
    sub.rootOf = subagents.rootOf;
  }
  const agents = new Service(ctx, 'agents');
  const live = [];
  agents.list = () => [...live];
  const presetKey = {};
  const workingDirectory = new Service(ctx, 'workingDirectory');
  workingDirectory.ensure = async agent => agent.session.header.cwd;
  workingDirectory.get = session => session.header.cwd;
  const preset = createScope(ctx, presetKey);
  preset.ctx.inject(['workingDirectory'], toolCtx => {
    applyFs(toolCtx, FsConfig({}));
    applyEditor(toolCtx, {});
  });
  applyObservations(ctx);
  await ctx.fiber.await();
  const owner = ctx.plugin({ name: 'fast-path-owner', apply(pluginCtx) { mountAdapters(pluginCtx, service, {}); } });
  await owner.await();
  const agent = {
    session: {
      id: 'session-child',
      header: { id: 'session-child', cwd: directory },
      requestHeader: () => ({ config: { provider: 'test', model: 'text-only-or-vision' } }),
    },
    options: {},
  };
  agent.ctx = createScope(ctx, agent, { parent: presetKey }).ctx;
  live.push(agent);
  await ctx.serial('agent/created', { agent });
  let id = 0;
  const call = async (name, arguments_) => {
    const batch = await ctx.tools.execute({
      calls: [{ type: 'tool-call', id: `fp-${++id}`, name, arguments: JSON.stringify(arguments_) }],
      signal: new AbortController().signal,
      agent,
    });
    return batch.results[0].result;
  };
  return { ctx, fs, directory, agent, call, service };
}

test('non-vision route fails with MODEL_DOES_NOT_SUPPORT_IMAGES and valid capability diagnostic', async t => {
  const h = await createHost(t, { modalities: ['text'] });
  await writeFile(join(h.directory, 'sample.pdf'), await makePdf(['Hello']));

  for (const [tool, args] of [
    ['read', { file_path: 'sample.pdf', view: 'image', pages: '1' }],
    ['read_image', { file_path: 'sample.pdf', pages: '1' }],
  ]) {
    const res = await h.call(tool, args);
    assert.equal(res.isError, true);
    assert.equal(res.error.info.code, 'MODEL_DOES_NOT_SUPPORT_IMAGES');
    assert.match(res.error.message, /does not accept images/);
  }

  const readTool = h.ctx.tools.get('read', h.agent);
  await assert.rejects(
    readTool.execute({ file_path: 'sample.pdf', view: 'image', pages: '1' }, { agent: h.agent, signal: new AbortController().signal }),
    error => {
      assert.equal(error.code, 'MODEL_DOES_NOT_SUPPORT_IMAGES');
      assert.equal(error.diagnosticDTO.category, 'capability');
      assert.equal(error.diagnosticDTO.reason, 'model-does-not-support-images');
      assert.deepEqual(validateJsonSchemaValue(errorV5Schema, error.diagnosticDTO), []);
      return true;
    },
  );
});

test('presentCall, isConcurrencySafe, cross-tool argument guidance, and unavailable anti-substitution hints work cleanly', async t => {
  const h = await createHost(t);
  const readTool = h.ctx.tools.get('read', h.agent);
  const imageTool = h.ctx.tools.get('read_image', h.agent);
  const exportTool = h.ctx.tools.get('export', h.agent);

  assert.equal(readTool.isConcurrencySafe({ file_path: 'a.pdf', view: 'image', pages: '1-3', dpi: 96 }), true);
  assert.equal(readTool.isConcurrencySafe({ file_path: 'a.xlsx', sheet: 'Q1', range: 'A1:D10' }), true);
  assert.equal(readTool.isConcurrencySafe({}), false);
  assert.equal(imageTool.isConcurrencySafe({ file_path: 'a.xlsx', sheet: 'Q1', dpi: 144 }), true);
  assert.equal(imageTool.isConcurrencySafe({}), false);
  assert.equal(exportTool.isConcurrencySafe({ file_path: 'a.xlsx', format: 'pdf' }), false);

  assert.equal(readTool.presentCall({ file_path: 'a.pdf', view: 'image', pages: '1-3', dpi: 96 }).title, 'Render a.pdf (pages 1-3, 96 DPI)');
  assert.equal(readTool.presentCall({ file_path: 'a.pdf', view: 'outline' }).title, 'Outline a.pdf');
  assert.equal(readTool.presentCall({ file_path: 'a.pdf', pattern: 'revenue' }).title, 'Search a.pdf for "revenue"');
  assert.equal(readTool.presentCall({ file_path: 'a.xlsx', sheet: 'Q1', range: 'A1:D10' }).title, 'Read a.xlsx (sheet "Q1" A1:D10)');
  assert.equal(imageTool.presentCall({ file_path: 'a.xlsx', sheet: 'Q1', dpi: 144 }).title, 'Render a.xlsx (sheet "Q1", 144 DPI)');
  assert.equal(exportTool.presentCall({ file_path: 'a.xlsx', format: 'pdf', recalculate: true }).title, 'Export a.xlsx as pdf (recalculated)');

  await writeFile(join(h.directory, 'a.pdf'), await makePdf(['Alpha']));
  for (const [args, expected] of [
    [{ file_path: 'a.pdf', view: 'image' }, /applies only to read/],
    [{ file_path: 'a.pdf', offset: 1 }, /applies only to read/],
    [{ file_path: 'a.pdf', format: 'pdf' }, /applies only to export/],
    [{ file_path: 'a.pdf', page: 1 }, /use pages/],
  ]) {
    const res = await h.call('read_image', args);
    assert.equal(res.isError, true);
    assert.equal(res.error.info.code, 'INVALID_ARGS');
    assert.match(res.error.message, expected);
  }

  const missingHost = new OfficeHost(() => undefined);
  await assert.rejects(
    missingHost.bind('convertTo'),
    error => error.code === 'DOCUMENT_BACKEND_UNAVAILABLE'
      && /do not substitute system soffice, npx, or another converter/.test(error.message),
  );
});

test('subagent rootOf owns OfficeKit output store files and falls back on UNAUTHORIZED', async t => {
  const h = await createHost(t, {
    subagents: {
      rootOf: () => ({ session: { id: 'session-root-tree' } }),
    },
  });
  await writeFile(join(h.directory, 'a.pdf'), await makePdf(['Owned']));
  const { source } = await resolveSource(h.ctx, { agent: h.agent, signal: new AbortController().signal }, 'a.pdf', 1024 * 1024);
  assert.equal(source.scope, 'session-child');
  assert.equal(source.outputOwner, 'session-root-tree');
  const officeHost = new OfficeHost(() => undefined);
  assert.equal(officeHost.outputOwner(source), 'session-root-tree');

  const hFallback = await createHost(t, {
    subagents: {
      rootOf: () => {
        const error = new Error('disposed root');
        error.code = 'UNAUTHORIZED';
        throw error;
      },
    },
  });
  await writeFile(join(hFallback.directory, 'a.pdf'), await makePdf(['Fallback']));
  const resolved = await resolveSource(hFallback.ctx, { agent: hFallback.agent, signal: new AbortController().signal }, 'a.pdf', 1024 * 1024);
  assert.equal(resolved.source.outputOwner, 'session-child');
  assert.equal(officeHost.outputOwner(resolved.source), 'session-child');
});

test('one-byte auth fast path avoids redundant snapshots on warm reads while enforcing live read access and version checks', async t => {
  const h = await createHost(t);
  const filePath = join(h.directory, 'report.pdf');
  const v1Pdf = await makePdf(['Alpha section one', 'Beta section two', 'Gamma section three']);
  await writeFile(filePath, v1Pdf);

  const readRanges = [];
  let denyReads = false;
  let mutateDuringProbe = false;
  const originalReadByteRange = h.fs.readByteRange.bind(h.fs);
  h.fs.readByteRange = async (target, range, signal) => {
    readRanges.push({ offset: range.offset, length: range.length });
    if (denyReads) {
      throw new FsError(`cannot read "${target.displayPath}": permission denied`, 'FS_SANDBOX_DENIED');
    }
    const bytes = await originalReadByteRange(target, range, signal);
    if (mutateDuringProbe) {
      mutateDuringProbe = false;
      await writeFile(filePath, await makePdf(['Mutated mid-probe']));
    }
    return bytes;
  };

  const first = await h.call('read', { file_path: 'report.pdf', limit: 2 });
  assert.equal(first.isError, false, JSON.stringify(first.error));
  assert.ok(readRanges.some(entry => entry.length > 1));

  const workspaceService = h.service.forWorkspace(h.directory);
  let snapshotCalls = 0;
  const originalSnapshot = workspaceService.snapshot.bind(workspaceService);
  workspaceService.snapshot = async (...args) => {
    snapshotCalls += 1;
    return originalSnapshot(...args);
  };

  readRanges.length = 0;
  const continued = await h.call('read', { file_path: first.value.window.next.file_path, offset: first.value.window.next.offset, limit: 2 });
  assert.equal(continued.isError, false, JSON.stringify(continued.error));
  assert.equal(snapshotCalls, 0);
  assert.deepEqual(readRanges, [{ offset: 0, length: 1 }]);

  readRanges.length = 0;
  const outline = await h.call('read', { file_path: 'report.pdf', view: 'outline' });
  assert.equal(outline.isError, false, JSON.stringify(outline.error));
  assert.equal(snapshotCalls, 0);
  assert.deepEqual(readRanges, [{ offset: 0, length: 1 }]);

  readRanges.length = 0;
  const search = await h.call('read', { file_path: 'report.pdf', pattern: 'Gamma' });
  assert.equal(search.isError, false, JSON.stringify(search.error));
  assert.equal(snapshotCalls, 0);
  assert.deepEqual(readRanges, [{ offset: 0, length: 1 }]);

  denyReads = true;
  const deniedNative = await h.call('read', { file_path: 'report.pdf' });
  assert.equal(deniedNative.isError, true);
  assert.equal(deniedNative.error.info.code, 'FS_SANDBOX_DENIED');
  const deniedUri = await h.call('read', { file_path: first.value.resourceUri, offset: 2 });
  assert.equal(deniedUri.isError, true);
  assert.equal(deniedUri.error.info.code, 'FS_SANDBOX_DENIED');
  denyReads = false;

  mutateDuringProbe = true;
  const midProbe = await h.call('read', { file_path: 'report.pdf', offset: 2 });
  assert.equal(midProbe.isError, true);
  assert.equal(midProbe.error.info.code, 'DOCUMENT_SOURCE_CHANGED');

  readRanges.length = 0;
  snapshotCalls = 0;
  const v2 = await h.call('read', { file_path: 'report.pdf' });
  assert.equal(v2.isError, false, JSON.stringify(v2.error));
  assert.equal(v2.value.sourceChanged, true);
  assert.equal(v2.value.source.version, 2);
  assert.ok(snapshotCalls >= 1);
  assert.ok(v2.value.lines.some(line => line.text.includes('Mutated mid-probe')));

  readRanges.length = 0;
  snapshotCalls = 0;
  const archived = await h.call('read', { file_path: 'docio://report.pdf/versions/1/reading.txt' });
  assert.equal(archived.isError, false, JSON.stringify(archived.error));
  assert.equal(snapshotCalls, 0);
  assert.deepEqual(readRanges, [{ offset: 0, length: 1 }]);
  assert.ok(archived.value.lines.some(line => line.text.includes('Alpha section one')));
});
