import assert from 'node:assert/strict';
import test from 'node:test';
import { writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { FsError } from '@deepseek-ai/dsh-fs';
import { validateJsonSchemaValue } from '@deepseek-ai/dsh-tools';
import { errorSchema } from '../dist/contracts.js';
import { resolveSource } from '../dist/host/source.js';
import { OfficeHost } from '../dist/office/office-host.js';
import { hostHarness, makePdf, makePptx, makeXlsx } from './host-document-fixture.js';

const createHost = (t, options = {}) => hostHarness(t, { sessionId: 'session-child', prefix: 'dsh-fast-path-', ...options });

test('non-vision route fails with MODEL_DOES_NOT_SUPPORT_IMAGES and valid capability diagnostic', async t => {
  const h = await createHost(t, { modalities: ['text'] });
  await writeFile(join(h.directory, 'sample.pdf'), await makePdf(['Hello']));

  const res = await h.call('read_image', { file_path: 'sample.pdf', pages: '1' });
  assert.equal(res.isError, true);
  assert.equal(res.error.info.code, 'MODEL_DOES_NOT_SUPPORT_IMAGES');
  assert.match(res.error.message, /does not accept images/);

  const imageTool = h.ctx.tools.get('read_image', h.agent);
  await assert.rejects(
    imageTool.execute({ file_path: 'sample.pdf', pages: '1' }, { agent: h.agent, signal: new AbortController().signal }),
    error => {
      assert.equal(error.code, 'MODEL_DOES_NOT_SUPPORT_IMAGES');
      assert.equal(error.diagnosticDTO.category, 'capability');
      assert.equal(error.diagnosticDTO.reason, 'model-does-not-support-images');
      assert.deepEqual(validateJsonSchemaValue(errorSchema, error.diagnosticDTO), []);
      return true;
    },
  );
});

test('presentCall, isConcurrencySafe, cross-tool argument guidance, and unavailable anti-substitution hints work cleanly', async t => {
  const h = await createHost(t);
  const readTool = h.ctx.tools.get('read', h.agent);
  const imageTool = h.ctx.tools.get('read_image', h.agent);
  const exportTool = h.ctx.tools.get('export', h.agent);

  assert.equal(readTool.isConcurrencySafe({ file_path: 'a.pdf', view: 'outline', pages: '1-3' }), true);
  assert.equal(readTool.isConcurrencySafe({ file_path: 'a.pdf', view: 'image@96', pages: '1-3' }), false);
  assert.equal(readTool.isConcurrencySafe({ file_path: 'a.xlsx', range: 'Q1!A1:D10' }), true);
  assert.equal(readTool.isConcurrencySafe({}), false);
  assert.equal(imageTool.isConcurrencySafe({ file_path: 'a.xlsx', range: 'Q1', dpi: 144 }), true);
  assert.equal(imageTool.isConcurrencySafe({ file_path: 'a.xlsx', range: ['Q1!A1:C5', 'Q2'] }), true);
  assert.equal(imageTool.isConcurrencySafe({}), false);
  assert.equal(exportTool.isConcurrencySafe({ file_path: 'a.xlsx', format: 'pdf' }), false);

  assert.equal(readTool.presentCall({ file_path: 'a.pdf', view: 'outline' }).title, 'Outline a.pdf');
  assert.equal(readTool.presentCall({ file_path: 'a.pdf', find: 'revenue' }).title, 'Search a.pdf for "revenue"');
  assert.equal(readTool.presentCall({ file_path: 'a.xlsx', range: 'Q1!A1:D10' }).title, 'Read a.xlsx (Q1!A1:D10)');
  assert.equal(imageTool.presentCall({ file_path: 'a.xlsx', range: 'Q1', dpi: 144 }).title, 'Render a.xlsx (Q1, 144 DPI)');
  assert.equal(exportTool.presentCall({ file_path: 'a.xlsx', format: 'pdf', recalculate: true }).title, 'Export a.xlsx as pdf (recalculated)');

  await writeFile(join(h.directory, 'a.pdf'), await makePdf(['Alpha']));
  for (const [args, expected] of [
    [{ file_path: 'a.pdf', view: 'outline' }, /applies only to read/],
    [{ file_path: 'a.pdf', lines: '1-' }, /applies only to read/],
    [{ file_path: 'a.pdf', format: 'pdf' }, /applies only to export/],
    [{ file_path: 'a.pdf', page: 1 }, /Use pages="1"/],
    [{ file_path: 'a.xlsx', sheet: 'Q1' }, /Unknown sheet argument\. Use range="Q1"/],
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
  const continued = await h.call('read', { file_path: first.value.window.next.file_path, lines: first.value.window.next.lines, limit: 2 });
  assert.equal(continued.isError, false, JSON.stringify(continued.error));
  assert.equal(snapshotCalls, 0);
  assert.deepEqual(readRanges, [{ offset: 0, length: 1 }]);

  readRanges.length = 0;
  const outline = await h.call('read', { file_path: 'report.pdf', view: 'outline' });
  assert.equal(outline.isError, false, JSON.stringify(outline.error));
  assert.equal(snapshotCalls, 0);
  assert.deepEqual(readRanges, [{ offset: 0, length: 1 }]);

  readRanges.length = 0;
  const search = await h.call('read', { file_path: 'report.pdf', find: 'Gamma' });
  assert.equal(search.isError, false, JSON.stringify(search.error));
  assert.equal(snapshotCalls, 0);
  assert.deepEqual(readRanges, [{ offset: 0, length: 1 }]);

  denyReads = true;
  const deniedNative = await h.call('read', { file_path: 'report.pdf' });
  assert.equal(deniedNative.isError, true);
  assert.equal(deniedNative.error.info.code, 'FS_SANDBOX_DENIED');
  const deniedUri = await h.call('read', { file_path: first.value.resourceUri, lines: '2-' });
  assert.equal(deniedUri.isError, true);
  assert.equal(deniedUri.error.info.code, 'FS_SANDBOX_DENIED');
  denyReads = false;

  mutateDuringProbe = true;
  const midProbe = await h.call('read', { file_path: 'report.pdf', lines: '2-' });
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

test('Office layout errors offer one executable native read pinned to the failed image selection', async t => {
  const h = await createHost(t);
  await writeFile(join(h.directory, 'deck.pptx'), makePptx([{ text: 'First' }, { text: 'Unselected' }, { text: 'Last' }]));
  await writeFile(join(h.directory, 'book.xlsx'), makeXlsx());
  async function recover(args, expected) {
    const failed = await h.call('read_image', args);
    assert.equal(failed.error?.info.code, 'DOCUMENT_BACKEND_UNAVAILABLE');
    const prefix = 'Office Kit layout is unavailable. Try read ';
    assert.ok(failed.error.message.startsWith(prefix), failed.error.message);
    const next = JSON.parse(failed.error.message.slice(prefix.length));
    assert.deepEqual(next, expected);
    const result = await h.call('read', next);
    assert.ok(!result.isError, result.error?.message);
    return result.value.lines.map(line => line.text).join('\n');
  }
  const pages = { file_path: 'docio://deck.pptx/versions/1', pages: '1,3' };
  const slides = await recover({ file_path: 'deck.pptx', pages: '1,3' }, pages);
  assert.match(slides, /First[\s\S]*Last/);
  assert.doesNotMatch(slides, /Unselected/);
  assert.match(await recover({ file_path: pages.file_path + '/slides/3' }, { ...pages, pages: '3' }), /Last/);
  const sheet = { file_path: 'docio://book.xlsx/versions/1', range: 'Sheet1!A1:B1' };
  assert.match(await recover({ file_path: 'book.xlsx', range: sheet.range }, sheet), /A1\*4/);
  assert.match(await recover({ file_path: sheet.file_path + '/sheets/1/ranges/A1:B1' }, sheet), /A1\*4/);
});
