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

  const res = await h.call('read_image', { query: 'sample.pdf | pages 1' });
  assert.equal(res.isError, true);
  assert.equal(res.error.info.code, 'MODEL_DOES_NOT_SUPPORT_IMAGES');
  assert.match(res.error.message, /does not accept images/);

  const imageTool = h.ctx.tools.get('read_image', h.agent);
  await assert.rejects(
    imageTool.execute({ query: 'sample.pdf | pages 1' }, { agent: h.agent, signal: new AbortController().signal }),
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

  for (const [tool, args] of [
    ['read', { query: 'a.pdf | outline | pages 1-3' }],
    ['read', { query: 'a.xlsx | range Q1!A1:D10' }],
    ['read', {}],
    ['read_image', { query: 'a.xlsx | range Q1', dpi: 144 }],
    ['read_image', { query: 'a.xlsx | range Q1!A1:C5 Q2' }],
    ['read_image', {}],
    ['export', { query: 'a.xlsx', format: 'pdf' }],
  ]) {
    const definition = { read: readTool, read_image: imageTool, export: exportTool }[tool];
    assert.equal(definition.isConcurrencySafe(args), false, tool + ' ' + JSON.stringify(args));
  }

  assert.equal(readTool.presentCall({ query: 'a.pdf | outline' }).title, 'Read a.pdf | outline');
  assert.equal(readTool.presentCall({ query: 'a.pdf | rg -Fi revenue' }).title, 'Read a.pdf | rg -Fi revenue');
  assert.equal(readTool.presentCall({ query: 'a.xlsx | range Q1!A1:D10' }).title, 'Read a.xlsx | range Q1!A1:D10');
  assert.equal(readTool.presentCall({ query: 'a.pdf', limit: 2 }).title, 'Read a.pdf (limit 2)');
  assert.equal(readTool.presentCall({ resume: 'c_0123456789abcdef01234567' }).title, 'Resume read');
  assert.equal(imageTool.presentCall({ query: 'a.xlsx | range Q1', dpi: 144 }).title, 'Render a.xlsx | range Q1 (144 DPI)');
  assert.equal(exportTool.presentCall({ query: 'a.xlsx | recalc', format: 'pdf' }).title, 'Export a.xlsx | recalc as pdf');

  await writeFile(join(h.directory, 'a.pdf'), await makePdf(['Alpha']));
  await writeFile(join(h.directory, 'figure.png'), Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]));
  for (const [tool, args, expected] of [
    ['read_image', { query: 'a.pdf | outline' }, /read_image does not support outline/u],
    ['read_image', { query: 'a.pdf | lines 1-' }, /read_image does not support lines/u],
    ['read_image', { query: 'a.pdf | rg -Fi Alpha' }, /read_image does not support rg/u],
    ['read_image', { query: 'a.pdf | visible' }, /read_image does not support visible/u],
    ['read_image', { file_path: 'a.pdf', pages: '1' }, /"file_path" is not a declared argument; put paths and stages in query/u],
    ['read_image', { query: 'a.pdf | pages 1', format: 'pdf' }, /"format" is not a declared argument; read_image accepts query and dpi/u],
    ['read_image', { query: 'a.pdf | pages 1', page: 1 }, /"page" is not a declared argument; read_image accepts query and dpi/u],
    ['read_image', { query: 'a.xlsx | range Q1', sheet: 'Q1' }, /"sheet" is not a declared argument; read_image accepts query and dpi/u],
    ['read', { query: 'a.pdf', view: 'outline' }, /"view" is not a declared argument; put paths and stages in query/u],
    ['read', { query: 'a.pdf', detail: true }, /"detail" is not a declared argument; read accepts query, resume and limit/u],
    ['read', { query: 'figure.png' }, /figure\.png" is an image; Try read_image with the same query/u],
    ['read', { query: 'a.pdf | pages 0' }, /Invalid query at chars? \d/u],
  ]) {
    const res = await h.call(tool, args);
    assert.equal(res.isError, true, tool + ' ' + JSON.stringify(args));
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

  const first = await h.call('read', { query: 'report.pdf', limit: 2 });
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
  const continued = await h.call('read', { resume: first.value.window.next.resume, limit: 2 });
  assert.equal(continued.isError, false, JSON.stringify(continued.error));
  assert.equal(snapshotCalls, 0);
  assert.deepEqual(readRanges, [{ offset: 0, length: 1 }]);

  readRanges.length = 0;
  const outline = await h.call('read', { query: 'report.pdf | outline' });
  assert.equal(outline.isError, false, JSON.stringify(outline.error));
  assert.equal(snapshotCalls, 0);
  assert.deepEqual(readRanges, [{ offset: 0, length: 1 }]);

  readRanges.length = 0;
  const search = await h.call('read', { query: 'report.pdf | rg -Fi Gamma' });
  assert.equal(search.isError, false, JSON.stringify(search.error));
  assert.equal(snapshotCalls, 0);
  assert.deepEqual(readRanges, [{ offset: 0, length: 1 }]);

  denyReads = true;
  const deniedNative = await h.call('read', { query: 'report.pdf' });
  assert.equal(deniedNative.isError, true);
  assert.equal(deniedNative.error.info.code, 'FS_SANDBOX_DENIED');
  const deniedUri = await h.call('read', { query: `${first.value.groups[0].file_path} | lines 2-` });
  assert.equal(deniedUri.isError, true);
  assert.equal(deniedUri.error.info.code, 'FS_SANDBOX_DENIED');
  denyReads = false;

  mutateDuringProbe = true;
  const midProbe = await h.call('read', { query: 'report.pdf | lines 2-' });
  assert.equal(midProbe.isError, true);
  assert.equal(midProbe.error.info.code, 'DOCUMENT_SOURCE_CHANGED');

  readRanges.length = 0;
  snapshotCalls = 0;
  const v2 = await h.call('read', { query: 'report.pdf' });
  assert.equal(v2.isError, false, JSON.stringify(v2.error));
  assert.equal(v2.value.sourceChanged, true);
  assert.equal(v2.value.source.version, 2);
  assert.ok(snapshotCalls >= 1);
  assert.ok(v2.value.lines.some(line => line.text.includes('Mutated mid-probe')));

  readRanges.length = 0;
  snapshotCalls = 0;
  const archived = await h.call('read', { query: 'docio://report.pdf/versions/1/reading.txt' });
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
  const pages = { query: 'docio://deck.pptx/versions/1 | pages 1,3' };
  const slides = await recover({ query: 'deck.pptx | pages 1,3' }, pages);
  assert.match(slides, /First[\s\S]*Last/);
  assert.doesNotMatch(slides, /Unselected/);
  assert.match(await recover({ query: 'docio://deck.pptx/versions/1/slides/3' }, { query: 'docio://deck.pptx/versions/1 | pages 3' }), /Last/);
  const sheet = { query: 'docio://book.xlsx/versions/1 | range Sheet1!A1:B1' };
  assert.match(await recover({ query: 'book.xlsx | range Sheet1!A1:B1' }, sheet), /A1\*4/);
  assert.match(await recover({ query: 'docio://book.xlsx/versions/1/sheets/1/ranges/A1:B1' }, sheet), /A1\*4/);
});
