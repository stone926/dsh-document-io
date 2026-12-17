import assert from 'node:assert/strict';
import { rm } from 'node:fs/promises';
import test from 'node:test';
import { FsError } from '@deepseek-ai/dsh-fs';
import { resolveAdapterCaps } from '../dist/config.js';
import { assertDocioRead } from '../dist/contracts.js';
import { DocumentService } from '../dist/document-service.js';
import { parseReadRequest } from '../dist/host/request.js';
import { resolveReadSource } from '../dist/host/source.js';
import { renderText } from '../dist/presentation/text.js';
import { planWindow } from '../dist/presentation/window.js';
import { memorySource } from './core-facts-fixtures.js';
import { pdfDocumentBytes } from './pdf-native-fixture.js';
import { frame, namedOlePackage, object, olePresentation, oleRelation } from './pptx-ole-fixture.js';
import { docx } from './word-docx-fixture.js';
import { workspaceTemporary } from './workspace-temporary.js';

async function documentService(t) {
  const workspace = await workspaceTemporary('docio-version-list-');
  const service = new DocumentService({}, { workspace });
  t.after(async () => {
    await service.close();
    await rm(workspace, { recursive: true, force: true });
  });
  return service;
}

test('version history paginates committed revisions and links to their frozen documents', async t => {
  const service = await documentService(t);
  const source = memorySource('Report (draft).pdf', pdfDocumentBytes([['Original source text']]));
  const args = { source, format: 'pdf' };
  const alias = 'docio://Report%20%28draft%29.pdf';
  const resourceUri = `${alias}/versions`;
  const plan = candidate => assertDocioRead(planWindow(candidate, { explicitLimit: 1, targetBytes: 4096, maxBytes: 8192 }));
  await assert.rejects(service.readNavigation({ ...args, resourceUri }), { code: 'DOCUMENT_INVALID_ARGUMENT' });
  await assert.rejects(service.readResource({ ...args, resourceUri }), { code: 'DOCUMENT_RESOURCE_NOT_FOUND' });
  await service.readResource(args);

  source.replace(pdfDocumentBytes([['Revised source text']]));
  const metadataOnly = { ...source, open() { assert.fail('Listing versions should not open the live document'); } };
  const pending = await service.readResource({ ...args, source: metadataOnly, resourceUri });
  assert.equal(pending.lines.length, 1);
  assert.match(pending.lines[0].text, new RegExp(`^v1 \\(current; initial\\) \\| .* \\| sha256:[0-9a-f]{12} \\| 1 page \\| ${alias.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}/versions/1$`));

  const revised = await service.readResource(args);
  const registry = service.resources.registry;
  const hasNotice = () => registry.hasReadChange(revised.source.mount, revised.sourceHash, undefined, revised.source.version);
  assert.equal(await hasNotice(), true);
  const first = plan(await service.readResource({ ...args, source: metadataOnly, resourceUri, limit: 1 }));
  const reading = renderText(first);
  assert.match(reading, /^<path>Report \(draft\)\.pdf<\/path>\n<type>file<\/type>\n<content>/u);
  assert.match(reading, /1: v1 \(historical; initial\) \| .* \| docio:\/\/Report%20%28draft%29\.pdf\/versions\/1/u);
  assert.ok(!reading.includes('Revised source text'));
  assert.ok(!reading.includes(revised.sourceHash));
  assert.deepEqual(first.window.next, { file_path: resourceUri, lines: '2-', limit: 1 });

  const next = plan(await service.readResource({ ...args, source: metadataOnly, resourceUri: first.window.next.file_path,
    offset: Number.parseInt(first.window.next.lines, 10) }));
  assert.equal(next.lines.length, 1);
  assert.equal(next.lines[0].number, 2);
  assert.match(next.lines[0].text, /^v2 \(current; bytes-changed\) \| .* \| docio:\/\/Report%20%28draft%29\.pdf\/versions\/2$/u);
  assert.equal(next.window.next, null);
  assert.equal(await hasNotice(), true);
  const archived = await service.readResource({ ...args, resourceUri: first.lines[0].text.split(' ').at(-1) });
  assert.ok(archived.lines.some(line => line.text === 'Original source text'));

  for (const mismatch of [{ identity: 'other-target' }, { world: 'other-world' }, { scope: 'other-session' }]) {
    await assert.rejects(service.readResource({ ...args, source: { ...metadataOnly, ...mismatch }, resourceUri }),
      { code: 'DOCUMENT_RESOURCE_ACCESS_DENIED' });
  }
  await assert.rejects(service.readResource({ ...args, source: { ...metadataOnly, stat: async () => undefined }, resourceUri }),
    { code: 'DOCUMENT_SOURCE_CHANGED' });
  await assert.rejects(service.readResource({ ...args, resourceUri, offset: 4 }), { code: 'DOCUMENT_OFFSET_OUT_OF_RANGE' });
});

test('an embedded version list reuses the outer source authorization and links to older payloads', async t => {
  const service = await documentService(t);
  const parent = text => olePresentation(frame(2, object('appendix', 'Package')),
    [oleRelation('appendix')], { appendix: namedOlePackage(docx(`<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`), 'Appendix.docx') });
  const source = memorySource('report.pptx', parent('Original appendix text'));
  const readParent = () => service.readResource({ source, format: 'pptx', page: 1 });
  await readParent();
  source.replace(parent('Revised appendix text'));
  await readParent();

  const alias = 'docio://report.pptx/embedded/Appendix.docx';
  const resourceUri = `${alias}/versions`;
  const args = { source, format: 'docx' };
  const history = await service.readResource({ ...args, resourceUri });
  assert.equal(history.source.displayPath, source.path);
  assert.equal(history.lines.length, 2);
  assert.match(history.lines[0].text, /^v1 \(historical; initial\) \| .* \| docio:\/\/report\.pptx\/embedded\/Appendix\.docx\/versions\/1$/u);
  assert.match(history.lines[1].text, /^v2 \(current; bytes-changed\) \| .* \| docio:\/\/report\.pptx\/embedded\/Appendix\.docx\/versions\/2$/u);
  const archived = await service.readResource({ ...args, resourceUri: history.lines[0].text.split(' ').at(-1) });
  assert.ok(archived.lines.some(line => line.text.includes('Original appendix text')));
  await assert.rejects(service.readResource({ ...args, resourceUri, source: { ...source, identity: 'other-file' } }),
    { code: 'DOCUMENT_RESOURCE_ACCESS_DENIED' });
});

test('the DSH adapter requires source read permission for version history and exposes it as a text window', async () => {
  const caps = resolveAdapterCaps({});
  const file_path = 'docio://brief.pdf/versions';
  const target = { targetKey: 'brief-id', displayPath: 'brief.pdf' };
  const fs = {
    resolve: async () => target,
    stat: async () => ({ type: 'file', version: 'v1', size: 10 }),
    async readByteRange(actualTarget, range) {
      assert.equal(actualTarget, target);
      assert.deepEqual(range, { offset: 0, length: 1 });
      throw new FsError('Source content is restricted.', 'FS_PERMISSION_DENIED');
    },
  };
  const service = { resolveResource: async () => ({ sourcePath: target.displayPath, sourceIdentity: target.targetKey,
    world: caps.resourceNamespace, format: 'pdf', route: 'versions' }) };
  const exec = { agent: { session: { header: { id: 'session', cwd: process.cwd() } } } };
  await assert.rejects(resolveReadSource({ fs }, exec, file_path, caps, service), { code: 'FS_PERMISSION_DENIED' });
  for (const selector of [{ view: 'outline' }, { view: 'image' }, { find: 'current' }]) {
    assert.throws(() => parseReadRequest({ file_path, ...selector }, caps), { code: 'INVALID_ARGS' });
  }
  assert.equal(parseReadRequest({ file_path, lines: '2-', limit: 1 }, caps).kind, 'document-text');
});
