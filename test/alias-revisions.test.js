import assert from 'node:assert/strict';
import { rm } from 'node:fs/promises';
import test from 'node:test';
import { DocumentService } from '../dist/document-service.js';
import { docioImageContent } from '../dist/presentation/image.js';
import { fixturePresentation } from '../scripts/fixture-presentation.mjs';
import { memorySource } from './core-facts-fixtures.js';
import { pdfDocumentBytes } from './pdf-native-fixture.js';
import { frame, object, olePresentation, oleRelation } from './pptx-ole-fixture.js';
import { workspaceTemporary } from './workspace-temporary.js';

async function documentService(t) {
  const workspace = await workspaceTemporary('docio-alias-revision-');
  const service = new DocumentService({}, { workspace });
  t.after(async () => {
    await service.close();
    await rm(workspace, { recursive: true, force: true });
  });
  return service;
}

const changed = { code: 'DOCUMENT_RESOURCE_SOURCE_CHANGED' };
const denied = { code: 'DOCUMENT_RESOURCE_ACCESS_DENIED' };

test('a presentation alias reopens the edited slide evidence and rejects its earlier cursor', async t => {
  const service = await documentService(t);
  const slides = body => fixturePresentation([
    { title: 'Cover', body: 'Project report' },
    { title: 'Details', body },
  ]);
  const source = memorySource('team/brief.pptx', slides('Original slide body'));
  const args = { source, format: 'pptx' };
  const first = await service.readResource({ ...args, page: 2 });
  assert.equal(first.resourceUri, 'docio://brief.pptx/slides/2/reading.txt');
  assert.match(first.source.revisionRoot, /^docio:\/\/brief\.pptx\/revisions\/[a-f0-9]{32}\/$/u);
  assert.ok(first.lines.some(line => line.text.includes('Original slide body')));

  const child = { ...source, scope: 'authorized-child' };
  const continued = await service.readResource({ ...args, source: child, resourceUri: first.resourceUri,
    cursor: first.cursor, offset: 2, limit: 1 });
  assert.deepEqual(continued.lines, first.lines.slice(1, 2));
  assert.equal(continued.source.revisionRoot, first.source.revisionRoot);
  const sidecar = first.root + 'slides/2/data.json';
  const frozen = first.source.revisionRoot + 'slides/2/data.json';
  assert.equal((await service.readResource({ ...args, resourceUri: frozen })).resourceUri, frozen);
  for (const foreign of [{ ...source, identity: 'another-target' }, { ...source, world: 'another-provider' }]) {
    await assert.rejects(service.readResource({ ...args, source: foreign, resourceUri: frozen }), denied);
  }

  source.replace(slides('Revised slide body'));
  const resume = () => service.readResource({ ...args, resourceUri: first.resourceUri, cursor: first.cursor, offset: 2 });
  await assert.rejects(resume(), changed);
  await assert.rejects(service.readResource({ ...args, resourceUri: frozen }), changed);
  const updated = await service.readResource({ ...args, resourceUri: sidecar });
  assert.equal(updated.resourceUri, sidecar);
  assert.notEqual(updated.source.revisionRoot, first.source.revisionRoot);
  const records = JSON.parse(updated.lines.map(line => line.text).join('\n')).records;
  assert.ok(records.some(record => record.item.text === 'Revised slide body'));
  const current = await service.readResource({ ...args, resourceUri: first.resourceUri });
  assert.equal(current.root, first.root);
  assert.equal(current.source.revisionRoot, updated.source.revisionRoot);
  assert.notEqual(current.cursor, first.cursor);
  await assert.rejects(resume(), changed);
  await assert.rejects(service.readResource({ ...args, resourceUri: frozen }), changed);
});

test('a PDF image, its caption and its exported pixels identify the same source revision', async t => {
  const service = await documentService(t);
  const source = memorySource('evidence.pdf', pdfDocumentBytes([['Original budget']]));
  const args = { source, format: 'pdf' };
  const page = await service.readResource({ ...args, page: 1 });
  const pinnedPage = page.source.revisionRoot + page.route;
  const reading = await service.readResource({ ...args, resourceUri: pinnedPage });
  assert.equal(reading.root, page.root);
  assert.equal(reading.resourceUri, pinnedPage);
  assert.equal(reading.cursor, page.cursor);
  const route = 'pages/1/image.png';
  const imageUri = page.root + route;
  const pinnedImage = reading.source.revisionRoot + route;
  assert.ok(page.references.some(ref => ref.uri === imageUri));
  assert.ok(reading.references.some(ref => ref.uri === pinnedImage));
  const original = await service.renderResource({ ...args, resourceUri: imageUri });
  assert.equal(original.resourceUri, imageUri);
  assert.equal(original.source.revisionRoot, page.source.revisionRoot);
  const evidence = await service.renderResource({ ...args, resourceUri: pinnedImage });
  assert.equal(evidence.resourceUri, pinnedImage);
  assert.deepEqual(evidence.image, original.image);
  const [caption] = docioImageContent({ source: original.source, resourceUri: original.resourceUri, label: original.label,
    notes: [], image: { attachmentRef: 'a'.repeat(64), mimeType: 'image/png', bytes: original.image.length,
      width: original.width, height: original.height } });
  assert.ok(caption.text.includes(pinnedImage));
  const bundle = await service.exportResource({ ...args, resourceUri: pinnedPage, exportFormat: 'text', include_assets: true });
  assert.equal(bundle.source.revisionRoot, page.source.revisionRoot);
  assert.deepEqual(bundle.files.find(file => file.name === 'assets/page-0001.png').data, evidence.image);
  await assert.rejects(service.renderResource({ ...args, source: { ...source, scope: 'another-pdf-scope' },
    resourceUri: pinnedImage }), denied);

  source.replace(pdfDocumentBytes([['Revised budget']]));
  await assert.rejects(service.renderResource({ ...args, resourceUri: pinnedImage }), changed);
  await assert.rejects(service.exportResource({ ...args, resourceUri: pinnedPage, exportFormat: 'text' }), changed);
  const current = await service.renderResource({ ...args, resourceUri: imageUri });
  assert.equal(current.resourceUri, imageUri);
  assert.notEqual(current.source.revisionRoot, page.source.revisionRoot);
  assert.notDeepEqual(current.image, original.image);
  await assert.rejects(service.exportResource({ ...args, resourceUri: pinnedImage, exportFormat: 'png' }), changed);
  const revised = await service.exportResource({ ...args, resourceUri: current.source.revisionRoot + route, exportFormat: 'png' });
  assert.equal(revised.source.revisionRoot, current.source.revisionRoot);
  assert.deepEqual(revised.files[0].data, current.image);
});

test('an unnamed embedded presentation keeps its address across repeated verified parent edits', async t => {
  const service = await documentService(t);
  const child = fixturePresentation([{ title: 'Appendix', body: 'Embedded evidence' }]);
  const parent = shapeId => olePresentation(frame(shapeId, object('appendix', 'PowerPoint.Show.12')),
    [oleRelation('appendix')], { appendix: child });
  const source = memorySource('report.pptx', parent(2));
  const args = { source, format: 'pptx' };
  const page = await service.readResource({ ...args, page: 1 });
  const uri = page.references.find(ref => ref.uri?.includes('/embedded/')).uri;
  assert.match(uri, /^docio:\/\/report\.pptx\/embedded\/[a-f0-9]{12}\.pptx$/u);
  let reading = await service.readResource({ ...args, resourceUri: uri });
  for (const shapeId of [3, 4, 5, 6]) {
    const pinnedChild = reading.source.revisionRoot + 'reading.txt';
    source.replace(parent(shapeId));
    await assert.rejects(service.readResource({ ...args, resourceUri: uri }), changed);
    await assert.rejects(service.readResource({ ...args, resourceUri: pinnedChild }), changed);
    const updated = await service.readResource({ ...args, resourceUri: page.resourceUri });
    assert.ok(updated.references.some(ref => ref.uri === uri));
    reading = await service.readResource({ ...args, resourceUri: uri });
    assert.equal(reading.resourceUri, uri);
    assert.ok(reading.lines.some(line => line.text.includes('Embedded evidence')));
    await assert.rejects(service.readResource({ ...args, resourceUri: pinnedChild }), changed);
  }
});
