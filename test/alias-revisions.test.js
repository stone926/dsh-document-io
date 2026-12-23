import assert from 'node:assert/strict';
import { readFile, rm } from 'node:fs/promises';
import test, { suite } from 'node:test';
import { DocumentService } from '../dist/document-service.js';
import { docioImageContent } from '../dist/presentation/image.js';
import { fixturePresentation } from '../scripts/fixture-presentation.mjs';
import { memorySource } from './core-facts-fixtures.js';
import { sharedWorkers, suiteConcurrency } from './helpers/worker-pool.js';
import { pdfDocumentBytes } from './pdf-native-fixture.js';
import { frame, namedOlePackage, object, olePresentation, oleRelation } from './pptx-ole-fixture.js';
import { docx } from './word-docx-fixture.js';
import { removeTemporaryWorkspace } from './workspace-temporary.js';

async function documentService(t) {
  const workspace = await sharedWorkers.workspace('alias');
  const service = new DocumentService({}, { ...await sharedWorkers.dependencies(), workspace });
  t.after(async () => {
    await service.close();
    await removeTemporaryWorkspace(workspace);
  });
  return service;
}

const denied = { code: 'DOCUMENT_RESOURCE_ACCESS_DENIED' };

suite('alias revisions', { concurrency: suiteConcurrency(3) }, () => {

test('Word inventory links use the requested address style regardless of cache order', async t => {
  const service = await documentService(t);
  for (const firstPinned of [false, true]) {
    const name = firstPinned ? 'pinned-first.docx' : 'stable-first.docx';
    const stable = `docio://${name}`;
    const pinned = stable + '/versions/1';
    const contents = value => docx(`<w:p><w:r><w:t>${value}</w:t></w:r></w:p>`);
    const source = memorySource(name, contents('Original'));
    const args = { source, format: 'docx', modelRead: true };
    await service.readResource(args);
    const checkIndex = async root => {
      const index = await service.readResource({ ...args, resourceUri: root + '/index.txt' });
      assert.equal(index.root, root);
      assert.ok(index.lines.some(({ text }) => text.includes('issues.txt') && !text.includes('.json')));
    };
    await checkIndex(firstPinned ? pinned : stable);
    await checkIndex(firstPinned ? stable : pinned);
    source.replace(contents('Revised'));
    await service.readResource(args);
    await checkIndex(pinned);
  }
});

test('numbered DOC report lines stay fixed after lazy body materialization', async t => {
  const service = await documentService(t);
  const source = memorySource('simple.doc', await readFile(new URL('./fixtures/office/simple.doc', import.meta.url)));
  const args = { source, format: 'doc' };
  await service.exportResource({ ...args, exportFormat: 'original' });
  const routes = ['index.txt', 'meta/report.json'];
  const opening = await Promise.all(routes.map(route =>
    service.readResource({ ...args, resourceUri: `docio://simple.doc/versions/1/${route}`, limit: 20 })));
  await service.readResource(args);
  for (const first of opening) {
    const continued = await service.readResource({ ...args, resourceUri: first.resourceUri, offset: 2, limit: 19 });
    assert.equal(continued.totalLines, first.totalLines);
    assert.deepEqual(continued.lines, first.lines.slice(1));
  }
  const binary = await service.readResource({ ...args, modelRead: true,
    resourceUri: 'docio://simple.doc/versions/1/index.txt' });
  assert.ok(binary.lines.some(({ text }) => /^\[Summary\] DOC · \d+ body lines · /u.test(text)));
});

test('a numbered presentation URL keeps the old slide and line offsets after the current alias changes', async t => {
  const service = await documentService(t);
  const slides = body => fixturePresentation([
    { title: 'Cover', body: 'Project report' },
    { title: 'Details', body },
  ]);
  const source = memorySource('team/brief.pptx', slides('Original slide body'));
  const args = { source, format: 'pptx' };
  const first = await service.readResource({ ...args, page: 2 });
  assert.equal(first.resourceUri, 'docio://brief.pptx/versions/1/slides/2/reading.txt');
  assert.equal(first.source.version, 1);
  assert.ok(first.lines.some(line => line.text.includes('Original slide body')));

  const child = { ...source, scope: 'authorized-child' };
  const continued = await service.readResource({ ...args, source: child, resourceUri: first.resourceUri,
    offset: 2, limit: 1 });
  assert.deepEqual(continued.lines, first.lines.slice(1, 2));
  assert.equal(continued.source.versionRoot, first.source.versionRoot);
  const sidecar = 'docio://brief.pptx/meta/slides/2/ir.json';
  const frozen = first.source.versionRoot + '/meta/slides/2/ir.json';
  assert.equal((await service.readResource({ ...args, resourceUri: frozen })).resourceUri, frozen);
  for (const foreign of [{ ...source, identity: 'another-target' }, { ...source, world: 'another-provider' }]) {
    await assert.rejects(service.readResource({ ...args, source: foreign, resourceUri: frozen }), denied);
  }

  source.replace(slides('Revised slide body'));
  const resume = () => service.readResource({ ...args, resourceUri: first.resourceUri, offset: 2 });
  assert.deepEqual((await resume()).lines, first.lines.slice(1));
  assert.equal((await service.readResource({ ...args, resourceUri: frozen })).source.version, 1);
  const updated = await service.readResource({ ...args, resourceUri: sidecar });
  assert.equal(updated.resourceUri, 'docio://brief.pptx/versions/2/meta/slides/2/ir.json');
  assert.equal(updated.source.version, 2);
  const records = JSON.parse(updated.lines.map(line => line.text).join('\n')).records;
  assert.ok(records.some(record => record.item.text === 'Revised slide body'));
  const current = await service.readResource({ ...args, resourceUri: 'docio://brief.pptx/slides/2/reading.txt' });
  assert.equal(current.root, updated.root);
  assert.ok(current.lines.some(line => line.text.includes('Revised slide body')));
  assert.deepEqual((await resume()).lines, first.lines.slice(1));
  const exported = await service.exportResource({ ...args, resourceUri: first.resourceUri, exportFormat: 'text' });
  assert.equal(exported.source.version, 1);
  assert.match(exported.mainFiles[0].data.toString(), /Original slide body/);
});

test('a PDF image, its caption and its exported pixels stay tied to the same numbered version', async t => {
  const service = await documentService(t);
  const source = memorySource('evidence.pdf', pdfDocumentBytes([['Original budget']]));
  const args = { source, format: 'pdf' };
  const page = await service.readResource({ ...args, page: 1 });
  const pinnedPage = `${page.source.versionRoot}/${page.route}`;
  const reading = await service.readResource({ ...args, resourceUri: pinnedPage });
  assert.equal(reading.root, page.root);
  assert.equal(reading.resourceUri, pinnedPage);
  const route = 'pages/1/image.png';
  const imageUri = 'docio://evidence.pdf/' + route;
  const pinnedImage = `${reading.source.versionRoot}/${route}`;
  assert.ok(page.references.some(ref => ref.uri === pinnedImage));
  assert.ok(reading.references.some(ref => ref.uri === pinnedImage));
  const original = await service.renderResource({ ...args, resourceUri: imageUri });
  assert.equal(original.resourceUri, pinnedImage);
  assert.equal(original.source.versionRoot, page.source.versionRoot);
  const evidence = await service.renderResource({ ...args, resourceUri: pinnedImage });
  assert.equal(evidence.resourceUri, pinnedImage);
  assert.deepEqual(evidence.image, original.image);
  const [caption] = docioImageContent({
    kind: 'docio-image',
    root: original.source.versionRoot,
    source: original.source,
    images: [{
      resourceUri: original.resourceUri,
      label: original.label,
      image: { attachmentRef: 'a'.repeat(64), mimeType: 'image/png', bytes: original.image.length,
        width: original.width, height: original.height },
    }],
    notes: [],
  });
  assert.ok(caption.text.includes(pinnedImage.slice(0, -'/image.png'.length) + ')'));
  const bundle = await service.exportResource({ ...args, resourceUri: pinnedPage, exportFormat: 'text', include_assets: true });
  assert.equal(bundle.source.versionRoot, page.source.versionRoot);
  assert.deepEqual(bundle.assetFiles.find(file => file.name === 'page-0001.png').data, evidence.image);
  await assert.rejects(service.renderResource({ ...args, source: { ...source, scope: 'another-pdf-scope' },
    resourceUri: pinnedImage }), denied);

  source.replace(pdfDocumentBytes([['Revised budget']]));
  assert.deepEqual((await service.renderResource({ ...args, resourceUri: pinnedImage })).image, original.image);
  const oldBundle = await service.exportResource({ ...args, resourceUri: pinnedPage, exportFormat: 'text', include_assets: true });
  assert.equal(oldBundle.source.version, 1);
  assert.deepEqual(oldBundle.assetFiles.find(file => file.name === 'page-0001.png').data, original.image);
  const current = await service.renderResource({ ...args, resourceUri: imageUri });
  assert.equal(current.resourceUri, 'docio://evidence.pdf/versions/2/' + route);
  assert.notEqual(current.source.versionRoot, page.source.versionRoot);
  assert.notDeepEqual(current.image, original.image);
  const archived = await service.exportResource({ ...args, resourceUri: pinnedImage, exportFormat: 'png' });
  assert.deepEqual(archived.mainFiles[0].data, original.image);
  const revised = await service.exportResource({ ...args, resourceUri: `${current.source.versionRoot}/${route}`, exportFormat: 'png' });
  assert.equal(revised.source.versionRoot, current.source.versionRoot);
  assert.deepEqual(revised.mainFiles[0].data, current.image);
});

test('an unnamed embedded presentation keeps its address across repeated verified parent edits', async t => {
  const service = await documentService(t);
  const child = fixturePresentation([{ title: 'Appendix', body: 'Embedded evidence' }]);
  const parent = shapeId => olePresentation(frame(shapeId, object('appendix', 'PowerPoint.Show.12')),
    [oleRelation('appendix')], { appendix: child });
  const source = memorySource('report.pptx', parent(2));
  const args = { source, format: 'pptx' };
  const page = await service.readResource({ ...args, page: 1 });
  const firstChild = page.references.find(ref => ref.uri?.includes('/embedded/')).uri;
  assert.match(firstChild, /^docio:\/\/report\.pptx\/embedded\/[a-f0-9]{6}\.pptx\/versions\/1$/u);
  const modelPage = await service.readResource({ ...args, page: 1, modelRead: true });
  assert.ok(modelPage.references.some(reference => reference.uri === firstChild));
  assert.ok(modelPage.lines.some(line => line.text.includes(` ${firstChild}]`)));
  assert.ok(!modelPage.lines.some(line => line.text.includes(firstChild + '/reading.txt')));
  const firstReading = await service.readResource({ ...args, resourceUri: firstChild });
  assert.ok(firstReading.lines.some(line => line.text.includes('Embedded evidence')));
  for (const shapeId of [3, 4, 5, 6]) {
    source.replace(parent(shapeId));
    const oldChild = await service.readResource({ ...args, resourceUri: firstChild });
    assert.deepEqual(oldChild.lines, firstReading.lines);
    const updated = await service.readResource({ ...args, resourceUri: 'docio://report.pptx/slides/1/reading.txt' });
    const currentChild = updated.references.find(ref => ref.uri?.includes('/embedded/')).uri;
    const reading = await service.readResource({ ...args, resourceUri: currentChild });
    assert.equal(reading.source.mount, firstReading.source.mount);
    assert.deepEqual(reading.lines, firstReading.lines);
    assert.equal((await service.readResource({ ...args, resourceUri: page.resourceUri })).source.version, 1);
  }
});

test('a same-filename child follows parent A to B to restored A without changing old versions', async t => {
  const service = await documentService(t);
  const parent = text => {
    const payload = docx(`<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`);
    return olePresentation(frame(2, object('appendix', 'Package')),
      [oleRelation('appendix')], { appendix: namedOlePackage(payload, 'Appendix.docx') });
  };
  const original = parent('Original child text');
  const revised = parent('Revised child text');
  const source = memorySource('report.pptx', original);
  const parentArgs = { source, format: 'pptx', page: 1 };
  const childArgs = { source, format: 'docx' };
  const alias = 'docio://report.pptx/embedded/Appendix.docx';
  const readChild = (resourceUri = alias) => service.readResource({ ...childArgs, resourceUri });
  const readParent = () => service.readResource(parentArgs);

  await readParent();
  const first = await readChild();
  assert.equal(first.resourceUri, alias + '/versions/1/reading.txt');
  assert.ok(first.lines.some(line => line.text.includes('Original child text')));

  source.replace(revised);
  await assert.rejects(readChild(), { code: 'DOCUMENT_RESOURCE_SOURCE_CHANGED' });
  await readParent();
  const second = await readChild();
  assert.equal(second.resourceUri, alias + '/versions/2/reading.txt');
  assert.ok(second.lines.some(line => line.text.includes('Revised child text')));

  source.replace(original);
  const restoredParent = await readParent();
  assert.equal(restoredParent.source.version, 3);
  const registry = service.resources.registry;
  assert.equal(await registry.version(first.source.mount), 2);
  await assert.rejects(service.readResource({ ...childArgs, resourceUri: alias, source: { ...source, identity: 'other-file' } }), denied);
  assert.equal(await registry.version(first.source.mount), 2);

  let providerChecks = 0;
  const changedDuringPublication = { ...source, async stat() {
    if (++providerChecks === 4) source.replace(revised);
    return source.stat();
  } };
  await assert.rejects(service.readResource({ ...childArgs, resourceUri: alias, source: changedDuringPublication }),
    { code: 'DOCUMENT_SOURCE_CHANGED' });
  assert.equal(await registry.version(first.source.mount), 2);
  await assert.rejects(registry.resolveVersion(first.source.mount, 3), { code: 'DOCUMENT_RESOURCE_NOT_FOUND' });

  source.replace(original);
  const restored = await readChild();
  assert.equal(restored.resourceUri, alias + '/versions/3/reading.txt');
  assert.deepEqual(restored.lines, first.lines);
  assert.deepEqual((await readChild(first.resourceUri)).lines, first.lines);
  assert.deepEqual((await readChild(second.resourceUri)).lines, second.lines);
});

});
