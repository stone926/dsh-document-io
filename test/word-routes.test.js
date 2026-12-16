
import { wordEvidencePath, wordStoryPath } from '../dist/word/word-routes.js';
import test from 'node:test';
import assert from 'node:assert/strict';
import { isResourceRoute, resourceUri } from '../dist/resource-uri.js';
import { projectWordMetadata, projectWordReading, projectWordResource } from '../dist/word/word-projector.js';
import { R, W, buildGraph, packageParts, zip } from './word-docx-fixture.js';


const paragraph = text => `<x:p><x:r><x:t>${text}</x:t></x:r></x:p>`;
const body = [
  '<x:p><x:r><x:fldChar x:fldCharType="begin"/></x:r><x:r><x:instrText>REF target</x:instrText></x:r><x:r><x:fldChar x:fldCharType="separate"/></x:r>'
    + '<x:r><x:t>first part</x:t></x:r></x:p><x:p><x:r><x:t>second part</x:t></x:r><x:r><x:fldChar x:fldCharType="end"/></x:r></x:p>',
  `<x:tbl><x:tr><x:tc>${paragraph('cell')}</x:tc></x:tr></x:tbl>`,
  '<x:p><x:hyperlink x:anchor="target"><x:r><x:t>link</x:t></x:r></x:hyperlink><x:r><x:sym x:font="Symbol" x:char="F061"/></x:r>'
    + '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath><x:r><x:footnoteReference x:id="2"/></x:r></x:p>',
  `<x:sdt><x:sdtPr/><x:sdtContent>${paragraph('control')}</x:sdtContent></x:sdt>`,
  `<x:p><x:r><x:pict><v:shape><v:textbox><x:txbxContent>${paragraph('inside')}</x:txbxContent></v:textbox></v:shape></x:pict></x:r></x:p>`,
  '<x:p><mc:AlternateContent><mc:Choice Requires="new" xmlns:new="urn:unsupported"><new:shape/></mc:Choice></mc:AlternateContent></x:p>',
  '<x:p><x:r><x:drawing><a:graphic><a:graphicData><a:blip r:embed="rImage"/></a:graphicData></a:graphic></x:drawing></x:r>'
    + '<x:r><x:object><o:OLEObject ProgID="Package" r:id="rObject"/></x:object></x:r></x:p>',
  '<x:sectPr><x:headerReference x:type="default" r:id="rHeader"/></x:sectPr>',
].join('');
const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGPgEpEDAABoAD1UCKP3AAAAAElFTkSuQmCC', 'base64');
const bytes = zip(packageParts(body, {
  extra: {
    'word/media/image1.png': png, 'word/embeddings/object1.bin': Buffer.from('embedded object bytes'),
    'word/header1.xml': `<x:hdr xmlns:x="${W}">${paragraph('header')}</x:hdr>`,
    'word/footnotes.xml': `<x:footnotes xmlns:x="${W}"><x:footnote x:id="2">${paragraph('note text')}</x:footnote></x:footnotes>`,
  },
  rels: [['rImage', `${R}image`, 'media/image1.png', false], ['rObject', `${R}oleObject`, 'embeddings/object1.bin', false],
    ['rHeader', `${R}header`, 'header1.xml', false], ['rNotes', `${R}footnotes`, 'footnotes.xml', false]],
}));
const options = { uri: route => resourceUri('routes.docx', route), lineWidth: 200, maxOutputBytes: 1024 * 1024, maxTableRowBytes: 64 * 1024, grid: {} };

test('the routes of every kind of source object and story are addresses of the route grammar', async () => {
  const graph = await buildGraph(bytes), kinds = new Set(graph.objects.map(object => object.kind));
  for (const kind of ['paragraph', 'table', 'cell', 'equation', 'field', 'field-fragment', 'link', 'note', 'unresolved', 'symbol', 'text', 'textbox', 'content-control', 'object', 'picture']) {
    assert.ok(kinds.has(kind), `the fixture has a ${kind}`);
  }
  assert.deepEqual(new Set(graph.stories.map(story => story.kind)), new Set(['body', 'header', 'textbox', 'footnote']));
  for (const story of graph.stories) assert.equal(isResourceRoute(wordStoryPath(story.route) + 'reading.txt'), true, story.route);
  for (const object of graph.objects) {
    for (const leaf of ['record.json', 'source.xml']) {
      assert.equal(isResourceRoute(wordEvidencePath(object.route, leaf)), true, object.route);
    }
  }
});

test('长书签清单每条记录占一行，并保留最后一项的完整源定位', async () => {
  const count = 1200, body = Array.from({ length: count }, (_, i) => `<x:p><x:bookmarkStart x:id="${i}" x:name="词条${i}"/><x:bookmarkEnd x:id="${i}"/></x:p>`).join('');
  const graph = await buildGraph(zip(packageParts(body)));
  const leaf = projectWordMetadata(graph, { ...options, maxLines: count + 100 }, false);
  const meta = JSON.parse(leaf.lines.join('\n'));
  assert.deepEqual(meta.stories[0].attributes.bookmarks, graph.stories[0].attributes.bookmarks);
  assert.deepEqual(meta.stories[0].attributes.bookmarks.at(-1).locator.nodePath, [0, count - 1, 0]);
  assert.equal(leaf.lines.filter(line => line.includes('"nodePath"')).length, count + (leaf.raw.stories[0].locator ? 1 : 0));
  assert.throws(() => projectWordMetadata(graph, { ...options, maxOutputBytes: 3000 }, false), { code: 'DOCUMENT_TOO_LARGE' });
});

test('every document leaf and every object leaf of such a graph is projected with addresses of the grammar', async () => {
  const graph = await buildGraph(bytes);
  assert.ok(projectWordReading(graph, options).lines.length > 0);
  for (const leaf of ['index.txt', 'meta/objects/index.txt', 'issues.txt', 'meta/report.json', 'meta/source-map.json', 'meta/ir.json', 'review/reading.txt', 'review/changes.txt']) {
    assert.ok(projectWordResource(graph, leaf, options), leaf);
  }
  const index = projectWordResource(graph, 'meta/objects/index.txt', options).lines.join('\n');
  assert.match(index, /field-fragment .*meta\/objects\/body\/field-fragments\/1\/record\.json/);
  for (const story of graph.stories) assert.ok(projectWordResource(graph, wordStoryPath(story.route) + 'reading.txt', options), story.route);
  for (const object of graph.objects) {
    const path = wordEvidencePath(object.route);
    assert.equal(projectWordResource(graph, path, options).raw.object.sourceId, object.sourceId);
  }
});
