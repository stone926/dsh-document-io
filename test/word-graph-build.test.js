import test from 'node:test';
import assert from 'node:assert/strict';
import { MC, W_STRICT, W, R, R_STRICT, build, buildGraph, docx, issueCodes, mathStandIn, objectsOf, sourceXmlOf, textOf } from './word-docx-fixture.js';


test('相同的段落和 run 格式共享不可变样式，编号计数属于各自出现位置', async () => {
  const numbered = '<x:p><x:pPr><x:numPr><x:numId x:val="3"/></x:numPr></x:pPr><x:r><x:t>I</x:t></x:r></x:p>';
  const plain = '<x:p><x:r><x:rPr><x:rFonts x:ascii="Symbol"/></x:rPr><x:t>123</x:t></x:r></x:p>';
  const numbering = `<x:numbering xmlns:x="${W}"><x:abstractNum x:abstractNumId="5"><x:lvl x:ilvl="0"><x:numFmt x:val="decimal"/><x:lvlText x:val="%1."/></x:lvl></x:abstractNum><x:num x:numId="3"><x:abstractNumId x:val="5"/></x:num></x:numbering>`;
  const graph = await build(plain + plain + numbered + numbered, { extra: { 'word/num.xml': numbering }, rels: [['n', R+'numbering', 'num.xml', false]] });
  const paragraphs = objectsOf(graph, 'paragraph'), texts = objectsOf(graph, 'text');
  assert.equal(paragraphs[0].attributes.style, paragraphs[1].attributes.style);
  assert.equal(texts[0].attributes.style, texts[1].attributes.style);
  assert.ok(Object.isFrozen(texts[1].attributes.style.fonts));
  assert.deepEqual(paragraphs.slice(2).map(p => p.attributes.resolvedMarker), ['1.', '2.']);
});

test('正文、隐藏和附属 story 的原生公式保留各自的阅读位置', async () => {
  const math = label => `<m:oMath><m:r><m:t>${label}</m:t></m:r></m:oMath>`, converter = mathStandIn();
  const g = await build(`<x:p>${math('x')}<x:r><x:rPr><x:vanish/></x:rPr>${math('h')}</x:r></x:p>`, {
    extra: { 'word/header.xml': `<x:hdr xmlns:x="${W}" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><x:p>${math('d')}</x:p></x:hdr>` },
    rels: [['h', R + 'header', 'header.xml', false]], convertMath: converter,
  });
  const eq = objectsOf(g, 'equation');
  assert.equal(converter.requests.length, 0);
  assert.deepEqual(eq.map(o => g.representations.find(rep => rep.sourceId === o.sourceId && rep.role === 'reading').text), ['x', 'h', 'd']);
  assert.equal(eq[1].attributes.disposition, 'excluded'); assert.ok(eq[2].route.startsWith('headers/'));
  assert.ok(eq.every(o => o.representationIds.length));
});

for (const [name, w, r] of [['transitional', W, R], ['strict', W_STRICT, R_STRICT]]) {
  test(`a ${name} package with a nonstandard main part keeps fixed source paths`, async () => {
    const graph = await build('<x:p><x:pPr/><x:r><x:t>same</x:t><x:t>same</x:t></x:r></x:p><x:p/>', { main: 'docs/main.xml', w, r });
    assert.equal(graph.source.mainPart, 'docs/main.xml');
    assert.deepEqual(objectsOf(graph, 'text').map(object => object.locator.nodePath), [[0, 0, 1, 0], [0, 0, 1, 1]]);
    assert.deepEqual(objectsOf(graph, 'paragraph').map(object => object.route), ['body/paragraphs/1', 'body/paragraphs/2']);
    assert.equal(textOf(graph), 'samesame');
    assert.equal(new Set(graph.objects.map(object => object.sourceId)).size, graph.objects.length);
  });
}

test('alternate content selects one branch and keeps the place of the others', async () => {
  const graph = await build('<x:p><mc:AlternateContent><mc:Choice Requires="a"><x:r><x:t>choice</x:t></x:r></mc:Choice>'
    + '<mc:Fallback><x:r><x:t>fallback</x:t></x:r></mc:Fallback></mc:AlternateContent></x:p>');
  assert.equal(textOf(graph), 'choice');
  assert.equal(graph.inventory.branches.length, 1);
  const [branch] = graph.inventory.branches;
  assert.equal(branch.selection, 'supported-requires');
  assert.equal(branch.alternatives[1].disposition, 'alternative-evidence');
  assert.deepEqual(objectsOf(graph, 'text')[0].locator.nodePath, [0, 0, 0, 0, 0, 0]);
});

test('unsupported compatibility content is one opaque object, not text found by scanning', async () => {
  const body = '<x:p><x:r><x:t>A</x:t></x:r><mc:AlternateContent><mc:Choice Requires="new" xmlns:new="urn:unsupported">'
    + '<new:shape><x:t>do not flatten</x:t></new:shape></mc:Choice></mc:AlternateContent><x:r><x:t>B</x:t></x:r></x:p>';
  const bytes = docx(body), graph = await buildGraph(bytes);
  assert.equal(textOf(graph), 'AB');
  assert.ok(issueCodes(graph).has('COMPATIBILITY_UNRESOLVED'));
  const opaque = objectsOf(graph, 'opaque');
  assert.equal(opaque.length, 1);
  assert.equal(opaque[0].attributes.sourceXmlKind, 'reserialized-fragment');
  assert.match((await sourceXmlOf(bytes, opaque)).get(opaque[0]), /do not flatten/);
});

test('a textbox is a story of its own and its text is read once', async () => {
  const graph = await build('<x:p><x:r><x:t>outside</x:t><x:pict><v:shape><v:textbox><x:txbxContent><x:p><x:r><x:t>inside</x:t></x:r></x:p>'
    + '</x:txbxContent></v:textbox></v:shape></x:pict></x:r></x:p>');
  assert.equal(textOf(graph), 'outsideinside');
  assert.equal(objectsOf(graph, 'textbox').length, 1);
  assert.deepEqual(objectsOf(graph, 'paragraph').map(object => object.route), ['body/paragraphs/1', 'textboxes/1/paragraphs/1']);
  const [anchor] = objectsOf(graph, 'textbox');
  assert.deepEqual(anchor.childIds, []);
  const story = graph.stories.find(item => item.id === anchor.attributes.storyRef);
  assert.equal(story.kind, 'textbox');
  assert.equal(story.rootIds.length, 1);
});

test('a floating VML textbox records the paragraph it is anchored in', async () => {
  const graph = await build('<x:p><x:r><x:pict><v:group style="position:absolute;top:12pt"><v:shape><v:textbox><x:txbxContent><x:p><x:r><x:t>label</x:t></x:r></x:p>'
    + '</x:txbxContent></v:textbox></v:shape></v:group></x:pict><x:t>question</x:t></x:r></x:p>');
  const { layout } = objectsOf(graph, 'textbox')[0].attributes;
  assert.equal(layout.kind, 'floating');
  assert.equal(layout.anchorParagraphId, objectsOf(graph, 'paragraph')[0].sourceId);
  assert.equal(layout.absolutePosition, 'unverified');
});

test('a grouped plot keeps one residual responsibility and every textbox', async () => {
  const labels = ['t', 'x', 'O', 'A'].map(label =>
    `<v:shape type="#textbox"><v:textbox><x:txbxContent><x:p><x:r><x:t>${label}</x:t></x:r></x:p></x:txbxContent></v:textbox></v:shape>`).join('');
  const geometry = '<v:shape path="m0,2000c66,1883,133,1767,200,1653e"/>'
    + Array.from({ length: 8 }, (_, i) => `<v:line from="0,${i}" to="100,${i}"><v:stroke endarrow="block"/></v:line>`).join('');
  const graph = await build(`<x:p><x:r><x:pict><v:group>${geometry}${labels}</v:group></x:pict></x:r></x:p>`);
  assert.equal(textOf(graph), 'txOA');
  assert.equal(objectsOf(graph, 'textbox').length, 4);
  const residual = objectsOf(graph, 'opaque');
  assert.equal(residual.length, 1);
  const [object] = residual, entities = object.attributes.drawingResiduals;
  assert.equal(entities.length, 9);
  assert.equal(new Set(entities.map(entity => entity.locator.nodePath.join('/'))).size, 9);
  assert.ok(entities.every(entity => entity.kind === 'vector-shape'));
  assert.ok(entities.every(entity => entity.sourceXml === undefined && entity.locator.part === 'word/document.xml'));
  assert.equal(object.attributes.disposition, 'unresolved');
  assert.equal(graph.coverage.dispositions.unresolved, 1);
  assert.deepEqual(graph.issues.filter(issue => issue.sourceId === object.sourceId).map(issue => issue.code), ['DRAWING_CONTENT_UNSUPPORTED']);
});
