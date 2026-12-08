import test from 'node:test';
import assert from 'node:assert/strict';
import { MC, W_STRICT, W, R, R_STRICT, build, buildGraph, docx, issueCodes, objectsOf, sourceXmlOf, textOf } from './word-docx-fixture.js';
import { exportWordPortable, projectWord, projectWordResource } from '../dist/word-projector.js';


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

test('table reading retains direct cell backgrounds and keeps paragraph outline markers out of values', async () => {
  const paragraph = text => `<w:p><w:pPr><w:outlineLvl w:val="4"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const cell = (text, fill = '', theme = '') => `<w:tc><w:tcPr>${fill ? `<w:shd w:val="clear" w:fill="${fill}"${theme}/>` : ''}</w:tcPr>${paragraph(text)}</w:tc>`;
  const row = (...cells) => `<w:tr>${cells.join('')}</w:tr>`;
  const graph = await build(paragraph('Title') + `<w:tbl>${row(cell('Left'), cell('Right', 'FF0000', ' w:themeFill="accent1"'))}
    ${row(cell('1', '00b050'), cell('2', '00B050'))}${row(cell('3', '00B050'), cell('4', '00B050'))}</w:tbl>`);
  const options = { uri: route => `docio://fixture/${route}`, lineWidth: 160 };
  assert.deepEqual(projectWord(graph, options).lines,
    ['##### Title', '[cell background #00B050: r2c1:r3c2]', '[table 3x2]', '| Left | Right |', '| --- | --- |', '| 1 | 2 |', '| 3 | 4 |']);
  const cells = objectsOf(graph, 'cell');
  assert.deepEqual(cells.map(item => item.attributes.backgroundColor), [undefined, undefined, ...Array(4).fill('#00B050')]);
  assert.equal(objectsOf(graph, 'paragraph')[3].attributes.style.outlineLvl, '4');
  assert.deepEqual(projectWordResource(graph, `${cells[2].route}/reading.txt`, options).lines, ['1']);
  const [table] = objectsOf(graph, 'table');
  assert.equal(projectWordResource(graph, `${table.route}/data.json`, options).raw.table.data.table_cells[2].backgroundColor, '#00B050');
});

test('正文、隐藏和附属 story 的原生公式保留各自的阅读位置', async () => {
  const math = label => `<m:oMath><m:r><m:t>${label}</m:t></m:r></m:oMath>`;
  const g = await build(`<x:p>${math('x')}<x:r><x:rPr><x:vanish/></x:rPr>${math('h')}</x:r></x:p>`, {
    extra: { 'word/header.xml': `<x:hdr xmlns:x="${W}" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><x:p>${math('d')}</x:p></x:hdr>` },
    rels: [['h', R + 'header', 'header.xml', false]],
  });
  const eq = objectsOf(g, 'equation');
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

test('unlabelled title decoration stays in Word evidence outside the heading', async () => {
  const wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  const wps = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
  const decorative = '<a:extLst><a:ext><adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="true"/></a:ext></a:extLst>';
  const rule = (attrs = '', height = '9525', flag = '') => `<x:drawing xmlns:wp="${wp}" xmlns:wps="${wps}">
    <wp:anchor behindDoc="1"><wp:extent cx="5650865" cy="${height}"/><wp:wrapNone/><wp:docPr ${attrs}>${flag}</wp:docPr>
    <a:graphic><a:graphicData uri="${wps}"><wps:wsp><wps:spPr><a:prstGeom prst="rect"/></wps:spPr></wps:wsp></a:graphicData></a:graphic>
    </wp:anchor></x:drawing>`;
  const heading = (drawing, title = '') => `<x:p><x:pPr><x:outlineLvl x:val="0"/></x:pPr><x:r>${drawing}<x:t>${title}</x:t></x:r></x:p>`;
  const vmlRule = `<mc:AlternateContent><mc:Choice xmlns:wps="${wps}" Requires="wps">${rule()}</mc:Choice>
    <mc:Fallback><x:pict><v:rect style="position:absolute;width:444.95pt;height:.75pt;z-index:-15924736"/></x:pict></mc:Fallback></mc:AlternateContent>`;
  const bytes = docx(heading(rule(), 'Readable title') + heading(rule()) + heading(rule('descr="Meaningful shape"'), 'Diagram')
    + '<x:p><x:r>' + rule() + '<x:t>Body</x:t></x:r></x:p>' + heading(rule('', '127000', decorative), 'Explicit decoration')
    + heading(vmlRule, 'VML fallback')
    + heading(vmlRule.replace('<v:rect ', '<v:rect href="#legend" '), 'Linked rule')
    + heading(vmlRule.replace('<wp:docPr ', '<wp:docPr descr="Scale" '), 'Scale'));
  const graph = await buildGraph(bytes), drawings = objectsOf(graph, 'opaque');
  assert.deepEqual(drawings.map(drawing => drawing.attributes.drawingDecoration),
    ['behind-text-rule', 'behind-text-rule', undefined, 'behind-text-rule', 'source-flag', 'behind-text-rule', undefined, undefined]);
  assert.match(drawings[5].attributes.drawingResiduals[0].tag, /vml\}rect$/u);

  const options = { uri: route => `docio://fixture/${route}`, lineWidth: 160 };
  const result = projectWord(graph, options);
  const marker = index => `[drawing not rendered ${drawings[index].route}/recovery.txt]`;
  assert.deepEqual(result.lines, [
    '# Readable title', '# Diagram', marker(2), 'Body', marker(3), '# Explicit decoration', '# VML fallback',
    `# ${marker(6)}Linked rule`, `# ${marker(7)}Scale`,
  ]);
  assert.deepEqual(result.blocks.filter(block => block.heading).map(block => block.startLine), [1, 2, 6, 7, 8, 9]);
  assert.ok(result.references.some(ref => ref.uri === options.uri(`${drawings[0].route}/recovery.txt`) && !ref.inline));
  assert.ok(result.sourceMap.sources.some(source => source.sourceId === drawings[0].sourceId));
  assert.match((await sourceXmlOf(bytes, [drawings[0]])).get(drawings[0]), /prst="rect"/u);

  const portable = exportWordPortable(graph, 'reading.txt', options);
  assert.match(portable.html, /<h1>Readable title<\/h1>/u);
  assert.match(portable.markdown, /^# Readable title\n/u);
});

test('verified nonwrapping opaque drawings follow the paragraph without splitting decorated text', async () => {
  const wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  const wps = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
  const wordVml = 'urn:schemas-microsoft-com:office:word';
  const modern = (position, wrap) => `<x:drawing xmlns:wp="${wp}" xmlns:wps="${wps}"><wp:${position}>${wrap}
    <a:graphic><a:graphicData uri="${wps}"><wps:wsp/></a:graphicData></a:graphic>
    </wp:${position}></x:drawing>`;
  const vml = (type, style = '') => `<x:pict xmlns:w10="${wordVml}">
    <v:rect style="position:absolute;${style}"><w10:wrap type="${type}"/></v:rect></x:pict>`;
  const paragraph = drawing => `<x:p><x:r><x:rPr><x:u x:val="single"/></x:rPr><x:t>1234</x:t>
    ${drawing}<x:t>5678</x:t></x:r></x:p>`;
  const bytes = docx(paragraph(vml('none', 'mso-wrap-style:none') + modern('anchor', '<wp:wrapNone/>'))
    + paragraph(modern('inline', '')) + paragraph(modern('anchor', '<wp:wrapSquare/>'))
    + paragraph(vml('square')) + paragraph(vml('none', 'mso-wrap-style:square')));
  const graph = await buildGraph(bytes), drawings = objectsOf(graph, 'opaque');
  const anchorParagraphId = objectsOf(graph, 'paragraph')[0].sourceId;
  assert.deepEqual(drawings.map(drawing => drawing.attributes.layout?.basis),
    ['vml-wrap-none', 'drawingml-wrap-none', undefined, undefined, undefined, undefined]);
  assert.deepEqual(drawings.slice(0, 2).map(drawing => drawing.attributes.layout?.anchorParagraphId), [anchorParagraphId, anchorParagraphId]);
  const options = { uri: route => `docio://fixture/${route}`, lineWidth: 160 };
  const result = projectWord(graph, options);
  const marker = drawing => `[drawing not rendered ${drawing.route}/recovery.txt]`;
  assert.deepEqual(result.lines, ['<u>12345678</u>', ...drawings.slice(0, 2).map(marker),
    ...drawings.slice(2).map(drawing => `<u>1234</u>${marker(drawing)}<u>5678</u>`)]);
  assert.equal(graph.objects.filter(object => object.kind === 'text' && object.attributes.text === '1234').length, 5);
  for (const [index, drawing] of drawings.slice(0, 2).entries()) {
    assert.ok(result.references.some(ref => ref.uri === options.uri(`${drawing.route}/recovery.txt`)));
    assert.ok(result.sourceMap.spans.some(span => span.sourceId === drawing.sourceId && span.startLine === index + 2 && span.generated));
  }
  const sources = await sourceXmlOf(bytes, drawings.slice(0, 2));
  assert.match(sources.get(drawings[0]), /position:absolute/u);
  assert.match(sources.get(drawings[1]), /wrapNone/u);
  const portable = exportWordPortable(graph, 'reading.txt', options);
  assert.match(portable.markdown, /^<u>12345678<\/u>/u);
  assert.match(portable.html, /<u>12345678<\/u><br>/u);
});

test('Word groups single-paragraph textbox labels under their parent drawingLocator, records explicit savedPage, and strips headers/footers in isolated drawing DOCX', async () => {
  const wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  const wpg = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
  const wps = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
  const txbx = text => `<wps:wsp><wps:txbx><x:txbxContent><x:p><x:r><x:t>${text}</x:t></x:r></x:p></x:txbxContent></wps:txbx></wps:wsp>`;
  const drawing = `<x:drawing xmlns:wp="${wp}" xmlns:wpg="${wpg}" xmlns:wps="${wps}"><wp:inline>`
    + `<a:graphic><a:graphicData uri="${wpg}"><wpg:wgp><wps:wsp/>${txbx('A')}${txbx('B')}</wpg:wgp></a:graphicData></a:graphic>`
    + `</wp:inline></x:drawing>`;
  const body = `<x:p><x:r><x:t>Page 1 intro</x:t></x:r></x:p>`
    + `<x:p><x:r><x:lastRenderedPageBreak/>${drawing}<x:t>Question 1</x:t></x:r></x:p>`;
  const bytes = docx(body);
  const graph = await buildGraph(bytes);
  const opaque = objectsOf(graph, 'opaque')[0];
  assert.equal(opaque.attributes.savedPage, 2);
  const options = { uri: route => `docio://fixture/${route}`, lineWidth: 160 };
  const result = projectWord(graph, options);
  assert.ok(result.lines.some(line => line.includes('[drawing not rendered body/opaque/1/recovery.txt; saved-page 2; labels: "A", "B"]')));
  assert.ok(!result.lines.some(line => line === '[textbox: A]' || line === '[textbox: B]'));
  const { projectWordResource } = await import('../dist/word-projector.js');
  const rec = projectWordResource(graph, 'body/opaque/1/recovery.txt', options);
  assert.ok(rec.lines.some(line => line.includes('Saved pagination evidence: saved-page 2')));
  assert.ok(rec.lines.some(line => line.includes('body/opaque/1/image.png')));
  const { buildIsolatedDrawingDocx } = await import('../dist/word-opaque-render.js');
  const { unzipSync, zipSync, strFromU8, strToU8 } = await import('fflate');
  const entries = unzipSync(new Uint8Array(bytes));
  const rawXml = strFromU8(entries['word/document.xml']).replace('</x:body>', '<x:sectPr><x:footerReference x:type="default" r:id="rId9"/></x:sectPr></x:body>');
  entries['word/document.xml'] = strToU8(rawXml);
  const withFooter = Buffer.from(zipSync(entries));
  const isolated = buildIsolatedDrawingDocx(withFooter, '<x:drawing/>', 10 * 1024 * 1024);
  const isoXml = strFromU8(unzipSync(new Uint8Array(isolated))['word/document.xml']);
  assert.ok(isoXml.includes('<x:p><x:r><x:drawing/></x:r></x:p>'));
  assert.ok(!isoXml.includes('footerReference'));
});
