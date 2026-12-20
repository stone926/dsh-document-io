import test from 'node:test';
import assert from 'node:assert/strict';
import { MC, W_STRICT, W, R, R_STRICT, build, buildGraph, docx, issueCodes, objectsOf, sourceXmlOf, textOf } from './word-docx-fixture.js';
import { exportWordPortable, projectWord, projectWordResource } from '../dist/word/word-projector.js';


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
  assert.deepEqual(projectWordResource(graph, 'meta/objects/' + cells[2].route + '/reading.txt', options).lines, ['1']);
  const [table] = objectsOf(graph, 'table');
  assert.equal(projectWordResource(graph, 'meta/tables/1/record.json', options).raw.table.data.table_cells[2].backgroundColor, '#00B050');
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

test('unsupported compatibility content is one unresolved object, not text found by scanning', async () => {
  const body = '<x:p><x:r><x:t>A</x:t></x:r><mc:AlternateContent><mc:Choice Requires="new" xmlns:new="urn:unsupported">'
    + '<new:shape><x:t>do not flatten</x:t></new:shape></mc:Choice></mc:AlternateContent><x:r><x:t>B</x:t></x:r></x:p>';
  const bytes = docx(body), graph = await buildGraph(bytes);
  assert.equal(textOf(graph), 'AB');
  assert.ok(issueCodes(graph).has('COMPATIBILITY_UNRESOLVED'));
  const unresolved = objectsOf(graph, 'unresolved');
  assert.equal(unresolved.length, 1);
  assert.equal(unresolved[0].attributes.sourceXmlKind, 'reserialized-fragment');
  assert.match((await sourceXmlOf(bytes, unresolved)).get(unresolved[0]), /do not flatten/);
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
  const residual = objectsOf(graph, 'drawing');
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
  const graph = await buildGraph(bytes), drawings = objectsOf(graph, 'drawing');
  assert.deepEqual(drawings.map(drawing => drawing.attributes.drawingDecoration),
    ['behind-text-rule', 'behind-text-rule', undefined, 'behind-text-rule', 'source-flag', 'behind-text-rule', undefined, undefined]);
  assert.match(drawings[5].attributes.drawingResiduals[0].tag, /vml\}rect$/u);

  const options = { uri: route => `docio://fixture/${route}`, lineWidth: 160 };
  const result = projectWord(graph, options);
  const marker = index => `[drawing figures/${drawings[index].attributes.figureIndex}]`;
  assert.deepEqual(result.lines, [
    '# Readable title', '# Diagram', marker(2), 'Body', marker(3), '# Explicit decoration', '# VML fallback',
    `# ${marker(6)}Linked rule`, `# ${marker(7)}Scale`,
  ]);
  assert.deepEqual(result.blocks.filter(block => block.heading).map(block => block.startLine), [1, 2, 6, 7, 8, 9]);
  assert.ok(result.references.some(ref => ref.uri === options.uri(`meta/objects/${drawings[0].route}/record.json`) && !ref.inline));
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
  const graph = await buildGraph(bytes), drawings = objectsOf(graph, 'drawing');
  const anchorParagraphId = objectsOf(graph, 'paragraph')[0].sourceId;
  assert.deepEqual(drawings.map(drawing => drawing.attributes.layout?.basis),
    ['vml-wrap-none', 'drawingml-wrap-none', undefined, undefined, undefined, undefined]);
  assert.deepEqual(drawings.slice(0, 2).map(drawing => drawing.attributes.layout?.anchorParagraphId), [anchorParagraphId, anchorParagraphId]);
  const options = { uri: route => `docio://fixture/${route}`, lineWidth: 160 };
  const result = projectWord(graph, options);
  const marker = drawing => `[drawing figures/${drawing.attributes.figureIndex}]`;
  assert.deepEqual(result.lines, ['<u>12345678</u>', ...drawings.slice(0, 2).map(marker),
    ...drawings.slice(2).map(drawing => `<u>1234</u>${marker(drawing)}<u>5678</u>`)]);
  assert.equal(graph.objects.filter(object => object.kind === 'text' && object.attributes.text === '1234').length, 5);
  for (const [index, drawing] of drawings.slice(0, 2).entries()) {
    assert.ok(result.references.some(ref => ref.uri === options.uri(`meta/objects/${drawing.route}/record.json`)));
    assert.ok(result.sourceMap.spans.some(span => span.sourceId === drawing.sourceId && span.startLine === index + 2 && span.generated));
  }
  const sources = await sourceXmlOf(bytes, drawings.slice(0, 2));
  assert.match(sources.get(drawings[0]), /position:absolute/u);
  assert.match(sources.get(drawings[1]), /wrapNone/u);
  const portable = exportWordPortable(graph, 'reading.txt', options);
  assert.match(portable.markdown, /^<u>12345678<\/u>/u);
  assert.match(portable.html, /<u>12345678<\/u><br>/u);
});

test('Word groups single-paragraph textbox labels under their parent drawingLocator, records explicit savedPage, and normalizes isolated drawing DOCX', async () => {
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
  const item = objectsOf(graph, 'drawing')[0];
  assert.equal(item.attributes.savedPage, 2);
  const options = { uri: route => `docio://fixture/${route}`, lineWidth: 160 };
  const result = projectWord(graph, options);
  assert.ok(result.lines.some(line => line.includes('[drawing figures/1; labels: "A", "B"]')));
  assert.ok(!result.lines.some(line => line === '[textbox: A]' || line === '[textbox: B]'));
  const { projectWordResource } = await import('../dist/word/word-projector.js');
  const rec = projectWordResource(graph, 'meta/objects/body/drawings/1/record.json', options);
  assert.ok(rec.lines.some(line => line.includes('Saved pagination evidence: saved-page 2')));
  assert.ok(rec.lines.some(line => line.includes('figures/1/image.png')));
  const { buildIsolatedDrawingDocx, normalizeDrawingForIsolatedCanvas } = await import('../dist/word/word-drawing-render.js');
  const { unzipSync, zipSync, strFromU8, strToU8 } = await import('fflate');
  const entries = unzipSync(new Uint8Array(bytes));
  const rawXml = strFromU8(entries['word/document.xml']).replace('</x:body>', '<x:sectPr><x:footerReference x:type="default" r:id="rId9"/></x:sectPr></x:body>');
  entries['word/document.xml'] = strToU8(rawXml);
  const withFooter = Buffer.from(zipSync(entries));
  const floatingDrawing = `<x:drawing><wp:anchor><wp:positionH relativeFrom="page"><wp:posOffset>5000000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>9000000</wp:posOffset></wp:positionV></wp:anchor></x:drawing>`;
  const isolated = buildIsolatedDrawingDocx(withFooter, floatingDrawing, 10 * 1024 * 1024);
  const isoXml = strFromU8(unzipSync(new Uint8Array(isolated))['word/document.xml']);
  assert.ok(isoXml.includes('<wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH>'));
  assert.ok(isoXml.includes('<wp:positionV relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionV>'));
  assert.ok(!isoXml.includes('footerReference'));
  const vmlNorm = normalizeDrawingForIsolatedCanvas('<w:pict><v:group style="position:absolute;margin-left:120pt;margin-top:450pt;width:100pt;height:80pt"><v:shape style="left:10;top:20;width:30;height:30"/></v:group></w:pict>');
  assert.ok(!vmlNorm.includes('margin-left:120pt'));
  assert.ok(!vmlNorm.includes('margin-top:450pt'));
  assert.ok(vmlNorm.includes('left:10;top:20'));
});

test('Word projects embedded OOXML charts and SmartArt diagrams using shared parsers', async () => {
  const wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  const a = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const c = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
  const dgm = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
  const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const chartXml = `<c:chartSpace xmlns:c="${c}" xmlns:a="${a}"><c:chart>`
    + `<c:title><c:tx><c:rich><a:p><a:r><a:t>Word Sales</a:t></a:r></a:p></c:rich></c:tx></c:title>`
    + `<c:plotArea><c:barChart><c:ser><c:tx><c:v>Units</c:v></c:tx>`
    + `<c:cat><c:strRef><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>Jan</c:v></c:pt><c:pt idx="1"><c:v>Feb</c:v></c:pt></c:strCache></c:strRef></c:cat>`
    + `<c:val><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>25</c:v></c:pt></c:numCache></c:numRef></c:val>`
    + `</c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
  const diagramXml = `<dgm:dataModel xmlns:dgm="${dgm}" xmlns:a="${a}"><dgm:ptLst>`
    + `<dgm:pt modelId="root" type="doc"/>`
    + `<dgm:pt modelId="p1"><dgm:t><a:p><a:r><a:t>Plan</a:t></a:r></a:p></dgm:t></dgm:pt>`
    + `<dgm:pt modelId="p2"><dgm:t><a:p><a:r><a:t>Build</a:t></a:r></a:p></dgm:t></dgm:pt>`
    + `</dgm:ptLst><dgm:cxnLst><dgm:cxn srcId="root" destId="p1" srcOrd="0"/><dgm:cxn srcId="p1" destId="p2" srcOrd="0"/></dgm:cxnLst></dgm:dataModel>`;
  const body = `<x:p><x:r><x:drawing xmlns:wp="${wp}" xmlns:c="${c}" xmlns:r="${r}"><wp:inline><a:graphic><a:graphicData uri="${c}"><c:chart r:id="rChart1"/></a:graphicData></a:graphic></wp:inline></x:drawing></x:r></x:p>`
    + `<x:p><x:r><x:drawing xmlns:wp="${wp}" xmlns:dgm="${dgm}" xmlns:r="${r}"><wp:inline><a:graphic><a:graphicData uri="${dgm}"><dgm:relIds r:dm="rDgm1"/></a:graphicData></a:graphic></wp:inline></x:drawing></x:r></x:p>`;
  const bytes = docx(body, {
    extra: { 'word/charts/chart1.xml': chartXml, 'word/diagrams/data1.xml': diagramXml },
    rels: [
      ['rChart1', `${r}/chart`, 'charts/chart1.xml', false],
      ['rDgm1', `${r}/diagramData`, 'diagrams/data1.xml', false],
    ],
  });
  const graph = await buildGraph(bytes);
  const options = { uri: route => `docio://fixture/${route}`, lineWidth: 160 };
  const result = projectWord(graph, options);
  const joined = result.lines.join('\n');
  assert.ok(joined.includes('[chart: Word Sales; bar; cached values; drawings/1]'));
  assert.ok(joined.includes('| Jan | 10 |'));
  assert.ok(joined.includes('| Feb | 25 |'));
  assert.ok(joined.includes('[diagram · drawings/2]'));
  assert.ok(joined.includes('- Plan'));
  assert.ok(joined.includes('  - Build'));
});

test('DrawingML and binary arrows require the same origin and an unambiguous placement', async () => {
  const sample = `<w:p><w:r><w:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
    xmlns:s="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wp:anchor>
      <wp:positionH relativeFrom="column"><wp:posOffset>304800</wp:posOffset></wp:positionH>
      <wp:positionV relativeFrom="paragraph"><wp:posOffset>165100</wp:posOffset></wp:positionV>
      <wp:extent cx="317500" cy="0"/><wp:wrapNone/><a:graphic><a:graphicData><s:wsp><s:spPr>
        <a:xfrm><a:ext cx="317500" cy="0"/></a:xfrm><a:prstGeom prst="line"/>
        <a:ln><a:tailEnd type="triangle"/></a:ln></s:spPr></s:wsp></a:graphicData></a:graphic>
    </wp:anchor></w:drawing><w:t>X(a)      Y(b)</w:t></w:r></w:p>`;
  const view = async body => projectWord(await build(body), { uri: route => 'docio://doc/' + route }).lines;
  assert.deepEqual(await view(sample), ['X(a) → Y(b)']);
  assert.match((await view(sample.replace('relativeFrom="column"', 'relativeFrom="page"'))).join('\n'), /floating arrow →/);
});

test('Word canvas keeps anonymous endpoints, explicit arrows and independent branch labels', async () => {
  const wps = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
  const shape = (id, label = '') => `<s:wsp><s:cNvPr id="${id}"/><s:spPr><a:prstGeom prst="rect"/></s:spPr>${label ?
    `<s:txbx><w:txbxContent><w:p><w:r><w:t>${label}</w:t></w:r></w:p></w:txbxContent></s:txbx>` : ''}</s:wsp>`;
  const graph = await build(`<w:p><w:r><w:drawing xmlns:s="${wps}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
    ${shape(1, 'Start')}${shape(2)}${shape(4,'Yes')}
    <s:wsp><s:cNvPr id="3"/><s:cNvCnPr><a:stCxn id="1" idx="0"/><a:endCxn id="2" idx="3"/></s:cNvCnPr>
    <s:spPr><a:ln><a:tailEnd type="triangle"/></a:ln></s:spPr></s:wsp>
    </w:drawing></w:r></w:p>`);
  const options = { uri: route => 'docio://drawing.docx/' + route, lineWidth: 180 };
  const reading = projectWord(graph, options);
  assert.match(reading.lines.join('\n'), /\[diagram drawings\/1\]\n```mermaid/u);
  assert.ok(!reading.alerts.some(alert => alert.code === 'DRAWING_CONTENT_UNSUPPORTED'));
  assert.match(reading.markdown, /```mermaid\nflowchart/u);
  assert.match(reading.html, /<pre><code class="language-mermaid">flowchart/u);
  const detail = projectWordResource(graph, 'drawings/1/reading.txt', options);
  assert.ok(detail.lines.includes('  n1["Start"] --> n2["[unnamed rectangle 1]"]'));
  assert.equal(detail.alerts.find(a => a.code === 'WORD_DRAWING_PREVIEW')?.params.route, 'drawings/1/image.png');
  assert.ok(detail.lines.includes('Independent text · "Yes"'));
  assert.doesNotMatch(detail.lines.join('\n'), /#\d|-->\|/u);
  assert.equal(detail.raw.edges[0].start.site, 0);
  assert.equal(detail.raw.edges[0].label, undefined);
});

test('canvas sketches map group coordinates and show only visible geometry without inventing bindings', async () => {
  const graphic = `<w:p><w:r><w:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
      xmlns:s="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
      xmlns:c="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"
      xmlns:g="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">
    <wp:inline><wp:extent cx="635000" cy="317500"/><a:graphic><a:graphicData><c:wpc>
      <g:wgp><g:grpSpPr><a:xfrm flipH="1"><a:off x="0" y="0"/><a:ext cx="635000" cy="317500"/>
        <a:chOff x="20" y="42"/><a:chExt cx="100" cy="50"/></a:xfrm></g:grpSpPr>
        <s:wsp><s:cNvPr id="123456789"/><s:cNvCnPr/><s:spPr><a:xfrm><a:off x="40" y="52"/><a:ext cx="60" cy="0"/></a:xfrm>
          <a:prstGeom prst="line"/><a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:tailEnd type="triangle"/></a:ln></s:spPr></s:wsp>
        <s:wsp><s:cNvPr id="2"/><s:spPr><a:xfrm><a:off x="20" y="42"/><a:ext cx="10" cy="20"/></a:xfrm>
          <a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="c10000"/></a:solidFill><a:ln><a:noFill/></a:ln></s:spPr></s:wsp>
        <s:wsp><s:cNvPr id="3"/><s:spPr><a:xfrm><a:off x="30" y="62"/><a:ext cx="5" cy="5"/></a:xfrm>
          <a:prstGeom prst="ellipse"/><a:noFill/><a:ln><a:noFill/></a:ln></s:spPr></s:wsp>
      </g:wgp>
    </c:wpc></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
  const options = { uri: route => 'docio://canvas/' + route, lineWidth: 150 };
  const detail = async xml => {
    const graph = await build(xml);
    const view = projectWord(graph, options);
    const result = projectWordResource(graph, 'drawings/1/reading.txt', options);
    const text = [...view.lines, ...result.lines].join('\n');
    assert.doesNotMatch(text, /123456789|mermaid/);
    return { text, data: result.raw };
  };
  const { text, data } = await detail(graphic);
  assert.match(text, /arrow ←/);
  assert.doesNotMatch(text, /ellipse|unresolved|Unbound/);
  assert.deepEqual(data.items[0].bounds, [800, 100, 200, 100]);
  assert.equal(data.items[1].fill, 0xc10000);
  const broken = await detail(graphic.replace('cx="100"', 'cx="0"'));
  assert.match(broken.text, /1 unbound stroke/);
  assert.doesNotMatch(broken.text, /←|→/);
  const partial = await detail(graphic.replace('<s:cNvCnPr/>', '<s:cNvCnPr><a:stCxn id="2" idx="1"/></s:cNvCnPr>'));
  assert.match(partial.text, /unknown endpoint/);
  assert.equal(partial.data.unresolved[0].start.id, 2);
});

test('a selected VML picture keeps InkML trace and transformation evidence from its own alternate', async () => {
  const alt = `<w:p><w:r><mc:AlternateContent>
   <mc:Choice Requires="wpi" xmlns:wpi="http://schemas.microsoft.com/office/word/2010/wordprocessingInk">
    <w:drawing><w14:contentPart xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" r:id="ink">
    <w14:xfrm><a:off x="3" y="4"/><a:ext cx="2520" cy="1440"/></w14:xfrm>
    </w14:contentPart></w:drawing></mc:Choice>
   <mc:Fallback><w:pict><v:shape><v:imagedata r:id="pic"/></v:shape></w:pict></mc:Fallback>
   </mc:AlternateContent></w:r></w:p>`;
  const bytes = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC','base64');
  const graph = await build(alt + '<w:p><w:r><w:pict><v:shape><v:imagedata r:id="pic"/></v:shape></w:pict></w:r></w:p>', {
    extra: { 'word/media/ink.png': bytes, 'word/ink/data.xml':
      '<ink xmlns="http://www.w3.org/2003/InkML"><trace>1 2</trace><trace>3 4</trace></ink>' },
    rels: [['pic', R+'image', 'media/ink.png', false], ['ink', R+'customXml', 'ink/data.xml', false]],
  });
  const [one, two] = objectsOf(graph, 'picture');
  assert.equal(one.attributes.ink.traces, 2);
  assert.equal(one.attributes.ink.transform.extent.cy, '1440');
  assert.equal(one.attributes.ink.previewPart, 'word/media/ink.png');
  assert.equal(two.attributes.ink, undefined);
});

test('top and bottom wrapping keeps the full heading before the anchored drawing', async () => {
  const wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  const wps = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
  const bytes = docx(`<x:p><x:pPr><x:outlineLvl x:val="0"/></x:pPr><x:r><x:t>4. </x:t>
    <x:drawing xmlns:wp="${wp}" xmlns:wps="${wps}"><wp:anchor><wp:wrapTopAndBottom/>
    <a:graphic><a:graphicData uri="${wps}"><wps:wsp/></a:graphicData></a:graphic></wp:anchor></x:drawing>
    <x:t>Source heading</x:t></x:r></x:p>`);
  const graph = await buildGraph(bytes);
  const [drawing] = objectsOf(graph, 'drawing');
  assert.equal(drawing.attributes.layout.wrapping, 'top-and-bottom');
  const result = projectWord(graph, { uri: route => 'docio://fixture/' + route, lineWidth: 180 });
  assert.match(result.lines[0], /4\. Source heading$/);
  assert.match(result.lines[1], /^\[drawing figures\//);
  assert.ok(result.sourceMap.spans.some(s => s.sourceId === drawing.sourceId && s.startLine === 2 && s.generated));
});
