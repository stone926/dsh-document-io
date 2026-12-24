import assert from 'node:assert/strict';
import test from 'node:test';
import { build, objectsOf } from './word-docx-fixture.js';
import { projectWord, projectWordResource } from '../dist/word/word-projector.js';
import { vmlPath } from '../dist/word/word-vml-path.js';

const options = { uri: route => 'docio://fixture.docx/' + route, lineWidth: 200 };
const pict = xml => `<x:p><x:r><x:pict>${xml}</x:pict></x:r></x:p>`;

test('a vector-only placeholder is distinct from a missing or broken VML image', async () => {
  const property = '<v:imagedata o:title=""/>';
  const drawing = await build(pict(`<v:group><v:line from="0,0" to="0,20">${property}</v:line>
    <v:shape type="#_x0000_t202">${property}<v:textbox><x:txbxContent><x:p><x:r><x:t>Center</x:t></x:r></x:p></x:txbxContent></v:textbox></v:shape>
    <v:shape o:spt="3">${property}</v:shape></v:group>`));
  assert.equal(objectsOf(drawing, 'picture').length, 0);
  assert.equal(objectsOf(drawing, 'drawing').length, 1);
  assert.match(projectWord(drawing, options).lines.join(' '), /Center/);
  const controls = await build([
    `<v:shape type="#_x0000_t75">${property}</v:shape>`, `<v:shape>${property}</v:shape>`,
    '<v:rect><v:imagedata r:id="missing"/></v:rect>', '<v:oval><v:imagedata o:title="Map"/></v:oval>',
    `<v:rect><v:fill type="frame"/>${property}</v:rect>`,
  ].map(pict).join(''));
  assert.equal(objectsOf(controls, 'picture').length, 5);
  assert.equal(controls.issues.filter(issue => issue.code === 'IMAGE_EXTERNAL_OR_MISSING').length, 5);
});

const line = (attrs = '', stroke = '') => `<v:line from="20pt,10pt" to="100pt,10pt" ${attrs}>${stroke}</v:line>`;
const drawing = (height = 0, extra = '') => `<x:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
    xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
  <wp:anchor><wp:extent cx="1016000" cy="${height}"/><wp:docPr id="2227" name="Line 2227" ${extra}/>
    <a:graphic><a:graphicData><wps:wsp><wps:cNvCnPr/><wps:spPr>
      <a:xfrm><a:ext cx="1016240" cy="${height}"/></a:xfrm><a:prstGeom prst="line"/><a:ln w="12700"/>
    </wps:spPr></wps:wsp></a:graphicData></a:graphic>
  </wp:anchor></x:drawing>`;
const alternate = (modern, fallback) => `<x:p><x:r><mc:AlternateContent>
  <mc:Choice xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" Requires="wps">${modern}</mc:Choice>
  <mc:Fallback><x:pict>${fallback}</x:pict></mc:Fallback>
</mc:AlternateContent></x:r></x:p>`;

test('simple vectors agree across both branches at twip precision and repeated markers preserve their owners', async () => {
  const caption = '<x:p><x:r><x:t>Label</x:t><x:pict>' + line() + '</x:pict><x:pict>' + line()
    + '</x:pict><x:pict><v:rect style="width:30pt;height:5pt" fillcolor="#204461" stroked="f"/></x:pict></x:r></x:p>';
  const graph = await build(alternate(drawing(), line()) + caption
    + pict('<v:line from="3pt,1pt" to="21pt,10pt" style="flip:x y"><v:stroke endarrow="block"/></v:line>'));
  const out = projectWord(graph, options);
  assert.deepEqual(out.lines, ['[horizontal line]', 'Label[shapes · horizontal line ×2 · blue rectangle]', '[arrow ↖]']);
  const sources = objectsOf(graph, 'drawing');
  assert.equal(sources.length, 5);
  for (const object of sources) assert.ok(out.sourceMap.spans.some(s => s.sourceId === object.sourceId && s.generated));
  assert.doesNotMatch(out.markdown, /2227|unresolved/);
  assert.match(out.html, /horizontal line ×2/);
});

test('inconsistent or complex alternate geometry, author labels and invisible lines are kept for inspection', async () => {
  const graph = await build(alternate(drawing(1), line()) + alternate(drawing(), line('', '<v:stroke endarrow="block"/>'))
    + alternate(drawing(0, 'descr="Temperature"'), line()) + pict(line('stroked="f"')) + pict(line('style="rotation:65536f"'))
    + pict(line('href="story"')) + pict(line('', '<v:textbox/>')));
  assert.ok(objectsOf(graph, 'drawing').every(object => !object.attributes.drawingKind));
  assert.doesNotMatch(projectWord(graph, options).lines.join(' '), /\[horizontal line\]/u);
});

test('a thin VML separator with wrap placement is a line, preserving author and paint exceptions', async () => {
  const rule = (attrs = '', children = '') => `<v:rect style="position:absolute;width:456.6pt;height:.7pt;z-index:-1" fillcolor="black" stroked="f" ${attrs}>
    <w10:wrap xmlns:w10="urn:schemas-microsoft-com:office:word" anchorx="page" anchory="page"/>${children}</v:rect>`;
  const document = await build(pict(rule()) + pict(rule('alt="Scale"')) + pict(rule('', '<v:fill type="gradient"/>'))
    + pict(rule('opacity="0"')) + pict(rule('href="link"')));
  const [simple, ...complex] = objectsOf(document, 'drawing');
  assert.equal(simple.attributes.drawingKind, 'primitive');
  assert.equal(simple.attributes.drawingDecoration, 'behind-text-rule');
  assert.equal(projectWord(document, options).lines[0], '[floating horizontal line]');
  assert.ok(complex.every(x => !x.attributes.drawingKind));
});

test('floating arrows stay apart from prose and repeated horizontal line anchors share a table legend', async () => {
  const arrow = line('style="position:absolute"', '<v:stroke endarrow="block"/>');
  const stem = `<x:p><x:r><x:pict>${arrow}</x:pict><x:t>First answer</x:t></x:r></x:p>`;
  const source = extra => `<x:tbl><x:tr>${['Name', 'Class', 'Signature'].map(label =>
    `<x:tc><x:p><x:r><x:pict>${line()}</x:pict><x:t>${label}${extra}</x:t></x:r></x:p></x:tc>`).join('')}</x:tr></x:tbl>`;
  const out = projectWord(await build(stem + source('')), options);
  assert.deepEqual(out.lines.slice(0, 4), ['[floating arrow →]', 'First answer', '[table 1x3 · ─ line anchor]', '| ─Name | ─Class | ─Signature |']);
  assert.match(out.html, /horizontal line/);
  const literal = projectWord(await build(source('─')), options).lines.join(' ');
  assert.doesNotMatch(literal, /line anchor/);
  assert.match(literal, /\[horizontal line\]Name─/);
});

test('VML links labels by occurrence through nested spaces, even with duplicate Office IDs and formatted units', async () => {
  const frame = (x, y, s) => `<v:shape id="repeat" o:spid="_x0000_s2044468584" type="#_x0000_t202"
    style="position:absolute;left:${x};top:${y};width:60;height:60"><v:textbox><x:txbxContent><x:p>${
      Array.from(s).map(c => `<x:r><x:rPr><x:i/><x:color x:val="000000"/></x:rPr><x:t>${c}</x:t></x:r>`).join('')
    }</x:p></x:txbxContent></v:textbox></v:shape>`;
  const axis = (start, end) => `<v:line from="${start}" to="${end}"><v:stroke endarrow="classic"/></v:line>`;
  const body = pict(`<v:group style="width:100pt;height:100pt" coordorigin="200,100" coordsize="3000,3000">
    <v:group style="left:200;top:100;width:3000;height:3000" coordsize="1000,1000">
    ${axis('100,800', '980,800')}${axis('100,800', '100,20')}
    ${frame(920,800,'t/s')}${frame(100,20,'y/cm')}${frame(510,820,'2')}${frame(280,820,'1')}
    ${frame(20,220,'3')}${frame(20,700,'1')}${frame(20,460,'2')}
    </v:group></v:group>`);
  const graph = await build(body);
  const out = projectWord(graph, options);
  const detail = projectWordResource(graph, 'drawings/1/reading.txt', options);
  for (const text of [out.lines.join('\n'), out.markdown, out.html, detail.lines.join('\n')]) {
    assert.match(text, /t\/s → 1, 2 · y\/cm ↑ 1, 2, 3/u);
    assert.doesNotMatch(text, /2044468584|repeat|\[textbox/);
  }
  assert.match(out.lines[0], /^\[diagram drawings\/1\]/u);
  assert.equal(detail.alerts.find(a => a.code === 'WORD_DRAWING_PREVIEW')?.params.route, 'drawings/1/image.png');
  const partial = await build(body.replace('width:3000', 'rotation:22;width:3000'));
  assert.doesNotMatch(projectWord(partial, options).lines.join('\n'), /t\/s →/u);
});

test('VML paths keep absolute and relative controls and only draw a single explicit stroke', () => {
  const box = { group: [0, 0, 100, 100], outer: [0, 10, 200, 110] };
  assert.deepEqual(vmlPath('m,5l10,20v5,10,20,30,40,50e', box),
    [['M', 0, 15], ['L', 20, 30], ['C', 30, 40, 60, 60, 100, 80]]);
  assert.deepEqual(vmlPath('m,nsl50,50xem,nfc10,20,30,40,50,60e', box, true),
    [['M', 0, 10], ['C', 40, 20, 80, 40, 120, 60]]);
  for (const malformed of ['m,lc1,2,3e','m,c1,2,3,4,5,@2e', 'm,l100,100', 'm,l1,2em,l3,4e', 'm,nsr30,30e',
    'm,l1,3xe,', 'm,v5,8e','m,l' + '0,0,'.repeat(5000) + '0,0e']) assert.equal(vmlPath(malformed, box), undefined);
});

test('quarter-turn paths read in drawing coordinates and broken image addresses stay out of the diagram', async () => {
  const source = pict(`<v:group style="width:100pt;height:100pt" coordsize="1000,1000">
    <v:shape path="m,c10,20,40,60,100,100e" filled="f" coordsize="100,100"
      style="left:100;top:200;width:600;height:400;rotation:-90"/>
    <v:shape type="#_x0000_t75" style="left:100;top:50;width:100;height:100"><v:imagedata r:id="missing"/></v:shape>
    </v:group>`);
  const graph = await build(source);
  const detail = projectWordResource(graph, 'drawings/1/reading.txt', options).lines.join('\n');
  assert.match(detail, /curve \(left to right, overall rises\)/);
  assert.match(detail, /image unavailable/);
  assert.doesNotMatch(detail, /figures\//u);
  assert.match(projectWord(graph, options).lines.join('\n'), /image unavailable/);
});

test('VML WordArt textpath extracts text without DRAWING_CONTENT_UNSUPPORTED and bare shapetype/empty pict emit no DRAWING_UNSUPPORTED', async () => {
  const xml = '<w:p><w:r><w:pict/></w:r></w:p>'
    + '<w:p><w:r><w:pict><v:shapetype id="_x0000_t75" o:spt="75" path="m,l1,1xe"/></w:pict></w:r></w:p>'
    + '<w:p><w:r><w:pict><v:shapetype id="_x0000_t136" o:spt="136"/>'
    + '<v:shape id="PowerPlusWaterMarkObject1" type="#_x0000_t136" style="position:absolute;z-index:-251658752">'
    + '<v:fill opacity=".5"/><v:textpath string="CONFIDENTIAL"/></v:shape></w:pict></w:r></w:p>';
  const graph = await build(xml);
  assert.equal(graph.issues.some(i => i.code === 'DRAWING_UNSUPPORTED' || i.code === 'DRAWING_CONTENT_UNSUPPORTED'), false);
  const drawings = graph.objects.filter(o => o.kind === 'drawing');
  assert.equal(drawings.length, 1);
  assert.equal(drawings[0].attributes.drawingKind, 'wordart');
  assert.equal(drawings[0].attributes.drawingDecoration, 'watermark');
  assert.equal(drawings[0].attributes.disposition, 'represented');
  assert.deepEqual(projectWord(graph, options).lines, ['CONFIDENTIAL']);
});
