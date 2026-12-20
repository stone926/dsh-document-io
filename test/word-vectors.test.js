import assert from 'node:assert/strict';
import test from 'node:test';
import { build, objectsOf } from './word-docx-fixture.js';
import { projectWord } from '../dist/word/word-projector.js';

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
