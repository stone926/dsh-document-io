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
