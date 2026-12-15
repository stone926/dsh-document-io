import assert from 'node:assert/strict';
import test from 'node:test';
import { staticWordHyperlink } from '../dist/word/word-hyperlink.js';
import { projectWordResource } from '../dist/word/word-projector.js';
import { build, objectsOf, R } from './word-docx-fixture.js';

test('static hyperlink fields parse quoted and unquoted targets and only use the bookmark switch for location', () => {
  assert.deepEqual(staticWordHyperlink(' hyperlink https://example.org/path \\o "hover text" \\n \\t "_top" '),
    { target: 'https://example.org/path' });
  assert.deepEqual(staticWordHyperlink('HYPERLINK \\l "section_2"'), { target: '', anchor: 'section_2' });
  assert.deepEqual(staticWordHyperlink('HYPERLINK "C:\\\\My Documents\\\\chapter.docx" \\l Intro \\* MERGEFORMAT'),
    { target: 'C:\\My Documents\\chapter.docx', anchor: 'Intro' });
  for (const invalid of ['HYPERLINK', 'HYPERLINK "a" "b"', 'HYPERLINK "abc', 'HYPERLINK "a" \\l',
    'HYPERLINK \\o "title"', 'HYPERLINK \\l "a" \\l "b"', 'HYPERLINK "a" \\q', 'HYPERLINK a#x \\l b',
    'HYPERLINK "a\nb"', 'HYPERLINK "a"b', 'HYPERLINKED "not a field"', 'INCLUDETEXT "not a link"']) {
    assert.equal(staticWordHyperlink(invalid), undefined, invalid);
  }
});

const start = '<w:r><w:fldChar w:fldCharType="begin"/></w:r>';
const close = '<w:r><w:fldChar w:fldCharType="separate"/><w:t>Saved caption</w:t><w:fldChar w:fldCharType="end"/></w:r>';
const code = text => '<w:r><w:instrText>' + text + '</w:instrText></w:r>';
const options = { uri: route => 'docio://fields.docx/' + route, lineWidth: 160 };

test('Word link reading preserves source order and excludes cached captions, hidden code, revisions and dynamic targets', async () => {
  const graph = await build('<w:p><w:hyperlink r:id="web"><w:r><w:t>Example</w:t></w:r></w:hyperlink>'
    + start + code(' HYPER') + code('LINK "https://field.test/" \\o "tooltip"') + close
    + '<w:fldSimple w:instr="HYPERLINK \\l &quot;Intro&quot;"><w:r><w:t>Section</w:t></w:r></w:fldSimple>'
    + '<w:del><w:fldSimple w:instr="HYPERLINK gone"><w:r><w:t>revision</w:t></w:r></w:fldSimple></w:del>'
    + start + code('HYPERLINK "https://variable.test/"') + '<w:fldSimple w:instr="DATE"/>' + close
    + start + '<w:r><w:delInstrText>HYPERLINK gone</w:delInstrText></w:r>' + close
    + start + '<w:r><w:rPr><w:vanish/></w:rPr><w:instrText>HYPERLINK hidden</w:instrText></w:r>' + close
    + start + code('HYPERLINK "unfinished"') + '</w:p>',
  { rels: [['web', R + 'hyperlink', 'https://relation.test/', true]] });
  const leaf = projectWordResource(graph, 'links.txt', options);
  assert.deepEqual(leaf.lines, ['[body/links/1/data.json] https://relation.test/',
    '[body/fields/1/data.json] https://field.test/', '[body/fields/2/data.json] #Intro']);
  assert.ok(leaf.alerts.some(item => item.code === 'WORD_LINK_TARGET_UNRESOLVED'));
  for (const field of objectsOf(graph, 'field')) assert.equal(field.attributes.executed, false);
});
