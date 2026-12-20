import assert from 'node:assert/strict';
import test from 'node:test';
import { projectWord, projectWordResource } from '../dist/word/word-projector.js';
import { build, objectsOf, R, W } from './word-docx-fixture.js';

const uri = route => 'docio://review.docx/versions/1/' + route;
const options = { uri, lineWidth: 200 };
const run = text => `<w:r><w:t>${text}</w:t></w:r>`;
const ref = id => `<w:r><w:commentReference w:id="${id}"/></w:r>`;
const comments = ids => ({
  rels: [['comments', R + 'comments', 'comments.xml']],
  contentTypes: { 'word/comments.xml': 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml' },
  extra: { 'word/comments.xml': `<w:comments xmlns:w="${W}">${ids.map((id, i) =>
    `<w:comment w:id="${id}" w:author="Reviewer"><w:p>${run('Review ' + (i + 1))}</w:p></w:comment>`).join('')}</w:comments>` },
});

test('dense comment anchors stay in place, consecutive ranges share a marker and retain all source bindings', async () => {
  const ids = Array.from({ length: 12 }, (_, i) => 2044468584 - 12 * i);
  const graph = await build('<w:p>' + run('Book #2044468584') + ids.slice(0, 3).map(ref).join('')
    + run(' and ') + ref(ids[4]) + ref(ids[3]) + run('end') + '</w:p>', comments(ids));
  const body = projectWord(graph, options);
  assert.deepEqual(body.lines, ['Book #2044468584[comments 1–3] and [comment 5][comment 4]end']);
  assert.deepEqual(graph.stories.filter(s => s.kind === 'comment').map(s => Number(s.attributes.noteId)), ids);
  for (const note of objectsOf(graph, 'note')) assert.ok(body.sourceMap.spans.some(span => span.sourceId === note.sourceId));
  for (let i = 1; i <= 5; i++) assert.ok(body.references.some(r => r.uri === uri(`stories/comments/${i}/reading.txt`)));
  const all = projectWordResource(graph, 'comments.txt', options);
  assert.equal(all.lines.length, 12);
  assert.equal(all.lines[2], '[stories/comments/3 · by Reviewer] Review 3');
  const index = projectWordResource(graph, 'index.txt', options).lines.join('\n');
  assert.match(index, /Body — Book #2044468584 and end/);
  assert.doesNotMatch(index, /stories\/comments|Review [0-9]/);
});

test('duplicate source comment identifiers never select an arbitrary definition', async () => {
  const graph = await build('<w:p>' + run('Check') + ref(67077) + '</w:p>', comments([67077, 67077]));
  assert.equal(projectWord(graph, options).lines[0], 'Check[unresolved note · issues.txt]');
  assert.ok(graph.issues.some(issue => issue.code === 'NOTE_REFERENCE_UNRESOLVED'));
  assert.equal(projectWordResource(graph, 'comments.txt', options).lines.length, 2);
});

test('metadata shaping keeps authored numbers, link labels, target fragments and field values', async () => {
  const link = value => `<w:hyperlink r:id="rId794">${run(value)}</w:hyperlink>`;
  const graph = await build('<w:p>' + link('Book #2044468584') + link('Book #2044468584') + link('Other') + '</w:p>'
    + '<w:sdt><w:sdtPr><w:alias w:val="Amount"/><w:tag w:val="rId771"/><w:text/></w:sdtPr>'
    + '<w:sdtContent><w:p>' + run('#123') + '</w:p></w:sdtContent></w:sdt>', {
    rels: [['rId794', R + 'hyperlink', 'https://example.org/book#123', true]],
  });
  const links = projectWordResource(graph, 'links.txt', options);
  assert.deepEqual(links.lines, ['[body · Book #2044468584 ×2, Other] https://example.org/book#123']);
  assert.equal(links.itemCount, 3);
  assert.deepEqual(projectWordResource(graph, 'forms.txt', options).lines, ['[Amount] #123']);
  assert.doesNotMatch(projectWordResource(graph, 'meta/objects/index.txt', options).lines.join(' '), /src-[0-9a-f]{16}/);
});
