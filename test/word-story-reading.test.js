import assert from 'node:assert/strict';
import test from 'node:test';
import { exportWordPortable, projectWord, projectWordResource } from '../dist/word/word-projector.js';
import { wordAccounting } from '../dist/word/word-export.js';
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

test('story headings move line mappings with the delivered text', async () => {
  const graph = await build('<w:p>' + ref(3241) + '</w:p>', comments([3241]));
  const story = projectWordResource(graph, 'stories/comments/1/reading.txt', options);
  assert.deepEqual(story.lines, ['[by Reviewer]', 'Review 1']);
  assert.deepEqual(story.blocks.map(b => [b.startLine, b.endLine]), [[2, 2]]);
});

test('header character counts omit drawing descriptions and include their adjacent source text', async () => {
  const header = `<w:hdr xmlns:w="${W}" xmlns:v="urn:schemas-microsoft-com:vml"><w:p><w:r><w:pict>`
    + '<v:rect style="position:absolute;width:200pt;height:.5pt;z-index:-1" fillcolor="black" stroked="f"/>'
    + '</w:pict><w:t>标题</w:t></w:r></w:p></w:hdr>';
  const graph = await build('<w:p>' + run('Body') + '</w:p><w:sectPr><w:headerReference w:type="default" r:id="h"/></w:sectPr>', {
    rels: [['h', R + 'header', 'header.xml']], extra: { 'word/header.xml': header },
    contentTypes: { 'word/header.xml': 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml' },
  });
  assert.equal(wordAccounting(graph).externalStoryCharacterCount, 2);
  assert.match(projectWordResource(graph, 'index.txt', options).lines.join('\n'), /header \(2 chars\)/);
  assert.match(projectWordResource(graph, 'stories/headers/1/reading.txt', options).lines.join(' '), /horizontal line/);
});

test('page fields in structural wrappers keep their saved values and own no form navigation', async () => {
  const field = (key, text) => `<w:fldSimple w:instr="${key}">${run(text)}</w:fldSimple>`;
  const inside = '<w:p>' + field('PAGE', 'iv') + run(' / ') + field('NUMPAGES', '6') + '</w:p>';
  const wrap = content => '<w:sdt><w:sdtPr><w:id w:val="102"/></w:sdtPr><w:sdtContent>' + content + '</w:sdtContent></w:sdt>';
  const footer = `<w:ftr xmlns:w="${W}">` + wrap(wrap(inside)) + '<w:p>' + run('2 / 5') + '</w:p></w:ftr>';
  const graph = await build('<w:p>' + field('PAGE', '5') + '</w:p><w:sectPr><w:footerReference w:type="default" r:id="ft"/></w:sectPr>', {
    rels: [['ft', R + 'footer', 'footer.xml']], extra: { 'word/footer.xml': footer },
    contentTypes: { 'word/footer.xml': 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml' },
  });
  assert.deepEqual(projectWord(graph, options).lines, ['5']);
  assert.deepEqual(projectWordResource(graph, 'stories/footers/1/reading.txt', options).lines,
    ['[saved page number / page count] iv / 6', '2 / 5']);
  const exported = exportWordPortable(graph, 'stories/footers/1/reading.txt', options);
  for (const value of [exported.text, exported.markdown, exported.html]) {
    assert.equal(value.match(/saved page number \/ page count/g)?.length, 1);
  }
  assert.equal(wordAccounting(graph).formCount, 0);
  assert.equal(projectWordResource(graph, 'forms.txt', options).itemCount, 0);
  assert.doesNotMatch(projectWordResource(graph, 'index.txt', options).lines.join('\n'), /forms\.txt/);
});

test('form counts and values distinguish controls from document parts and include saved legacy inputs', async () => {
  const sdt = (props, text) => `<w:sdt><w:sdtPr>${props}</w:sdtPr><w:sdtContent>${run(text)}</w:sdtContent></w:sdt>`;
  const legacy = (name, props, key, value = '') =>
    `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="${name}"/>${props}</w:ffData></w:fldChar></w:r>`
    + `<w:r><w:instrText> ${key} </w:instrText></w:r>`
    + (value ? '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + run(value) : '')
    + '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
  const graph = await build('<w:p>' + sdt('<w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj>', 'Contents')
    + sdt('<w:text/>', 'Ready') + legacy('Approved', '<w:checkBox><w:checked/></w:checkBox>', 'FORMCHECKBOX')
    + legacy('Level', '<w:ddList><w:result w:val="1"/><w:listEntry w:val="Low"/><w:listEntry w:val="High"/></w:ddList>', 'FORMDROPDOWN')
    + legacy('Amount', '<w:textInput/>', 'FORMTEXT', '42') + '</w:p>');
  const forms = projectWordResource(graph, 'forms.txt', options);
  assert.deepEqual(forms.lines, ['[text] Ready', '[Approved] checked', '[Level] High', '[Amount] 42']);
  assert.equal(forms.itemCount, wordAccounting(graph).formCount);
  assert.match(projectWord(graph, options).lines.join(' '), /ContentsReady/);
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

test('local generated anchor names use verified paragraph lines while authored bookmarks survive', async () => {
  const mark = (n, name) => `<w:bookmarkStart w:id="${n}" w:name="${name}"/><w:bookmarkEnd w:id="${n}"/>`;
  const anchor = (name, label) => `<w:hyperlink w:anchor="${name}">${run(label)}</w:hyperlink>`;
  const graph = await build('<w:p>' + anchor('_Toc305713', 'Former title') + anchor('_Toc003', 'No destination')
    + anchor('_Hlk855', 'Duplicate') + anchor('_Ref7092', 'Removed') + anchor('Intro', 'Named')
    + '<w:hyperlink r:id="external" w:anchor="_Toc305713">' + run('External') + '</w:hyperlink></w:p>'
    + '<w:p>' + run('x'.repeat(100)) + '</w:p>'
    + '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr>' + mark(1, '_Toc305713') + mark(2, '_GoBack') + run('Current title') + '</w:p>'
    + '<w:p>' + mark(3, 'Intro') + mark(4, '_章节1') + mark(5, '_Hlk855') + run('See') + '</w:p>'
    + '<w:p>' + mark(6, '_Hlk855') + mark(7, 'OLE_LINK33') + mark(8, '_489dab811c02a3acc8e09b4343114fc21') + run('Here') + '</w:p>'
    + '<w:del><w:p>' + mark(9, '_Ref7092') + run('Private') + '</w:p></w:del>',
  { rels: [['external', R + 'hyperlink', 'https://example.org/book', true]] });
  for (const lineWidth of [45, 120]) {
    const opts = { ...options, lineWidth };
    const body = projectWord(graph, opts).lines;
    const links = projectWordResource(graph, 'links.txt', opts);
    const joined = links.lines.map(line => line.replace(/^\[continued\] /u, '')).join('');
    assert.ok(joined.includes(`reading.txt · line ${body.indexOf('# Current title') + 1} · "Current title"`));
    assert.equal(links.itemCount, 6);
    assert.match(joined, /https:\/\/example\.org\/book#_Toc305713/);
    assert.match(joined, /\[body · Named\] #Intro/);
    assert.equal(joined.match(/internal destination unresolved/g)?.length, 3);
    assert.doesNotMatch(joined, /_Toc003|_Hlk855|_Ref7092|Private/);
    const names = projectWordResource(graph, 'bookmarks.txt', opts).lines;
    assert.deepEqual(names, ['Intro', '_章节1'].map(label => `[reading.txt · line ${body.indexOf('See') + 1}] ${label}`));
  }
});

test('saved Word contents keep explicit levels, visible aliases and a single reference to link destinations', async () => {
  const title = '<w:p><w:pPr><w:pStyle w:val="TOCHeading"/></w:pPr>' + run('目录') + '</w:p>';
  const begin = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>TOC</w:instrText></w:r>'
    + '<w:r><w:fldChar w:fldCharType="separate"/></w:r>';
  const end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
  const link = (n, text, color) => `<w:hyperlink w:anchor="_Toc${n}"><w:r><w:rPr><w:color w:val="${color}"/><w:u w:val="single"/></w:rPr><w:t>${text}</w:t></w:r></w:hyperlink>`;
  const content = (color = '0000FF') => '<w:sdt><w:sdtPr><w:docPartObj/></w:sdtPr><w:sdtContent>' + title
    + '<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr>' + begin + link(81, 'Alpha', '0000FF') + '</w:p>'
    + '<w:p><w:pPr><w:pStyle w:val="TOC2"/></w:pPr>' + link(82, 'Beta', color) + end + '</w:p></w:sdtContent></w:sdt>';
  const graph = await build(content());
  const body = projectWord(graph, options);
  assert.deepEqual(body.lines, ['目录 [saved entries · links.txt]', '- Alpha', '  - Beta']);
  for (const format of [body.markdown, body.html]) {
    assert.match(format, /saved entries/);
    assert.doesNotMatch(format, /_Toc81|_Toc82|links\.txt/);
  }
  assert.equal(wordAccounting(graph).formCount, 0);
  assert.match(projectWord(await build(content('FF0000')), options).lines.join('\n'), /\[red\].*<u>Beta<\/u>/);
});
