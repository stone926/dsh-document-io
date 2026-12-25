import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, writeFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DEFAULTS } from '../dist/document-service.js';
import { parseEbook, resolveEbookTarget } from '../dist/ebook/ebook-parser.js';
import { kf8PositionSelector } from '../dist/ebook/ebook-mobi.js';
import { epubFixture } from './ebook-fixtures.js';

async function reading(t, html, extra = {}, config = {}) {
  const directory = await mkdtemp(join(tmpdir(), 'ebook-reading-quality-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const source = join(directory, 'book.epub');
  await writeFile(source, epubFixture({ html, extra }));
  return parseEbook(source, 'epub', { ...DEFAULTS, ...config }, join(directory, 'resources'));
}

test('SVG names and visible labels complement one another without leaking definitions or hidden text', async t => {
  const result = await reading(t, '<figure><svg xmlns="http://www.w3.org/2000/svg">'
    + '<title>Conveyor</title><desc>Material flow</desc><defs><text>gradient</text></defs>'
    + '<text>In<tspan display="none">junk</tspan>let</text><text opacity="0">off</text>'
    + '<text><tspan style="visibility:hidden">hidden</tspan>Outlet</text></svg><figcaption>Plant 1</figcaption></figure>'
    + '<figure><img src="pic.png" alt="Peak [A]"/><figcaption>Peak [A]</figcaption></figure>'
    + '<p><img src="001.png" alt="001"/> and <img src="n.png" alt="7"/></p>');
  assert.match(result.view, /\[figure figures\/1 · alt "Conveyor — Material flow"\] \[labels\] "Inlet · Outlet"\nPlant 1/u);
  assert.match(result.view, /\[figure figures\/2\]\nPeak \[A\]\n\[figure figures\/3\] and \[figure figures\/4 · alt "7"\]/u);
  assert.doesNotMatch(result.view, /junk|gradient|off|hidden/u);
  assert.ok(result.document.pictures[0].inlineSvg.includes('gradient'));
});

test('ebook layout wrappers and aligned relations keep their order beside genuine and nested tables', async t => {
  const html = '<table border="0"><tr><td><p><i>East<br/>West<br style="display:none"/>ern</i></p></td></tr></table>'
    + '<table border="0"><tr><td>F<sub>1</sub></td><td>=</td><td>a + b</td></tr>'
    + '<tr><td></td><td>≈</td><td>12</td></tr></table>'
    + '<table border="0"><tr><th scope="col">Key</th><th>Value</th></tr>'
    + '<tr><td>Median</td><td><math><mfrac><mi>q</mi><mn>2</mn></mfrac></math></td></tr></table>'
    + '<table border="0"><tr><td>Key</td><td>=</td><td>A</td></tr><tr><td>Unit</td><td>?</td><td>1</td></tr></table>'
    + '<table><caption>Grid</caption><tr><td><p>Content</p></td></tr></table>';
  const result = await reading(t, html);
  assert.ok(result.view.startsWith('<i>East</i>\n<i>Western</i>\nF_{1} = a + b\n  ≈ 12\n'));
  assert.equal(result.document.tables.length, 3);
  assert.equal(result.document.tables[0].data.table_cells[3].text, '$\\frac{q}{2}$');
  assert.equal(result.document.tables[1].data.num_rows, 2);
  assert.ok(!result.warnings.some(w => w.startsWith('EBOOK_FORMULA_UNVERIFIED')));
  assert.ok(result.document.sections[0].formulas[0].source.includes('<mfrac>'));
});

test('audio and video retain ordered child sources without counting them as separate media', async t => {
  const parsed = await reading(t, '<audio><source src="sound.mp3" type="audio/mpeg"/><source src="sound.ogg" type="audio/ogg"/>Audio fallback</audio><video src="preferred.mp4"><source src="alternate.webm"/></video>');
  assert.equal(parsed.document.pictures.length, 2);
  assert.equal(parsed.document.pictures[0].source, 'sound.mp3');
  assert.deepEqual(parsed.document.pictures[0].sources, ['sound.mp3', 'sound.ogg']);
  assert.deepEqual(parsed.document.pictures[1].sources, ['preferred.mp4', 'alternate.webm']);
  assert.deepEqual(parsed.view.trimEnd().split('\n'), ['[audio · original unavailable · alt "Audio fallback"]', '[video · original unavailable]']);
});

test('verified Kindle selectors retain empty anchor and page-break boundaries without inventing chapter-top targets', async t => {
  const parsed = await reading(t, '<p>Earlier text</p><h2><a id="chapter" aid="ExactAnchor"></a>Chapter title</h2><div aid="PageBreak"></div><p>Following text</p><a aid="Tail"></a>');
  const doc = parsed.document, section = doc.sections[0];
  const references = ['ExactAnchor', 'PageBreak', 'Tail', 'Absent'].map((value, i) => [`kindle:pos:fid:0000:off:${String(i).padStart(4, '0')}`, value]);
  doc.linkTargets = Object.fromEntries(references.map(([reference, value]) => [reference, { href: section.href, attribute: 'aid', value }]));
  const blocks = new Map(doc.texts.map(block => [block.blockId, block.text]));
  for (const [[reference], expected, kind] of [[references[0], '## Chapter title', 'before'], [references[1], 'Following text', 'before'], [references[2], 'Following text', 'after']]) {
    const target = resolveEbookTarget(doc, section.href, reference);
    assert.equal(target.kind, 'internal');
    assert.equal(blocks.get(target.blockId), expected);
    assert.equal(target.position.kind, kind);
    assert.notEqual(target.blockId, doc.texts[0].blockId);
  }
  assert.equal(resolveEbookTarget(doc, section.href, references[3][0]).kind, 'unresolved');
});

test('empty semantic and styled headings retain source boundaries without emitting heading punctuation', async t => {
  const parsed = await reading(t, '<p style="font-size:2em;text-align:center" id="blank">&#160;<br/></p><h2 aid="BlankHeading"><br/></h2><p>Actual body</p>');
  assert.deepEqual(parsed.document.texts.map(block => block.text), ['Actual body']);
  const blockId = parsed.document.texts[0].blockId;
  assert.equal(parsed.document.sections[0].anchors[0].blockId, blockId);
  assert.equal(parsed.document.sections[0].styledContent.find(item => item.attributes.aid === 'BlankHeading').blockId, blockId);
});

test('XHTML empty script/style/span cannot consume the chapter body; ruby keeps base characters and readings', async t => {
  const chapter = '<?xml version="1.0"?><html xmlns="http://www.w3.org/1999/xhtml"><head><script src="https://invalid.example/never.js"/><style/><title>Chapter</title></head><body><h1>Heading</h1><span title="a > b"/><p>日本<ruby>漢<rp>（</rp><rt>かん</rt><rp>）</rp></ruby>字 body tail</p><img src="cover.jpg" alt="cover"/></body></html>';
  const parsed = await reading(t, '', { 'OPS/chapter.xhtml': chapter });
  assert.match(parsed.view, /日本漢\(かん\)字 body tail/);
  assert.doesNotMatch(parsed.view, /never\.js/);
  assert.deepEqual(parsed.document.sections[0].ruby[0].groups, [{ base: '漢', readings: ['かん'] }]);
  assert.match(parsed.document.sections[0].ruby[0].source, /<rp>（<\/rp><rt>かん<\/rt>/);
  assert.equal(parsed.document.pictures.length, 1);
  assert.ok(parsed.warnings.some(value => value.startsWith('EBOOK_ACTIVE_CONTENT_OMITTED:')));
  assert.ok(!parsed.warnings.some(value => value.startsWith('EBOOK_RUBY_ANNOTATIONS_OMITTED:')));
});

test('labelled image annotations retain inline boundaries and position, and stay out of section titles', async t => {
  const note = '<span class="tiny"><img src="edition.gif" alt="甲戌本"/><img src="side.gif" alt="側批"/>批語</span>';
  const parsed = await reading(t, `<h2>回目${note}</h2><p>正文甲${note}正文乙<span class="small1">普通小字</span></p>`);
  assert.equal(parsed.document.sections[0].title, '回目');
  assert.equal(parsed.document.texts.length, 2);
  assert.match(parsed.document.texts[1].text, /正文甲\[note: \[figure figures\/3 · alt "甲戌本"\]\[figure figures\/4 · alt "側批"\]批語\]正文乙普通小字/);
  assert.equal(parsed.document.pictures.length, 4);
  assert.ok(parsed.document.pictures.every(picture => picture.blockId));
  assert.doesNotMatch(parsed.view, /\[note: 普通小字/);
});

test('an image with empty alt remains inline as an explicit unknown, never as invented alt', async t => {
  const parsed = await reading(t, '<p>Anna <img src="letter.gif" alt=""/>uk</p><p>完<img src="glyph.gif"/>整</p>');
  assert.equal(parsed.document.texts.length, 2);
  assert.match(parsed.document.texts[0].text, /^Anna \[figure figures\/1\]uk$/);
  assert.equal(parsed.document.pictures[0].source, 'letter.gif');
  assert.equal(parsed.document.pictures[0].alt, '');
  assert.equal(parsed.document.pictures[1].alt, '');
  assert.equal(parsed.document.pictures[0].blockId, parsed.document.texts[0].blockId);
});

test('anchors and links retain source order and resolve to reading blocks including footnote targets', async t => {
  const parsed = await reading(t, '<h1 id="chapter">Title</h1><p id="first"><a id="ref1" href="#note1">one</a> then <a id="ref2" href="#note2">two</a></p><p id="note1">First note</p><p id="note2">Second note</p>');
  const section = parsed.document.sections[0];
  assert.deepEqual(section.anchors.map(anchor => anchor.id), ['chapter', 'first', 'ref1', 'ref2', 'note1', 'note2']);
  assert.deepEqual(section.links.map(link => link.href), ['#note1', '#note2']);
  const blocks = new Map(parsed.document.texts.map(block => [block.blockId, block.text]));
  assert.equal(blocks.get(section.anchors.find(anchor => anchor.id === 'note1').blockId), 'First note');
  assert.equal(blocks.get(section.anchors.find(anchor => anchor.id === 'note2').blockId), 'Second note');
  assert.ok(section.links.every(link => blocks.get(link.blockId) === 'one then two'));
});

test('empty anchors retain boundary positions, omitted content is explicit, and captions map to their own block', async t => {
  const parsed = await reading(t, '<h1 id="heading">Title</h1><div id="container"><p id="body">Body<a id="empty"/></p></div><table id="table"><caption id="caption">A <a id="caption-link" href="#body">caption</a></caption><tr><td id="cell"><a href="#heading">Cell</a></td></tr></table><a id="tail"/><script id="ignored">never()</script>');
  const section = parsed.document.sections[0];
  const anchors = new Map(section.anchors.map(anchor => [anchor.id, anchor]));
  const caption = parsed.document.texts.find(block => block.label === 'caption');
  const body = parsed.document.texts.find(block => block.text === 'Body');
  assert.deepEqual(section.anchors.map(anchor => anchor.id), ['heading', 'container', 'body', 'empty', 'table', 'caption', 'caption-link', 'cell', 'tail', 'ignored']);
  assert.equal(anchors.get('empty').position.kind, 'before');
  assert.equal(anchors.get('tail').position.kind, 'after');
  assert.equal(anchors.get('tail').blockId, '#/tables/0');
  assert.equal(anchors.get('ignored').blockId, undefined);
  assert.deepEqual(anchors.get('ignored').position, { kind: 'omitted' });
  assert.equal(anchors.get('container').blockId, body.blockId);
  assert.equal(anchors.get('caption').blockId, caption.blockId);
  assert.equal(anchors.get('caption-link').blockId, caption.blockId);
  assert.equal(section.links[0].blockId, caption.blockId);
  assert.equal(anchors.get('table').blockId, '#/tables/0');
  assert.equal(anchors.get('cell').blockId, '#/tables/0');
  assert.equal(section.links[1].blockId, '#/tables/0');
});

test('semantic annotations retain list numbering, paragraph blocks, tables and distinct source mappings', async t => {
  const parsed = await reading(t, '<ol start="4"><li id="fourth" epub:type="footnote">Fourth</li><li id="fifth" epub:type="footnote">Fifth</li></ol><p id="note-p" epub:type="footnote">Paragraph</p><table id="note-table" epub:type="footnote"><tr><td>Cell</td></tr></table>');
  assert.match(parsed.view, /^4\. \[note: Fourth\]\n5\. \[note: Fifth\]\n\[note: Paragraph\]\n\[note\]\n\[Table 1; 1 rows x 1 columns\]\n\[\/note\]\n$/);
  assert.equal(parsed.document.tables[0].data.table_cells[0].text, 'Cell');
  const anchors = new Map(parsed.document.sections[0].anchors.map(anchor => [anchor.id, anchor.blockId]));
  assert.notEqual(anchors.get('fourth'), anchors.get('fifth'));
  assert.equal(new Set(anchors.values()).size, 4);
  assert.equal(anchors.get('note-table'), '#/tables/0');
});

test('explicit br preserves verse lines while source wrapping and ordered/nested lists retain semantics', async t => {
  const parsed = await reading(t, '<p>首句<br/>次句<br/><br/>末句</p><p>source\n wrapping</p><ol start="4"><li>four<ul><li>nested</li></ul></li><li value="8">eight</li></ol>');
  assert.equal(parsed.document.texts[0].text, '首句\n次句\n\n末句');
  assert.equal(parsed.document.texts[1].text, 'source wrapping');
  assert.match(parsed.view, /4\. four\n  - nested\n8\. eight/);
});

test('list paragraphs retain separate source blocks and do not repeat the ordered marker', async t => {
  const parsed = await reading(t, '<ol start="4"><li><p id="one">First paragraph.</p>\n<p id="two">Second paragraph.</p><ul><li>Nested item.</li></ul><p id="three">Third paragraph.</p></li><li>Next item.</li></ol>');
  assert.equal(parsed.view, '4. First paragraph.\n   Second paragraph.\n  - Nested item.\n   Third paragraph.\n5. Next item.\n');
  assert.equal(new Set(parsed.document.sections[0].anchors.map(anchor => anchor.blockId)).size, 3);
});

test('explicit note references and inline image dimensions preserve distinct reading identities', async t => {
  const parsed = await reading(t, '<style>.glyph {height:1em;vertical-align:-0.1em}</style><p>Literal [note: x] and <img class="glyph" src="glyph.png" alt=""/> <a epub:type="noteref" href="#n"><sup><img src="note.png" alt="note"/></sup></a>.</p><aside epub:type="footnote" id="n"><p>Note text.</p></aside><p># Source heading</p><h1>Source heading</h1><pre>[/code]</pre>');
  assert.match(parsed.view, /Literal \\\[note: x\] and \[figure figures\/1\] \[noteref: \^\{\[figure figures\/2 · alt "note"\]\}\]\./u);
  assert.match(parsed.view, /\\# Source heading\n# Source heading\n\[code\]\n\\\[\/code\]\n\[\/code\]/u);
  assert.equal(parsed.document.pictures[0].inlineImage, true);
  const [reference] = parsed.document.sections[0].links;
  assert.equal(reference.note, true);
  assert.equal(reference.target.kind, 'internal');
  assert.equal(reference.target.blockId, parsed.document.sections[0].anchors[0].blockId);
});

test('inline italics retain author boundaries and Duokan notes require a matching note-item anchor', async t => {
  const parsed = await reading(t, '<p>Before <i>italics. </i>After &lt;i&gt;literal&lt;/i&gt; and <em>emphasis</em>.</p><p><a class="duokan-footnote" href="#n">1</a> <a class="duokan-footnote" href="#p">2</a></p><ol><li class="duokan-footnote-item" id="n">Note.</li></ol><p id="p">Ordinary.</p>');
  assert.match(parsed.view, /Before <i>italics\.<\/i> After \\<i>literal\\<\/i> and <em>emphasis<\/em>\./u);
  assert.match(parsed.view, /\[noteref: 1\] 2/u);
  assert.deepEqual(parsed.document.sections[0].links.map(link => link.note), [true, undefined]);
});

test('explicit list marker CSS is evaluated for simple selectors without assuming class meanings', async t => {
  const parsed = await reading(t, '<style>.verse { list-style-type: none; } .verse li { color: red; } @media print { .nostyle {list-style:none} }</style><ul class="verse"><li>上句</li><li>下句</li><li style="list-style:disc">restored</li></ul><ul class="nostyle"><li>normal</li></ul>');
  assert.match(parsed.view, /^上句\n下句\n- restored\n- normal\n$/);
});

test('a linked manifest stylesheet can suppress verse bullets and SVG children are not duplicate pictures', async t => {
  const opf = '<package><manifest><item id="chapter" href="chapter.xhtml" media-type="application/xhtml+xml"/><item id="css" href="style.css" media-type="text/css"/></manifest><spine><itemref idref="chapter"/></spine></package>';
  const parsed = await reading(t, '', { 'OPS/book.opf': opf, 'OPS/style.css': '.lines {list-style:none}', 'OPS/chapter.xhtml': '<html><head><link href="style.css" rel="stylesheet"/></head><body><ul class="lines"><li>first</li><li>second</li></ul><svg xmlns="http://www.w3.org/2000/svg"><image href="cover.jpg"/></svg></body></html>' });
  assert.match(parsed.view, /^first\nsecond\n/);
  assert.equal(parsed.document.pictures.length, 1);
  assert.equal(parsed.document.pictures[0].source, 'cover.jpg');
  assert.equal(parsed.document.pictures[0].alt, '');
});

test('identical stylesheets preserve their section-local cascade order and source hrefs', async t => {
  const opf = '<package><manifest><item id="one" href="chapter.xhtml" media-type="application/xhtml+xml"/><item id="two" href="second.xhtml" media-type="application/xhtml+xml"/></manifest><spine><itemref idref="one"/><itemref idref="two"/></spine></package>';
  const shared = '<style>p { color: red }</style>';
  const parsed = await reading(t, `${shared}<style>p { color: blue }</style><p>First</p>`, {
    'OPS/book.opf': opf,
    'OPS/second.xhtml': `<html><head><style>p { color: blue }</style>${shared}</head><body><p>Second</p></body></html>`,
  });
  const colors = parsed.document.sections.map(section => {
    const paragraph = section.styledContent.find(node => node.tag === 'p');
    const color = section.styles[paragraph.styleId].evidence.find(item => item.property === 'color');
    return { value: color.value, href: color.href };
  });
  assert.deepEqual(colors, [
    { value: 'blue', href: 'OPS/chapter.xhtml#style-2' },
    { value: 'red', href: 'OPS/second.xhtml#style-2' },
  ]);
});

test('a section without reading blocks carries an explicit completeness warning', async t => {
  const parsed = await reading(t, '<script>ignored()</script>');
  assert.equal(parsed.document.texts.length, 0);
  assert.ok(parsed.warnings.some(value => value.startsWith('EBOOK_EMPTY_SECTION:')));
  assert.ok(parsed.warnings.some(value => value.startsWith('EBOOK_NO_READABLE_CONTENT:')));
});


test('ruby group readings remain aligned and fallback punctuation plus original group markup stay recoverable', async t => {
  const parsed = await reading(t, '<p><ruby><rb>漢</rb><rt>かん</rt><rb>字</rb><rt>じ</rt></ruby> <ruby>今日<rp>(</rp><rt>きょう</rt><rp>)</rp></ruby></p>');
  assert.equal(parsed.document.texts[0].text, '漢(かん)字(じ) 今日(きょう)');
  const ruby = parsed.document.sections[0].ruby;
  assert.deepEqual(ruby[0].groups, [{ base: '漢', readings: ['かん'] }, { base: '字', readings: ['じ'] }]);
  assert.equal(ruby[0].blockId, parsed.document.texts[0].blockId);
  assert.match(ruby[1].source, /<rp>\(<\/rp><rt>きょう/);
});

test('source CSS establishes hierarchy and relative small text while color stays in source evidence', async t => {
  const css = '.a {font-size:1.42em;text-align:center;margin:2em 0} .b {font-size:1em;text-align:center;margin:2em 0 1em} .c {font-size:.75em;margin:1em 1.5em} .d {color:#8c0000;font-size:.75em}';
  const parsed = await reading(t, `<style>${css}</style><p class="a">Heading</p><p class="b">Notes heading</p><p class="c">Quotation</p><p>Main<span class="d">unlabelled red small text</span>tail</p><p class="chap-title">Class name alone</p>`);
  assert.match(parsed.view, /^## Heading\n### Notes heading\n> Quotation\n/);
  assert.match(parsed.view, /Main\[small: unlabelled red small text\]tail/);
  assert.equal(parsed.document.texts.at(-1).label, 'paragraph');
  const section = parsed.document.sections[0], styled = section.styledContent.find(value => value.attributes.class === 'd');
  assert.equal(section.styles[styled.styleId].values.color, '#8c0000');
  assert.equal(section.styles[styled.styleId].evidence.find(value => value.property === 'color').selector, '.d');
  assert.match(section.sourceHtml, /<span class="d">unlabelled red small text<\/span>/);
  assert.equal(section.stylesheets[0].source, css);
  assert.ok(styled.blockId);
});

test('scripts preserve footnote marks and small type remains local to unstyled-carrying paragraphs', async t => {
  const html = `<style>
    .tiny { font-size: 75%; color: red } .large { font-size: 140% }
    .super { vertical-align: super; font-size: 70% } .sub { vertical-align: sub }
  </style>
  <p>Main<span class="tiny">minor</span><span class="large">major</span>tail</p>
  <p><span class="tiny">whole paragraph</span></p>
  <p>Water H<span class="sub">2</span>O<a href="#note" role="doc-noteref"><span class="super">1</span></a></p>
  <aside id="note" epub:type="footnote"><p><span class="tiny">Remark</span> full text</p><p>E=x<sup>2</sup></p></aside>`;
  const parsed = await reading(t, html);
  assert.deepEqual(parsed.view.trimEnd().split('\n'), [
    'Main[small: minor]majortail', 'whole paragraph', 'Water H_{2}O[noteref: ^{1}]',
    '[note]', 'Remark full text', 'E=x^{2}', '[/note]',
  ]);
  assert.equal(parsed.document.sections[0].links[0].target.kind, 'internal');
});

test('literal marker-shaped text stays distinct while image and note markers never split across lines', async t => {
  const html = '<p>[image 1 "literal"]</p><p>[continued] literal</p><p>𠀀𠀀𠀀𠀀𠀀<img src="glyph.png" alt="引號 &quot;］"/>'
    + '<span epub:type="annotation">註解跨行標記不得拆開</span>尾巴</p>';
  const parsed = await reading(t, html, {}, { readMaxLineLength: 20 });
  const lines = parsed.view.trimEnd().split('\n');
  assert.equal(lines[0], '\\[image 1 "literal"]');
  assert.equal(lines[1], '\\[continued] literal');
  assert.equal(lines[2], '𠀀𠀀𠀀𠀀𠀀');
  assert.equal(lines[3], '[continued] [figure figures/1 · alt "引號 \\"］"]');
  assert.equal(lines[4], '[continued] [note: 註解跨行標記不得拆開]');
  assert.equal(lines[5], '[continued] 尾巴');
  assert.equal(parsed.document.pictures[0].alt, '引號 "］');
});

test('static CSS cascade handles compound/child/descendant selectors, inherited markers and important order', async t => {
  const parsed = await reading(t, '<style>ul.lines {list-style:none} ul.lines > li {color:red} .lines li strong {font-style:italic} #x {color:blue!important} .red {color:green!important} @media print {.red{color:black}}</style><ul class="lines"><li id="x" class="red" style="color:purple"><strong>First</strong></li><li>Second</li></ul>');
  assert.match(parsed.view, /^First\nSecond\n$/);
  const section = parsed.document.sections[0], first = section.styledContent.find(value => value.attributes.id === 'x');
  assert.equal(section.styles[first.styleId].values.color, 'blue');
  assert.equal(section.styles[section.styledContent.find(value => value.tag === 'strong').styleId].values['font-style'], 'italic');
  assert.deepEqual(section.stylesheets[0].unevaluated, ['@media print']);
});

test('NCX and internal source links resolve cross-section fragments and empty navigation boundaries', async t => {
  const opf = '<package><manifest><item id="chapter" href="chapter.xhtml" media-type="application/xhtml+xml"/><item id="second" href="second.xhtml" media-type="application/xhtml+xml"/><item id="toc" href="toc.ncx" media-type="application/x-dtbncx+xml"/></manifest><spine toc="toc"><itemref idref="chapter"/><itemref idref="second"/></spine></package>';
  const ncx = '<ncx><navMap><navPoint><navLabel><text>Second</text></navLabel><content src="second.xhtml#empty"/></navPoint></navMap></ncx>';
  const parsed = await reading(t, '', { 'OPS/book.opf': opf, 'OPS/toc.ncx': ncx, 'OPS/chapter.xhtml': '<p><a href="second.xhtml#empty">Go</a> <a href="second.xhtml#missing">Missing</a></p>', 'OPS/second.xhtml': '<a id="empty"/><p>Destination</p><a id="tail"/>' });
  const target = parsed.document.sections[0].links[0].target, second = parsed.document.sections[1];
  assert.equal(target.kind, 'internal');
  assert.equal(target.section, 2);
  assert.equal(target.blockId, second.blocks[0]);
  assert.deepEqual(target.position, { kind: 'before', blockId: second.blocks[0] });
  assert.equal(parsed.document.sections[0].links[1].target.kind, 'unresolved');
  assert.deepEqual(parsed.document.navigation[0].target, target);
  assert.equal(second.anchors[1].position.kind, 'after');
});


test('default inline alignment does not split ordinary prose into style markers', async t => {
  const parsed = await reading(t, '<style>.baseline {vertical-align:baseline} .plain {font-size:1em;font-style:normal}</style><p><span class="baseline">plain </span><span class="plain">prose</span></p>');
  assert.equal(parsed.document.texts[0].text, 'plain prose');
});

test('CSS preserves quoted comment-like text and id specificity dominates multiple classes', async t => {
  const parsed = await reading(t, '<style>#x{color:blue} .a.b.c.d.e.f.g.h.i.j.k{color:red} .a{font-family:"a/*literal*/b"}</style><p><span id="x" class="a b c d e f g h i j k">text</span></p>');
  const section = parsed.document.sections[0], content = section.styledContent.find(value => value.attributes.id === 'x'), style = section.styles[content.styleId];
  assert.equal(style.values.color, 'blue');
  assert.equal(style.values['font-family'], '"a/*literal*/b"');
});


test('NCX depth distinguishes equal-size CSS chapter headings from their subsections without replacing source text', async t => {
  const opf = '<package><manifest><item id="chapter" href="chapter.xhtml" media-type="application/xhtml+xml"/><item id="toc" href="toc.ncx" media-type="application/x-dtbncx+xml"/></manifest><spine toc="toc"><itemref idref="chapter"/></spine></package>';
  const ncx = '<ncx><navMap><navPoint><navLabel><text>Chapter</text></navLabel><content src="chapter.xhtml"/><navPoint><navLabel><text>Truncated</text></navLabel><content src="chapter.xhtml#sub"/></navPoint></navPoint></navMap></ncx>';
  const parsed = await reading(t, '<style>.a{font-size:1.42em;text-align:center}</style><p class="a">Chapter</p><p class="a"><a id="sub"/>Complete source subsection</p>', { 'OPS/book.opf': opf, 'OPS/toc.ncx': ncx });
  assert.match(parsed.view, /^## Chapter\n### Complete source subsection\n$/);
  assert.equal(parsed.document.navigation[1].text, 'Truncated');
});


test('KF8 navigation offsets address fragment bytes after multibyte text and require an actual target start tag', () => {
  const prefix = '<p>中文前文'.repeat(12) + '</p>', target = '<a id="note" aid="A123" title="a > b">Footnote</a>', fragment = Buffer.from(prefix + target);
  const decode = value => new TextDecoder('utf-8', { fatal: true }).decode(value);
  const offset = Buffer.byteLength(prefix);
  assert.deepEqual(kf8PositionSelector(fragment, offset, decode), { attribute: 'aid', value: 'A123' });
  assert.equal(kf8PositionSelector(fragment, -1, decode), undefined);
  assert.equal(kf8PositionSelector(fragment, fragment.length, decode), undefined);
  assert.equal(kf8PositionSelector(fragment, offset + Buffer.byteLength('<a id="note" aid="A123" title="a > b">'), decode), undefined);
});

test('source-internal Kindle URIs without verified mapping are unresolved rather than external', async t => {
  const parsed = await reading(t, '<p><a href="kindle:pos:fid:0001:off:0000000000">position</a></p>');
  assert.equal(parsed.document.sections[0].links[0].target.kind, 'unresolved');
  assert.match(parsed.document.sections[0].links[0].target.reason, /no verified target mapping/);
});


test('nested tables keep independent grids, exact cell content parts, source order and inner anchors/images', async t => {
  const html = '<p><a href="#deep-cell">Jump</a></p><table id="outer"><caption id="outer-caption">Outer caption</caption><tr><td id="outer-cell">before[Nested table 2]<div><table id="inner"><caption id="inner-caption">Inner caption</caption><tr><td id="inner-cell">A<img id="inner-image" src="inner.png" alt="inside"/><table id="deep"><tr><td id="deep-cell">Deep<img id="deep-image" src="deep.png" alt="deep"/></td></tr></table>Z</td></tr></table></div>middle<table id="sibling"><tr><td>Sibling</td></tr></table>after<img id="outer-image" src="outer.png" alt="outside"/></td><td>other</td></tr></table><table id="following"><tr><td>Following</td></tr></table>';
  const parsed = await reading(t, html), tables = parsed.document.tables, section = parsed.document.sections[0];
  assert.deepEqual(tables.map(table => table.self_ref), ['#/tables/0', '#/tables/1', '#/tables/2', '#/tables/3', '#/tables/4']);
  assert.equal(tables[0].data.table_cells[0].text, 'before[Nested table 2] [table tables/2] middle[table tables/4]after[figure figures/3 · alt "outside"]');
  assert.deepEqual(tables[0].data.table_cells[0].contentParts, [{ text: 'before[Nested table 2] ' }, { table: '#/tables/1' }, { text: ' middle' }, { table: '#/tables/3' }, { text: 'after[figure figures/3 · alt "outside"]' }]);
  assert.equal(tables[1].data.table_cells[0].text, 'A[figure figures/1 · alt "inside"][table tables/3]Z');
  assert.equal(tables[2].data.table_cells[0].text, 'Deep[figure figures/2 · alt "deep"]');
  assert.deepEqual(tables[0].nestedTables, [{ self_ref: '#/tables/1', row: 0, column: 0 }, { self_ref: '#/tables/3', row: 0, column: 0 }]);
  assert.deepEqual(tables[2].parentTable, { self_ref: '#/tables/1', row: 0, column: 0 });
  const anchors = new Map(section.anchors.map(value => [value.id, value.blockId]));
  for (const [id, index] of [['outer', 0], ['outer-cell', 0], ['inner', 1], ['inner-cell', 1], ['deep', 2], ['deep-cell', 2], ['sibling', 3], ['following', 4]]) assert.equal(anchors.get(id), `#/tables/${index}`, id);
  const caption = parsed.document.texts.find(block => block.text === 'Inner caption');
  assert.equal(anchors.get('inner-caption'), caption.blockId);
  assert.equal(section.links[0].target.blockId, '#/tables/2');
  assert.deepEqual(parsed.document.pictures.map(value => [value.source, value.blockId]), [['inner.png', '#/tables/1'], ['deep.png', '#/tables/2'], ['outer.png', '#/tables/0']]);
  assert.deepEqual(parsed.document.texts.filter(block => block.label === 'table').map(block => block.blockId), ['#/tables/0', '#/tables/1', '#/tables/2', '#/tables/3', '#/tables/4']);
  assert.ok(!parsed.warnings.some(value => /^EBOOK_(?:NESTED_TABLE_FLATTENED|TABLE_IMAGES_OMITTED):/.test(value)));
});

test('nested table cells and spans share the document-wide cell budget', async t => {
  await assert.rejects(reading(t, '<table><tr><td>Parent<table><tr><td colspan="4">Child</td></tr></table></td></tr></table>', {}, { maxRangeCells: 4 }), { code: 'DOCUMENT_TOO_LARGE' });
});

test('blockquotes and styled headings avoid orphan prefixes, double spaces, and preserve multi-paragraph quotes', async t => {
  const html = '<style>.hd{font-size:1.5em;text-align:center}</style>'
    + '<blockquote>\n  <p>First quoted paragraph.</p>\n  <p>Second quoted paragraph.</p>\n  <blockquote>\n    <p>Nested quote.</p>\n  </blockquote>\n</blockquote>'
    + '<blockquote>\n  Direct text with leading whitespace.\n</blockquote>'
    + '<blockquote>   </blockquote>'
    + '<p class="hd">\n  Styled heading\n</p>'
    + '<p class="hd">   </p>';
  const parsed = await reading(t, html);
  assert.deepEqual(parsed.view.trimEnd().split('\n'), [
    '> First quoted paragraph.',
    '> Second quoted paragraph.',
    '> > Nested quote.',
    '> Direct text with leading whitespace.',
    '## Styled heading',
  ]);
});

test('gaiji images inside ruby preserve figure markers, ruby groups, and unavailability rewrites', async t => {
  const { qualifyEbookFigures } = await import('../dist/ebook/ebook-figure-marks.js');
  const parsed = await reading(t, '<p><ruby>去<rt>チー</rt><img src="gaiji.png" alt=""/><rt>ナー</rt>啊<rt>ア</rt></ruby></p>');
  assert.equal(parsed.view, '去(チー)[figure figures/1](ナー)啊(ア)\n');
  assert.equal(parsed.document.pictures.length, 1);
  assert.equal(parsed.document.pictures[0].source, 'gaiji.png');
  assert.equal(parsed.document.pictures[0].blockId, parsed.document.texts[0].blockId);
  assert.deepEqual(parsed.document.sections[0].ruby[0].groups, [
    { base: '去', readings: ['チー'] },
    { base: '', readings: ['ナー'] },
    { base: '啊', readings: ['ア'] },
  ]);
  const [occurrence, line, start] = parsed.index.picturePositions[0];
  assert.equal(occurrence, 1);
  assert.equal(line, 1);
  assert.equal(parsed.view.slice(start, start + '[figure figures/1]'.length), '[figure figures/1]');
  const lines = [parsed.view.trimEnd()];
  const rubyLines = { 1: parsed.index.rubyLines[1].map(span => ({ ...span })) };
  qualifyEbookFigures(parsed.document, lines, { picturePositions: parsed.index.picturePositions, rubyLines }, new Map());
  assert.equal(lines[0], '去(チー)[image unavailable](ナー)啊(ア)');
  assert.deepEqual(rubyLines[1].map(span => lines[0].slice(span.start, span.end)), ['去(チー)', '(ナー)', '啊(ア)']);
});

test('visual-only CSS background sections emit figures while decorative backgrounds on text sections remain stylesheet assets', async t => {
  const opf = '<package><manifest>'
    + '<item id="s1" href="Text/part.xhtml" media-type="application/xhtml+xml"/>'
    + '<item id="s2" href="Text/body.xhtml" media-type="application/xhtml+xml"/>'
    + '<item id="css" href="Styles/part.css" media-type="text/css"/>'
    + '</manifest><spine><itemref idref="s1"/><itemref idref="s2"/></spine></package>';
  const parsed = await reading(t, '', {
    'OPS/book.opf': opf,
    'OPS/Styles/part.css': 'body.part { background: #fff url("../Images/part1.jpg") no-repeat center; }',
    'OPS/Text/part.xhtml': '<html><head><title></title><link rel="stylesheet" href="../Styles/part.css"/></head><body class="part"></body></html>',
    'OPS/Text/body.xhtml': '<html><head><title>Body</title><link rel="stylesheet" href="../Styles/part.css"/></head><body class="part"><p>Chapter text.</p></body></html>',
  });
  assert.deepEqual(parsed.view.trimEnd().split('\n'), ['[figure figures/1]', 'Chapter text.']);
  assert.equal(parsed.document.pictures.length, 1);
  assert.equal(parsed.document.pictures[0].source, '../Images/part1.jpg');
  assert.equal(parsed.document.pictures[0].href, 'OPS/Styles/part.css');
  assert.equal(parsed.document.pictures[0].cssBackground, true);
  assert.ok(!parsed.warnings.some(w => w.startsWith('EBOOK_EMPTY_SECTION:')));
});

test('empty HTML title falls back to section order and allows TOC title upgrade', async t => {
  const opf = '<package><manifest><item id="c1" href="chapter.xhtml" media-type="application/xhtml+xml"/><item id="toc" href="toc.ncx" media-type="application/x-dtbncx+xml"/></manifest><spine toc="toc"><itemref idref="c1"/></spine></package>';
  const ncx = '<ncx><navMap><navPoint><navLabel><text>目录标题</text></navLabel><content src="chapter.xhtml"/></navPoint></navMap></ncx>';
  const parsed = await reading(t, '', {
    'OPS/book.opf': opf,
    'OPS/toc.ncx': ncx,
    'OPS/chapter.xhtml': '<html><head><title>   </title></head><body><p>正文</p></body></html>',
  });
  assert.equal(parsed.document.sections[0].title, '目录标题');
});

test('HTML font size presentational hints recover legacy MOBI headings without promoting minor banners', async t => {
  const html = '<p><font size="7"><b>第一章 开始</b></font></p>'
    + '<p><font size="5"><b>第一节</b></font></p>'
    + '<p align="center"><font size="4"><b>普通居中说明</b></font></p>'
    + '<p>正文段落。</p>';
  const parsed = await reading(t, html);
  assert.deepEqual(parsed.view.trimEnd().split('\n'), [
    '# 第一章 开始',
    '## 第一节',
    '普通居中说明',
    '正文段落。',
  ]);
});

test('borderless single-cell multi-block td layout containers flatten while bordered or th single-cell tables remain tables', async t => {
  const html = '<table><tr><td><p>第一项</p><p>第二项</p></td></tr></table>'
    + '<table border="1"><tr><td><p>有边框一</p><p>有边框二</p></td></tr></table>'
    + '<table><tr><th><p>表头一</p><p>表头二</p></th></tr></table>';
  const parsed = await reading(t, html);
  assert.equal(parsed.document.tables.length, 2);
  assert.match(parsed.view, /^第一项\n第二项\n/);
});

test('CSS @import cascades in source order, terminates cycles, ignores conditional imports, and resolves headings across %/rem/div/TOC', async t => {
  const opf = '<package><manifest>'
    + '<item id="s1" href="Text/ch1.xhtml" media-type="application/xhtml+xml"/>'
    + '<item id="s2" href="Text/bg.xhtml" media-type="application/xhtml+xml"/>'
    + '<item id="toc" href="toc.ncx" media-type="application/x-dtbncx+xml"/>'
    + '<item id="c0" href="Styles/book.css" media-type="text/css"/>'
    + '<item id="c1" href="Styles/base/tokens.css" media-type="text/css"/>'
    + '<item id="c2" href="Styles/print.css" media-type="text/css"/>'
    + '<item id="c3" href="Styles/cycle.css" media-type="text/css"/>'
    + '</manifest><spine toc="toc"><itemref idref="s1"/><itemref idref="s2"/></spine></package>';
  const ncx = '<ncx><navMap><navPoint><navLabel><text>第一話</text></navLabel><content src="Text/ch1.xhtml#toc-1"/></navPoint></navMap></ncx>';
  const parsed = await reading(t, '', {
    'OPS/book.opf': opf,
    'OPS/toc.ncx': ncx,
    'OPS/Styles/book.css': '@charset "UTF-8";\n@import url(base/tokens.css);\n@import "print.css" print;\n@import "cycle.css";\n.override { font-weight: normal; }\n',
    'OPS/Styles/base/tokens.css': '.sz130 { font-size: 130%; } .divhead { font-size: 1.5rem; font-weight: bold; } .override { font-size: 150%; font-weight: bold; } body.art { background-image: url(../../Images/art.jpg); }',
    'OPS/Styles/print.css': '.print-only { font-size: 200%; font-weight: bold; }',
    'OPS/Styles/cycle.css': '@import "book.css"; .cyc { font-size: x-large; text-align: center; }',
    'OPS/Text/ch1.xhtml': '<html><head><link rel="stylesheet" href="../Styles/book.css"/></head><body>'
      + '<div class="divhead">卷首</div>'
      + '<p id="toc-1"><span class="sz130">第一話 開始</span></p>'
      + '<p class="cyc">居中副標</p>'
      + '<p class="override">被外層覆蓋為普通正文</p>'
      + '<p class="print-only">列印樣式不套用</p>'
      + '</body></html>',
    'OPS/Text/bg.xhtml': '<html><head><link rel="stylesheet" href="../Styles/book.css"/></head><body class="art"></body></html>',
  });
  assert.deepEqual(parsed.view.trimEnd().split('\n'), [
    '## 卷首',
    '## 第一話 開始',
    '## 居中副標',
    '被外層覆蓋為普通正文',
    '列印樣式不套用',
    '[figure figures/1]',
  ]);
  assert.equal(parsed.document.pictures.length, 1);
  assert.equal(parsed.document.pictures[0].href, 'OPS/Styles/base/tokens.css');
  assert.equal(parsed.document.pictures[0].source, '../../Images/art.jpg');
  assert.ok(parsed.document.sections[0].stylesheets[0].unevaluated.some(item => item.includes('print.css')));
  assert.ok(!parsed.document.sections[0].stylesheets[0].unevaluated.some(item => item.includes('tokens.css')));
});
