import test from 'node:test';
import assert from 'node:assert/strict';
import sharp from 'sharp';
import { pictureCaption, captionedMarker, objectCaption, previewName, previewLabel } from '../dist/office/object-caption.js';
import { stripInlineMarkup } from '../dist/view/search-projection.js';
import { unitTitle } from '../dist/view/outline.js';

test('only known program names can identify a saved preview', () => {
  assert.equal(previewLabel(previewName(' Visio.Drawing.11 ')), 'Visio preview');
  assert.equal(previewLabel(previewName('CHEMDRAW.Document.6.0')), 'ChemDraw preview');
  assert.equal(previewName('ChemWindow.Document'), 'ChemWindow');
  for (const value of [undefined, 12, 'constructor', 'Visio.Drawing.11.test', 'Word.Picture.2\nxxx', 'other.119']) {
    assert.equal(previewName(value), undefined);
    assert.equal(previewLabel(value), undefined);
  }
});

test('repeated slide images are navigation hints, and authored bracketed text stays searchable', () => {
  const marker = '[repeated figures 1–2 · see slides/2]';
  const lines = ['[Slide 11]', marker, '[red] Tracing a graph'];
  assert.deepEqual(unitTitle(lines, 1, lines.length, undefined, 'slide', new Map([[1, 'slide']])), { line: 3, text: 'Tracing a graph' });
  assert.equal(stripInlineMarkup(marker, undefined, false, 'slide').text, '');
  assert.equal(stripInlineMarkup('\\' + marker, undefined, false, 'slide').text, marker);
  assert.equal(stripInlineMarkup(marker, undefined, false, 'pdf').text, marker);
});
import { projectWord, projectWordResource, exportWordPortable } from '../dist/word/word-projector.js';
import { R, build, objectsOf } from './word-docx-fixture.js';
import { portableResource } from '../dist/portable-export.js';

const wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const pic = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const options = { uri: route => 'docio://test.docx/' + route, lineWidth: 200 };

test('clipboard query strings give way to authored labels without dropping expressions', () => {
  for (const description of ['u=2386302998,2489374903&fm=224&app=112&f=JPEG', '?w=400&amp;format=webp', 'id=7&fmt=PNG']) {
    assert.deepEqual(pictureCaption({ description, shapeName: '开发板' }), { kind: 'name', text: '开发板' });
  }
  for (const text of ['x=1&y=2', 'RGB mode & format=JPEG', 'u=203431,234555']) assert.equal(objectCaption(text), text);
});

test('object captions reject technical labels, distinguish generated descriptions and preserve meaningful source notation', () => {
  for (const name of ['图片 42','Picture 7','AutoShape 5', '左大括号 14', '3D 模型 3', '2025-01-21 16-23-15', 'Picture #34','media1.mp4','rId762','Source image 42','Embedded object','图表 1','glow_mint.png',
    '说明: C:\\Users\\user\\archive\\secret.png', 'https://invalid.test/a', 'KSO_WM_TAG_VERSION=1', 'id:789;FounderCES',
    '背景图案\n\n描述已自动生成', 'See the source image', '文本框 1221', '#2044468584']) assert.equal(objectCaption(name), undefined, name);
  assert.deepEqual(pictureCaption({ description: 'QR 代码  AI 生成的内容可能不正确。' }), { kind: 'auto alt', text: 'QR 代码' });
  assert.deepEqual(pictureCaption({ title: 'Map', description: 'Map of Europe' }), { kind: 'alt', text: 'Map of Europe' });
  assert.deepEqual(pictureCaption({ description: 'North coast\nDescription automatically generated' }), { kind: 'auto alt', text: 'North coast' });
  assert.deepEqual(pictureCaption({ shapeName: 'Revenue #234' }), { kind: 'name', text: 'Revenue #234' });
  assert.equal(pictureCaption({ description: String.raw`m{\rm ∈}{N}^{{\rm *}}` }).text, 'm∈N^{*}');
  const unsafe = String.raw`\unknown{x}{\rm y}`;
  assert.equal(pictureCaption({ description: unsafe }).text, unsafe);
});

test('caption filters remove selection-pane names, preview programs and damaged metadata without erasing authored titles', () => {
  for (const name of ['直接连接符 273', '直接箭头连接符 133', '流程图: 联系 83', 'PA-文本框 11', '文字方塊 8',
    '矩形: 圆角 19', 'Arrow: Right 4', 'Freeform: Shape 102', 'CustomShape 5', 'Line 43_SpCnt 2', 'IMG_256',
    'eqId9332fdd35c5d4ea8a99134a830ed4fe6', '学科网 版权所有', '学科网(www.zxxk.com)--教育资源门户，提供教学试卷',
    '说明: 题库( www.tests.com)，最大的数学网站', '未标题-2', 'preview', '1680227561858(1)',
    'IguanaTex Bitmap Display', String.raw`\documentclass{article} $x$`, 'A0123BCDEF'.repeat(5),
    '图示, 示意图\n描述已自动生成', 'â\u0080\u009cå\u008c\u0097è\u0088ª']) assert.equal(objectCaption(name), undefined, name);
  for (const title of ['图的搜索算法', '2026 年度', 'N = 1024', '北航航空学院 LOGO', 'Earth #2044468584', 'Slide 11 overview',
    '同一表达式 (x + 2) * 4', 'eqId 与编号', '官网 (www.example.com) 流量']) assert.equal(objectCaption(title), title);
  assert.deepEqual(pictureCaption({ description: '时序图  中度可信度描述已自动生成' }), { kind: 'auto alt', text: '时序图' });
  assert.deepEqual(pictureCaption({ title: 'Mission 3', description: 'IMG_256' }), { kind: 'alt', text: 'Mission 3' });
});

test('the same caption survives quote and bracket escaping, search offsets and asset substitution in both portable formats', async () => {
  const caption = pictureCaption({ description: 'Scale [1] "Δt" <br> & #23' });
  const head = 'figure slides/1/figures/1';
  const text = captionedMarker(head, caption);
  const visible = stripInlineMarkup(text);
  assert.equal(visible.text, caption.text);
  assert.equal(visible.map[visible.text.indexOf('Δ')], text.indexOf('Δ'));
  assert.equal(stripInlineMarkup('before ' + text + ' after', undefined, true).text, 'before  after');
  assert.equal(captionedMarker(head, caption, head.length + 2), '[' + head + ']');
  const asset = { route: 'slides/1/figures/1/image.png', label: caption.text, name: 'assets/example.png', lines: [{ start: 2, end: 2 }] };
  for (const format of ['markdown', 'html']) {
    const result = await portableResource({}, {}, { lines: ['BEFORE', text, 'AFTER'] }, format, [asset]);
    assert.equal((result.match(/assets\/example\.png/gu) ?? []).length, 1);
    assert.ok(result.indexOf('BEFORE') < result.indexOf('assets/') && result.indexOf('assets/') < result.indexOf('AFTER'));
    assert.doesNotMatch(result, /figures\/1|<br>/);
    if (format === 'markdown') assert.ok(result.includes('Scale \\[1\\]'));
  }
});

const drawing = (children, extra = '') => `<w:drawing><wp:inline xmlns:wp="${wp}" xmlns:pic="${pic}">
  <wp:extent cx="38100" cy="38100"/><wp:docPr id="289902" name="图片 9" ${extra}/>
  <a:graphic><a:graphicData uri="${pic}">${children}</a:graphicData></a:graphic></wp:inline></w:drawing>`;
const picture = (id, attrs = '', extra = '') => `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}" ${attrs}>${extra}</pic:cNvPr>
  </pic:nvPicPr><pic:blipFill><a:blip r:embed="media"/></pic:blipFill></pic:pic>`;
async function word(drawings, alpha = 1) {
  const bytes = await sharp({ create: { width: 4, height: 4, channels: 4, background: { r: 70, g: 0, b: 100, alpha } } }).png().toBuffer();
  return build(drawings.map(item => '<w:p><w:r><w:t>Hello</w:t>' + item + '<w:t>world</w:t></w:r></w:p>').join(''), {
    rels: [['media', R + 'image', 'media/reused.png']], extra: { 'word/media/reused.png': bytes },
  });
}

test('a grouped Word drawing uses each picture owner, preserving alternative text once per occurrence', async () => {
  const graph = await word([drawing(picture(1, 'descr="Left"') + picture(2, 'descr="Right"'), 'descr="Shared"'),
    drawing(picture(3, 'descr="Peak &amp; decline"'), 'descr="Peak &amp; decline"')]);
  const lines = projectWord(graph, options).lines;
  assert.equal(lines[0], 'Hello[image figures/1 · alt "Left"][image figures/2 · alt "Right"]world');
  assert.equal(lines[1], 'Hello[image figures/3 · alt "Peak & decline"]world');
  const exported = exportWordPortable(graph, 'reading.txt', options);
  assert.match(exported.html, /alt="Peak &amp; decline"/);
  assert.doesNotMatch(exported.markdown, /Shared|src-[0-9a-f]{16}/);
});

test('a tiny transparent inline spacer stays addressable, while descriptions, links and actual pixels keep their markers', async () => {
  const blank = drawing(picture(1));
  const graph = await word([blank, drawing(picture(2, 'descr="A point"')), drawing(picture(3, '', '<a:hlinkClick r:id="link"/>'))], 0);
  const output = projectWord(graph, options);
  assert.equal(output.lines[0], 'Helloworld');
  assert.match(output.lines[1], /figures\/2 · alt "A point"/);
  assert.match(output.lines[2], /figures\/3/);
  assert.equal(objectsOf(graph, 'picture')[0].attributes.drawingDecoration, 'transparent-placeholder');
  assert.equal(projectWordResource(graph, 'figures/1/image.png', options).type, 'image');
  assert.match(projectWordResource(graph, 'all/reading.txt', options).lines[0], /figures\/1/);
  assert.match(projectWord(await word([blank]), options).lines[0], /figures\/1/);
});
