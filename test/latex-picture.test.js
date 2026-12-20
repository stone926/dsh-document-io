import assert from 'node:assert/strict';
import test from 'node:test';
import sharp from 'sharp';
import { latexPictureText, MAX_TEX_PICTURE } from '../dist/office/latex-picture.js';
import { indexedPngTop } from '../dist/image/png-top.js';
import { positionMath } from '../dist/pptx/pptx-positioned-math.js';
import { pictureLatex } from '../dist/pptx/pptx-latex-pictures.js';
import { A, P, R } from '../dist/pptx/pptx-xml.js';
import { readXmlTree, XmlBudget } from '../dist/word/word-xml.js';

const tex = body => String.raw`\documentclass{article}
\usepackage{amsmath}
\pagestyle{empty}
\begin{document}

${body}

\end{document}`;
const parse = source => readXmlTree((async function* () { yield Buffer.from(source); })(),
  new XmlBudget({ corrupt: assert.fail, tooLarge: assert.fail }, 20000, 64, 20000));

test('saved picture sources preserve fractions, arrows, rows and mixed prose without a TeX engine', () => {
  assert.equal(latexPictureText(tex(String.raw`$\vec{a}=\lambda\vec{b}$`)), String.raw`$\vec{a}=\lambda\vec{b}$`);
  assert.equal(latexPictureText(tex(String.raw`$\rm{lg}\frac{100}{17}$`)), String.raw`$\mathrm{lg}\frac{100}{17}$`);
  assert.equal(latexPictureText(tex(String.raw`Sim$(q,d)$ = cos$(\vec{q},\vec{d})$`)), String.raw`Sim $(q,d)$ = cos $(\vec{q},\vec{d})$`);
  const matrix = String.raw`$$ \begin{gathered}a+b=c\\ a-b=d\end{gathered} $$`;
  assert.match(latexPictureText(tex(matrix)), /a\+b=c[\s\\]+a-b=d/u);
  const prose = String.raw`\begin{CJK}{UTF8}{gbsn}若 $x$ 有定义：
\begin{itemize} \item $x=1$。 \item $x=2$。 \end{itemize}
\end{CJK}`;
  assert.equal(latexPictureText(tex(prose)), '若 $x$ 有定义：\n• $x=1$。\n• $x=2$。');
});

test('nonliteral source, incomplete environments and unrelated attachments retain their image', () => {
  for (const input of [String.raw`$\input{path}$`, String.raw`$\href{file}{value}$`,
    String.raw`$\begin{array}{c}a\end{matrix}$`, String.raw`$\begin{gathered} x$`,
    '$x$$', '$x%\n$', 'plain text', '$x^{a$', '$' + 'x'.repeat(MAX_TEX_PICTURE) + '$']) {
    assert.equal(latexPictureText(tex(input)), undefined, input.slice(0, 64));
  }
  assert.equal(latexPictureText(tex('$x$').replace('amsmath', 'otherpackage')), undefined);
});

test('an indexed PNG prefix is pixel exact in its visible rows and honors byte, pixel and integrity checks', async () => {
  const limits = { maxImageBytes: 5000, maxImagePixels: 225 };
  const width = 15, height = 35;
  const pixels = Buffer.alloc(width * height * 4);
  for (let y = 0; y < height; y++) {
    if (y % 4 === 0) continue;
    for (let x = y % width; x < width; x++) pixels.writeUInt32BE(y % 2 ? 0xff00ffff : 0x00ffffff, (y * width + x) * 4);
  }
  const original = await sharp(pixels, { raw: { width, height, channels: 4 } }).png({ palette: true, colours: 4 }).toBuffer();
  const crop = indexedPngTop(original, 15, limits);
  assert.deepEqual([...crop.ink], Array.from({ length: 15 }, (_, i) => Number(i % 4 !== 0)));
  assert.equal(crop.originalHeight, height);
  const read = data => sharp(data).ensureAlpha().raw().toBuffer();
  assert.deepEqual(await read(crop.png), (await read(original)).subarray(0, width * 15 * 4));
  assert.equal(indexedPngTop(original, 16, limits), undefined);
  assert.equal(indexedPngTop(original, 15, { ...limits, maxImageBytes: 100 }), undefined);
  original[original.length - 7] ^= 1;
  assert.equal(indexedPngTop(original, 15, limits), undefined);
});

test('cropped list text needs the declared number of separate, intact ink bands', async () => {
  const source = tex(String.raw`Intro $x$\begin{itemize}\item $x=0$\item $x=1$\end{itemize}`).replaceAll('\n', '&#10;');
  const pic = await parse(`<p:pic xmlns:p="${P}" xmlns:a="${A}" xmlns:r="${R}">
    <p:nvPicPr><p:cNvPr title="IguanaTex Bitmap Display" descr="${source}"/><p:nvPr><p:custDataLst><p:tags r:id="tag"/></p:custDataLst></p:nvPr></p:nvPicPr>
    <p:blipFill><a:blip r:embed="image"/><a:srcRect b="49000"/></p:blipFill></p:pic>`);
  const tags = await parse(`<p:tagLst xmlns:p="${P}"><p:tag name="LATEXADDIN" val="${source}"/></p:tagLst>`);
  const rels = new Map(['image', 'tags'].map(type => [type === 'image' ? type : 'tag',
    { type: R + '/' + type, part: type, external: false }]));
  const read = ink => pictureLatex(pic, rels, { croppedRows: () => Uint8Array.from(ink) }, async () => tags);
  assert.match((await read([1, 1, 0, 1, 0, 1, 0])).text, /• \$x=0\$\n• \$x=1\$/);
  assert.equal(await read([1, 0, 1, 0]), undefined);
  assert.equal(await read([1, 0, 1, 0, 1]), undefined);
});

const entry = (text, id, paragraph) => ({ text, prov: [{}], sourceObject: 's' + id, content_layer: 'body',
  ...(paragraph && { prose: { paragraph } }) });
const overlay = (x, y, r, b, text, id) => ({ node: { gridTrusted: true, box: [x, y, r, b] }, formula: entry(text, id) });
const tx = async (parts, size = [10, 10, 340, 130]) => ({
  gridTrusted: true, box: size, element: await parse(`<p:sp xmlns:p="${P}" xmlns:a="${A}"><p:txBody><a:bodyPr/>
    ${parts.map(t => `<a:p><a:r><a:t>${t}</a:t></a:r></a:p>`).join('')}</p:txBody></p:sp>`),
});

test('source paragraph positions check each formula band, preserving a wrapped sentence and uncertain overlays', async () => {
  const source = ['向量    与    的夹角', '分别为    和    。'];
  const node = await tx(source);
  const create = () => ({ node, paragraphs: source.map((s, i) => entry(s, i, i + 1)) });
  const formulas = [overlay(86, 28, 106, 48, '$u$', 4), overlay(129, 27, 149, 48, '$v$', 5),
    overlay(106, 80, 126, 99, '$a$', 6), overlay(151, 81, 169, 99, '$b$', 7)];
  const a = create();
  assert.deepEqual(positionMath([a, ...formulas.slice().reverse()]), [a]);
  assert.deepEqual(a.paragraphs.map(row => row.readingText), ['向量 $u$ 与 $v$ 的夹角', '分别为 $a$ 和 $b$。']);
  const b = create();
  assert.equal(positionMath([b, ...formulas.slice(0, -1), overlay(142, 25, 161, 44, '$b$', 7)]).length, 5);
  assert.ok(b.paragraphs.every(row => !row.readingText));
});

test('a sequence of displays fits only before the next non-empty paragraph', async () => {
  const node = await tx(['对象：', '', '', '', '', '方法：']);
  const display = () => ({ node, text: entry('对象：', 1, 1) });
  const head = overlay(100, 12, 156, 28, '$A$', 4);
  const a = display();
  assert.deepEqual(positionMath([a, overlay(102, 34, 180, 102, '$B$', 5), head]), [a]);
  assert.equal(a.text.readingText, '对象： $A$\n$B$');
  const b = display();
  assert.equal(positionMath([b, head, overlay(102, 34, 180, 120, '$C$', 6)]).length, 3);
  assert.equal(b.text.readingText, undefined);
});
