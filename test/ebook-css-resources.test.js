import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import sharp from 'sharp';
import { zipSync } from 'fflate';
import { collectEbookCssReferences, ebookCssUrls } from '../dist/ebook/ebook-css-resources.js';
import { extractEbookImages } from '../dist/ebook/ebook-images.js';

function document(sheets, { href = 'OPS/Text/chapter.xhtml', inline = [] } = {}) {
  return { schema: 'ebook-document-v1', metadata: {}, texts: [], tables: [], pictures: [], sections: [{ href, order: 1, stylesheets: sheets.map(([href, source]) => ({ href, source })), styledContent: inline.map(style => ({ attributes: { style } })) }] };
}

test('CSS image origins decode linked stylesheet URIs once and preserve resource URI encoding for downstream resolution', () => {
  const book = document([[' \t../Styles%20Dir/book.css?edition=1#sheet ', '.x{background:url(../Images/pic%20one.png)}']]);
  assert.deepEqual(collectEbookCssReferences(book), [{ href: 'OPS/Styles Dir/book.css', source: '../Images/pic%20one.png', section: 1 }]);
  const literalPercent = document([['../Styles%2520Dir/book.css', '.x{background:url(pic%2520one.png)}']]);
  assert.deepEqual(collectEbookCssReferences(literalPercent), [{ href: 'OPS/Styles%20Dir/book.css', source: 'pic%2520one.png', section: 1 }]);
  const unicode = document([['../\u00a0Styles/book.css', '.x{background:url("\u00a0pic.png") }']]);
  assert.deepEqual(collectEbookCssReferences(unicode), [{ href: 'OPS/\u00a0Styles/book.css', source: '\u00a0pic.png', section: 1 }], 'only ASCII whitespace is stripped');
});

test('encoded stylesheet directories and recursively imported images reach the real ZIP image reader without false missing assets', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'ebook-css-paths-')); t.after(() => rm(directory, { recursive: true, force: true }));
  const png = await sharp({ create: { width: 2, height: 3, channels: 4, background: '#123456' } }).png().toBuffer();
  const css = '@import "nested/leaf.css" print; .root{background:url(../Images/pic%2520one.png)}';
  const leaf = '.leaf{background:url(../../Images/pic%20two.png)}';
  const styles = new Map([['OPS/Styles Dir/book.css', css], ['OPS/Styles Dir/nested/leaf.css', leaf]]);
  const references = collectEbookCssReferences(document([['Styles%20Dir/book.css', css]], { href: 'OPS/chapter.xhtml' }), styles);
  const bytes = Buffer.from(zipSync({ 'OPS/Styles Dir/book.css': Buffer.from(css), 'OPS/Styles Dir/nested/leaf.css': Buffer.from(leaf), 'OPS/Images/pic%20one.png': png, 'OPS/Images/pic two.png': png }));
  const images = await extractEbookImages({ bytes, format: 'epub', references: references.map((reference, index) => ({ ...reference, key: String(index) })), assetDir: directory,
    config: { maxImageBytes: 1 << 20, maxImagePixels: 100_000, maxArtifactBytes: 4 << 20, maxImageDimension: 1024 } });
  assert.deepEqual(images.issues, []); assert.equal(images.assets.length, 2);
  assert.ok(images.assets.every(asset => asset.width === 2 && asset.height === 3 && asset.normalizationDeferred));
});

test('local quoted/url CSS imports retain each real CSS origin, follow nested imports and terminate cycles', () => {
  const root = '@import "nested/one.css" screen; @import url("../Shared/two.css") layer(book) supports(display:grid) print; .root{background:url(root.png)}';
  const styles = new Map([
    ['OPS/Styles Dir/root.css', root],
    ['OPS/Styles Dir/nested/one.css', '@import "../root.css"; .one{background:url(../../Images/one%20image.png)}'],
    ['OPS/Shared/two.css', '@import/**/"three.css" (min-width: 20em); .two{background:url(two.svg)}'],
    ['OPS/Shared/three.css', '.three{background:url(../Images/three.png)}'],
  ]);
  const result = collectEbookCssReferences(document([['../Styles%20Dir/root.css', root]]), styles);
  assert.deepEqual(result, [
    { href: 'OPS/Styles Dir/nested/one.css', source: '../../Images/one%20image.png', section: 1 },
    { href: 'OPS/Shared/three.css', source: '../Images/three.png', section: 1 },
    { href: 'OPS/Shared/two.css', source: 'two.svg', section: 1 },
    { href: 'OPS/Styles Dir/root.css', source: 'root.png', section: 1 },
  ]);
  assert.ok(result.every(value => !value.source.endsWith('.css')), 'imports are stylesheet dependencies rather than image occurrences');
});

test('comments, literal strings and import conditions do not become image references; CSS escapes retain their meaning', () => {
  const css = String.raw`/* @import "fake.css"; url(comment.png) */
    .before{content:'url(string.png) @import "quoted.css"';background:URL(real.png)}
    @\69mport/**/u\72l("import.css") layer(example) supports(background:url(condition.png));
    @import 'quoted.css' screen;
    .after{background:\75\72\6c("pic\20 one.png");mask:url(escaped\)name.svg)}
    .invalid{background:url (space-is-not-a-function.png)}`;
  const styles = new Map([['OPS/Text/import.css', '.imported{background:url(imported.png)}'], ['OPS/Text/quoted.css', '.quoted{background:url(quoted.png)}']]);
  const result = collectEbookCssReferences(document([['OPS/Text/chapter.xhtml#style-1', css]]), styles);
  assert.deepEqual(result.map(value => value.source), ['real.png', 'imported.png', 'quoted.png', 'pic one.png', 'escaped)name.svg']);
  assert.deepEqual(ebookCssUrls(css), ['real.png', 'import.css', 'pic one.png', 'escaped)name.svg']);
});

test('inline sheets and attributes use the chapter origin and preserve data/Kindle opaque references', () => {
  const book = document([
    ['OPS/Text/chapter.xhtml#style-1', '.a{background:url(../Images/a.png)}'],
    ['OPS/Text/chapter.xhtml#style-2', '.b{background:url(../Images/b.png)}'],
  ], { inline: ['background:url(" \t../Images/inline.png ")', 'background:url("data:image/png;base64,AAAA")'] });
  assert.deepEqual(collectEbookCssReferences(book).map(value => [value.href, value.source]), [
    ['OPS/Text/chapter.xhtml', '../Images/a.png'], ['OPS/Text/chapter.xhtml', '../Images/b.png'],
    ['OPS/Text/chapter.xhtml', '../Images/inline.png'], ['OPS/Text/chapter.xhtml', 'data:image/png;base64,AAAA'],
  ]);
  const flow = 'kindle:flow:0001?mime=text/css', imported = 'kindle:flow:0002?mime=text/css';
  const kindle = document([[flow, `@import url("${imported}");.font{src:url(kindle:embed:000A?mime=font/ttf)}`]], { href: 'kindle:section:1' });
  assert.deepEqual(collectEbookCssReferences(kindle, new Map([[imported, '.image{background:url(kindle:embed:000B?mime=image/png)}']])).map(value => [value.href, value.source]), [
    [imported, 'kindle:embed:000B?mime=image/png'], [flow, 'kindle:embed:000A?mime=font/ttf'],
  ]);
});

test('external, malformed, absolute and escaping imports/resources never authorize package lookup', () => {
  const css = '@import "https://example.invalid/external.css"; @import "%68ttps%3a//example.invalid/encoded.css"; @import "../../../outside.css"; @import "%2fabsolute.css"; @import "bad%zz.css"; .x{background:url(https://example.invalid/image.png);mask:url(%2fabsolute.png);src:url(../../../outside.png);border-image:url(%68ttps%3a//example.invalid/encoded.png);other:url(#fragment)}';
  const trap = '.trap{background:url(should-not-be-seen.png)}';
  const styles = new Map([['https://example.invalid/external.css', trap], ['https://example.invalid/encoded.css', trap], ['../outside.css', trap], ['/absolute.css', trap], ['bad%zz.css', trap]]);
  assert.deepEqual(collectEbookCssReferences(document([['safe.css', css]]), styles), []);
  assert.deepEqual(collectEbookCssReferences(document([['https://example.invalid/root.css', '.a{background:url(root.png)}']])), []);
});

test('a shared imported stylesheet is collected once with stable first-section provenance', () => {
  const first = document([['../Styles/root.css', '@import "shared.css";']]);
  first.sections.push({ ...first.sections[0], order: 2, href: 'OPS/Text/second.xhtml' });
  assert.deepEqual(collectEbookCssReferences(first, new Map([['OPS/Styles/shared.css', '.x{background:url(image.png);mask:url(image.png)}']])), [
    { source: 'image.png', href: 'OPS/Styles/shared.css', section: 1 },
  ]);
});

test('CSS import traversal enforces depth and byte budgets without penalizing a simple cycle', () => {
  const styles = new Map();
  for (let i = 0; i < 35; i++) styles.set(`OPS/Text/${i}.css`, `@import "${i + 1}.css";`);
  assert.throws(() => collectEbookCssReferences(document([['0.css', styles.get('OPS/Text/0.css')]]), styles), { code: 'DOCUMENT_TOO_LARGE' });
  assert.deepEqual(collectEbookCssReferences(document([['0.css', '@import "0.css";']]), new Map([['OPS/Text/0.css', '@import "0.css";']])), []);
  assert.throws(() => ebookCssUrls(' '.repeat((16 << 20) + 1)), { code: 'DOCUMENT_TOO_LARGE' });
});
