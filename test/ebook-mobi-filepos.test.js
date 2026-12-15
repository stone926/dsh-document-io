import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, writeFile, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { mobiFixture } from './ebook-fixtures.js';
import { parseEbook } from '../dist/ebook/ebook-parser.js';
import { buildEbookHtmlExport } from '../dist/ebook/ebook-export.js';
import { DEFAULTS } from '../dist/document-service.js';

async function sample(t, bom = '') {
  let html = '<html><body><p>开头😀</p><p><a filepos="TTTTTTTTTT">Tag</a> <a filepos="XXXXXXXXXX">Text</a> <a filepos="BBBBBBBBBB">Bad UTF8</a> <a filepos="9999999999">Outside</a> <a href="https://example.invalid" filepos="0">External</a></p><mbp:pagebreak/><h2 id="OriginalCase">Destination</h2><p>Alpha &amp; Ω 😀 target text tail</p></body></html>';
  html = bom + html;
  const byteAt = index => Buffer.byteLength(html.slice(0, index));
  const tag = byteAt(html.indexOf('<h2')), text = byteAt(html.indexOf('target text')), bad = byteAt(html.indexOf('😀')) + 1;
  for (const [placeholder, value] of [['TTTTTTTTTT', tag], ['XXXXXXXXXX', text], ['BBBBBBBBBB', bad]]) html = html.replace(placeholder, String(value).padStart(10, '0'));
  const dir = await mkdtemp(join(tmpdir(), 'ebook-filepos-')); t.after(() => rm(dir, { recursive: true, force: true }));
  const source = join(dir, 'source.mobi'); await writeFile(source, mobiFixture({ html, exth: false }));
  return { ...(await parseEbook(source, 'mobi', DEFAULTS, join(dir, 'resources'))), html, tag, text, bad };
}

test('MOBI6 filepos uses verified byte offsets across Unicode and page breaks while retaining exact source HTML', async t => {
  const parsed = await sample(t), doc = parsed.document, links = new Map(doc.sections[0].links.map(link => [link.text, link]));
  assert.equal(doc.sections.length, 2);
  assert.equal(doc.sections.map(section => section.sourceHtml).join('<mbp:pagebreak/>'), parsed.html);
  for (const label of ['Tag', 'Text']) { assert.equal(links.get(label).target.kind, 'internal'); assert.equal(links.get(label).target.section, 2); }
  const blocks = new Map(doc.texts.map(block => [block.blockId, block.text]));
  assert.equal(blocks.get(links.get('Tag').target.blockId), '## Destination');
  assert.equal(blocks.get(links.get('Text').target.blockId), 'Alpha & Ω 😀 target text tail');
  assert.equal(links.get('Bad UTF8').target.kind, 'unresolved');
  assert.match(links.get('Bad UTF8').target.reason, /encoding sequence/);
  assert.equal(links.get('Outside').target.kind, 'unresolved');
  assert.equal(links.get('External').target.kind, 'external');
  assert.ok(!doc.sections[1].sourceHtml.includes('ebook-filepos-'));
});

test('MOBI6 filepos HTML reuses source IDs and creates exact text-boundary IDs only in the exported DOM', async t => {
  const parsed = await sample(t), result = await buildEbookHtmlExport(parsed.document, undefined, {}, DEFAULTS);
  const first = result.files.find(file => file.name === 'chapters/00001.html').bytes.toString(), second = result.files.find(file => file.name === 'chapters/00002.html').bytes.toString();
  assert.ok(first.includes('href="00002.html#OriginalCase"'));
  const textId = /href="00002\.html#(ebook-filepos-[^"]+)"[^>]*>Text/.exec(first)?.[1];
  assert.ok(textId); assert.ok(second.includes(`Alpha &amp; Ω 😀 <span id="${textId}"></span>target text tail`));
  assert.equal(result.issues.filter(issue => issue.code === 'EBOOK_EXPORT_LINK_TARGET_UNAVAILABLE').length, 0);
  assert.equal(result.issues.filter(issue => issue.code === 'EBOOK_EXPORT_LINK_UNRESOLVED').length, 2);
  assert.ok(!parsed.document.sections[1].sourceHtml.includes(textId));
});

test('MOBI6 filepos counts the leading UTF-8 BOM in original byte positions', async t => {
  const { document, html, tag, text } = await sample(t, '\uFEFF');
  assert.equal(document.sections.map(section => section.sourceHtml).join('<mbp:pagebreak/>'), html);
  assert.deepEqual(document.linkTargets[`filepos:${tag}`], { href: 'mobi:section:2', sourceOffset: 0 });
  assert.equal(document.linkTargets[`filepos:${text}`].sourceOffset, document.sections[1].sourceHtml.indexOf('target text'));
});
