import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, writeFile, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { resolveConfig } from '../dist/config.js';
import { ReaderThread } from '../dist/reader-thread.js';
import { readEbook } from '../dist/ebook/ebook-reader.js';
import { EbookPacking, unpackEbook } from '../dist/ebook/ebook-packing.js';
import { collectEbookCssReferences } from '../dist/ebook/ebook-css-resources.js';
import { parseEbook } from '../dist/ebook/ebook-parser.js';
import { takeDecodedStructure } from '../dist/decoded-structure.js';
import { validateResult } from '../dist/validate-result.js';
import { epubFixture, mobiFixture } from './ebook-fixtures.js';

const html = '<h1 id="a">总览</h1><p style="font-weight:bold">漢<ruby>茶<rt>ちゃ</rt></ruby>🫖</p>'
  + '<p class="normal">Paragraph</p>'.repeat(100)
  + '<pre>  a\n   b</pre><p><a href="#a">Back</a></p><p>' + 'wrapped words '.repeat(75) + '</p>'
  + '<table><tr><th>Column</th><td>Cell</td></tr></table>';

async function fixture(t, bytes) {
  const directory = await mkdtemp(join(tmpdir(), 'docio-packed-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const source = join(directory, 'source');
  await writeFile(source, bytes);
  return { source, directory };
}

for (const format of ['epub', 'mobi']) {
  test(`packed ${format} restores exact IR, source positions, line index and UTF-8 view`, async t => {
    const bytes = format === 'epub' ? epubFixture({ html, spine: '<itemref idref="chapter"/>'.repeat(3) })
      : mobiFixture({ html: '<p>1</p><mbp:pagebreak/><p>test &amp; text</p><pre>a\nb</pre>' });
    const { source, directory } = await fixture(t, bytes);
    const config = resolveConfig({ readMaxLineLength: 160 });
    const original = await parseEbook(source, format, config, join(directory, 'resources'));
    const result = await readEbook(source, directory, format, config);
    const roles = Object.entries(result.artifacts);
    const artifacts = Object.fromEntries(await Promise.all(roles.map(async ([key, name]) =>
      [key === 'document' ? 'document.json' : name, await readFile(join(directory, name))])));
    const read = data => validateResult('parse', result, data, config, format).document;
    const doc = read(artifacts);
    assert.deepEqual(artifacts['view.txt'], Buffer.from(original.view));
    assert.equal(JSON.stringify(doc), JSON.stringify(original.document));
    assert.equal(JSON.stringify(takeDecodedStructure(artifacts['line-index.json'])), JSON.stringify(original.index));
    if (format === 'epub') {
      const compact = Object.values(artifacts).reduce((total, file) => total + file.length, 0);
      assert.ok(compact < Buffer.byteLength(JSON.stringify(original.document)) / 2);
    }
    const invalid = { code: 'DOCUMENT_WORKER_PROTOCOL' };
    const index = JSON.parse(artifacts['line-index.json']);
    index.blocks[0][1] = 0;
    assert.throws(() => read({ ...artifacts, 'line-index.json': Buffer.from(JSON.stringify(index)) }), invalid);
    const name = result.artifacts.sources;
    const data = artifacts[name];
    assert.throws(() => read({ ...artifacts, [name]: data.subarray(1) }), invalid);
    const corrupt = read({ ...artifacts, [name]: Buffer.alloc(data.length) });
    assert.throws(() => corrupt.sections[0].sourceHtml, invalid);
  });
}

test('packed chapters retain independent bounded storage and discover poster and CSS inputs without re-inflating', () => {
  const config = resolveConfig({});
  const packing = new EbookPacking(config);
  const sections = [], lines = [];
  for (let i = 0; i < 800; i++) {
    const blockId = 'b' + i, text = '第' + i + '章 🫖' + (i === 421 ? '雪'.repeat(200000) : '');
    const section = {
      order: i + 1, href: 'text/' + i + '.xhtml', blocks: [blockId],
      sourceHtml: '<p>' + text + '</p>', styles: [], stylesheets: [],
      styledContent: i === 100 ? [
        { tag: 'span', attributes: { style: 'background:url(bg.png)' } },
        { tag: 'video', attributes: { style: 'background:url(bg.png)', poster: 'image.png' }, blockId },
      ] : [],
    };
    lines.push(text);
    sections.push(section);
    packing.finishSection(section, [text], [{ startLine: i + 1, endLine: i + 1 }], [{ label: 'paragraph', text }]);
  }
  const packed = packing.document({ sections, texts: [] });
  const index = packing.index({ blocks: [] });
  const source = Buffer.concat([...packing.sources]);
  assert.equal(source.length, packing.sourceBytes);
  assert.deepEqual(Buffer.concat([...packing.views]), Buffer.from(lines.join('\n') + '\n'));
  assert.ok([...packing.sources].length > 1 && [...packing.sources].length < 10);
  assert.ok([...packing.sources].reduce((n, part) => n + part.buffer.byteLength, 0) < source.length * 3);
  unpackEbook(packed, index, lines, source, config);
  for (const i of [0, 421, 799, 100]) assert.equal(packed.sections[i].sourceHtml, '<p>' + lines[i] + '</p>');
  assert.equal(packing.assets.sections.length, 1);
  assert.deepEqual(collectEbookCssReferences(packing.assets), [{ href: 'text/100.xhtml', source: 'bg.png', section: 101 }]);
  assert.deepEqual(packing.assets.posters, [{ href: 'text/100.xhtml', source: 'image.png', section: 101,
    kind: 'img', usage: 'poster', alt: 'Video poster', blockId: 'b100' }]);
});

test('serial ebook worker keeps request state isolated and retires on failure, memory pressure and idle expiry', async t => {
  const { source, directory } = await fixture(t, epubFixture({ html }));
  const config = resolveConfig({ workerIdleMs: 10000, workerIdleMemoryMb: 256 });
  const thread = new ReaderThread(config);
  t.after(() => thread.dispose());
  const run = (name, path = source) => readEbook(path, join(directory, name), 'epub', config, undefined, undefined, thread);
  const first = await run('one');
  const worker = thread.live;
  assert.ok(worker);
  const second = await run('two');
  assert.equal(thread.live, worker);
  assert.deepEqual(first, second);
  const corrupt = join(directory, 'broken.epub');
  await writeFile(corrupt, 'damaged');
  await assert.rejects(run('three', corrupt));
  assert.equal(thread.live, undefined);
  config.workerIdleMemoryMb = 1;
  await run('four');
  assert.equal(thread.live, undefined);
  config.workerIdleMemoryMb = 256;
  config.workerIdleMs = 10;
  await run('five');
  await new Promise(resolve => setTimeout(resolve, 100));
  assert.equal(thread.live, undefined);
});
