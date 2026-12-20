import assert from 'node:assert/strict';
import test from 'node:test';
import { pairedArrows, wmfPairedArrows } from '../dist/office/paired-arrows.js';
import { placeableWmf } from '../dist/office/office-metafile.js';
import { exportWordPortable, projectWord, projectWordResource } from '../dist/word/word-projector.js';
import { resourceUri } from '../dist/resource-uri.js';
import { DocumentService } from '../dist/document-service.js';
import { BINARY_DOC_TEXT, minimalBinaryDoc } from './binary-doc-fixture.js';
import { memorySource } from './core-facts-fixtures.js';
import { standardWmf } from './office-image-fixtures.js';
import { build, docx, R } from './word-docx-fixture.js';
import { workspaceTemporary, removeTemporaryWorkspace } from './workspace-temporary.js';

const segments = [[10, 30, 130, 30], [34, 79, 10, 60], [106, 11, 130, 30], [130, 60, 10, 60]];
const source = (extra = []) => placeableWmf(standardWmf([
  [0x20b, 0, 0], [0x20c, 90, 140], [0x2fa, 0, 1, 0, 0, 0], [0x12d, 0],
  ...segments.map(points => [0x325, 2, ...points]), ...extra, [0],
]), [0, 0, 140, 90]);
const picture = (x = 21, id = 'one', extra = '') => `<w:r><w:pict>
  <v:shape id="${id}" type="#_x0000_t75" style="position:absolute;left:0;margin-left:${x}pt;margin-top:1pt;width:18pt;height:11.6pt;${extra}" o:allowincell="f">
    <v:imagedata r:id="p"/></v:shape><o:OLEObject Type="Embed" ProgID="Word.Picture.8" ShapeID="${id}" r:id="d"/>
  </w:pict></w:r>`;
const sentence = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const file = xml => build(xml, { extra: { 'word/one.wmf': source(), 'word/child.bin': minimalBinaryDoc() },
  rels: [['d', R + 'oleObject', 'child.bin', false], ['p', R + 'image', 'one.wmf', false]] });
const options = { uri: route => resourceUri('test.docx', route, 1) };

test('a two-harpoon sign requires both end ticks, matching spans and no additional paint', () => {
  assert.equal(pairedArrows(segments), '⇌');
  assert.equal(pairedArrows(segments.map(([a, b, c, d]) => [140 - a, b, 140 - c, d])), '⇋');
  assert.equal(wmfPairedArrows(source()).symbol, '⇌');
  assert.equal(wmfPairedArrows(source([[0x41b, 90, 140, 0, 0]])), undefined);
  assert.equal(wmfPairedArrows(source().subarray(0, -2)), undefined);
  for (const change of [[35, 79, 11, 60], [34, 41, 10, 60], [34, 80, 10, 65], [130, 60, 108, 80]]) {
    assert.equal(pairedArrows(segments.with(1, change)), undefined);
  }
});

test('two horizontal gaps preserve both drawing owners, unresolved gaps retain the corresponding image and source', async () => {
  const body = picture(65, 'right') + picture(14, 'left') + sentence('P    Q ∧ R    S');
  const graph = await file(`<w:p>${body}</w:p>`);
  const projected = projectWord(graph, options);
  assert.deepEqual(projected.lines, ['P ⇌ Q ∧ R ⇌ S']);
  for (const [i, item] of graph.objects.filter(o => o.kind === 'object').entries()) {
    const span = projected.sourceMap.spans.find(s => s.sourceId === item.sourceId && s.generated);
    assert.equal(span.startChar, i ? 1 : 9);
  }
  const portable = exportWordPortable(graph, 'reading.txt', options);
  assert.match(portable.markdown, /P ⇌ Q ∧ R ⇌ S/u);
  for (const xml of [picture(21, 'default', 'top:52pt'), picture(21, 'shown', 'mso-position-horizontal-relative:page'),
    picture(21, 'rotate', 'rotation:90'), picture().replace('Type="Embed"', 'Type="Link"'),
    picture().replace('ShapeID="one"', 'ShapeID="not-one"'), picture().replace('r:id="p"', 'r:id="p" cropbottom="1200f"')]) {
    const source = await file(`<w:p>${xml}${sentence('P    Q')}</w:p>`);
    assert.doesNotMatch(projectWord(source, options).lines.join(''), /P ⇌ Q/u);
  }
  for (const text of [picture() + sentence('P    Q    R'), picture(500) + sentence('P    Q'),
    picture() + picture(24, 'overlap') + sentence('P    Q    R')]) {
    const lines = projectWord(await file(`<w:p>${text}</w:p>`), options).lines;
    assert.match(lines.join(''), /\[floating image figures\/1 · labels "⇌"\]/u);
    assert.doesNotMatch(lines.join(''), /P ⇌/u);
  }
});

test('a fixed Word table resolves an outside-cell sign in only one column with an explicit blank', async () => {
  const pos = 'mso-position-horizontal:absolute;mso-position-vertical:absolute;mso-position-horizontal-relative:text;mso-position-vertical-relative:text';
  const raw = `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/><w:tblInd w:type="dxa" w:w="200"/></w:tblPr>
   <w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="2400"/></w:tblGrid><w:tr>
    <w:tc><w:p>${picture(84, 'one', pos)}${sentence('P')}</w:p></w:tc>
    <w:tc><w:p>${sentence('P    Q')}</w:p></w:tc></w:tr></w:tbl>`;
  const graph = await file(raw);
  const table = projectWordResource(graph, 'tables/1/reading.txt', options);
  assert.match(table.lines.join('\n'), /\| P \| P ⇌ Q \|/u);
  for (const text of [raw.replace('fixed','autofit'), raw.replace('84pt','44pt'), raw.replace('P    Q','P    Q    R'),
    raw.replace('allowincell="f"', 'allowincell="t"')]) {
    const output = projectWord(await file(text), options).lines.join('\n');
    assert.match(output, /floating image figures\/1/u);
    assert.doesNotMatch(output, /P ⇌/u);
  }
});

test('an embedded sign has one entry per verified payload and preview, with every occurrence retained in the report', async t => {
  const workspace = await workspaceTemporary('word-drawing-inventory-');
  const service = new DocumentService({}, { workspace });
  t.after(async () => { await service.close(); await removeTemporaryWorkspace(workspace); });
  const extra = { 'word/sign.wmf': source(), 'word/other.wmf': source() };
  const rels = [['p', R + 'image', 'sign.wmf', false], ['other', R + 'image', 'other.wmf', false]];
  const xml = [1, 2, 3, 4, 5].map(i => {
    const doc = minimalBinaryDoc();
    if (i === 3) doc.write('X', doc.indexOf(Buffer.from(BINARY_DOC_TEXT, 'utf16le')), 'utf16le');
    if (i < 5) {
      extra[`word/obj${i}.bin`] = doc;
      rels.push(['d' + i, R + 'oleObject', `obj${i}.bin`, false]);
    }
    // Reuse a child with a different picture in the final placement.
    const placement = picture(21, 'shape' + i).replace('r:id="d"', `r:id="d${i === 5 ? 3 : i}"`)
      .replace('r:id="p"', i >= 4 ? 'r:id="other"' : 'r:id="p"');
    return `<w:p>${placement}${sentence('P    Q')}</w:p>`;
  }).join('');
  const args = { source: memorySource('signs.docx', docx(xml, { extra, rels })), format: 'docx' };
  const parent = await service.readResource(args);
  const index = await service.readResource({ ...args, resourceUri: parent.root + '/embedded/index.txt' });
  assert.equal(index.lines.length, 4);
  assert.match(index.lines[3].text, /preview figures\/5/u);
  assert.match(index.lines[0].text, /^⇌ ×2 · docio:\/\/signs\.docx\/embedded\/paired-arrows\.doc\/versions\/1 \(preview figures\/1\)$/u);
  const report = await service.readResource({ ...args, resourceUri: parent.root + '/meta/report.json', limit: 2000 });
  const { embedded } = JSON.parse(report.lines.map(l => l.text).join('\n'));
  assert.equal(embedded.length, 5);
  assert.deepEqual(embedded.map(x => x.previewRoute), [1, 2, 3, 4, 5].map(i => `figures/${i}/image.png`));
  assert.equal(embedded[0].uri, embedded[1].uri);
  assert.equal(embedded[2].uri, embedded[4].uri);
  assert.equal(new Set(embedded.map(x => x.uri)).size, 3);
  const child = await service.readResource({ ...args, format: 'doc', resourceUri: embedded[1].uri });
  assert.match(child.lines.map(l => l.text).join(' '), /docio binary Word/u);
});
