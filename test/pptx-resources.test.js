import assert from 'node:assert/strict';
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test, { suite } from 'node:test';
import { createHash } from 'node:crypto';
import { strToU8, unzipSync, zipSync } from 'fflate';
import sharp from 'sharp';
import { DocumentService } from '../dist/document-service.js';
import { planOutline } from '../dist/presentation/outline.js';
import { publishPresentationEvidence } from '../dist/pptx/presentation-evidence.js';
import { hostHarness } from './host-document-fixture.js';
import { sharedWorkers, suiteConcurrency } from './helpers/worker-pool.js';
import { memorySource } from './core-facts-fixtures.js';
import { removeTemporaryWorkspace, workspaceTemporary } from './workspace-temporary.js';
import { frame, namedOlePackage, object } from './pptx-ole-fixture.js';
import { fieldDiagram } from './office-image-fixtures.js';
import { mathTypeOle } from './embedded-equation-fixture.js';
import { docx } from './word-docx-fixture.js';
import { fixtureWorkbook } from '../scripts/fixture-workbook.mjs';

const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const XML = `xmlns:p="${P}" xmlns:r="${R}" xmlns:a="${A}"`;
const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC', 'base64');
const rels = (...items) => `<Relationships xmlns="${PKG}">${items.map(([id, type, target, mode]) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"${mode ? ` TargetMode="${mode}"` : ''}/>`).join('')}</Relationships>`;
const paragraph = text => `<a:p><a:r><a:t>${text}</a:t></a:r></a:p>`;
const bounds = (x, y, w, h) => `<a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/>`;
const shape = (id, content, x, y) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Text ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
  <p:spPr><a:xfrm>${bounds(x, y, 20, 10)}</a:xfrm></p:spPr><p:txBody>${content}</p:txBody></p:sp>`;
const table = (id, y) => `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table ${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
  <p:xfrm>${bounds(100, y, 300, 60)}</p:xfrm><a:graphic><a:graphicData uri="${A}/table"><a:tbl><a:tblGrid><a:gridCol w="200"/><a:gridCol w="100"/></a:tblGrid>
  <a:tr h="30"><a:tc gridSpan="2"><a:txBody>${paragraph('Merged heading')}</a:txBody></a:tc><a:tc hMerge="1"/></a:tr>
  <a:tr h="30"><a:tc/><a:tc/></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
const picture = (id, y) => `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Picture ${id}" descr="Source image ${id}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
  <p:blipFill><a:blip r:embed="image"/></p:blipFill><p:spPr><a:xfrm>${bounds(100, y, 100, 100)}</a:xfrm></p:spPr></p:pic>`;
const slide = body => `<p:sld ${XML} xmlns:d="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/></p:nvGrpSpPr><p:grpSpPr/>${body}</p:spTree></p:cSld></p:sld>`;

function file(poison = false, images, thirdSlide = false, unavailablePictures = false) {
  const firstImage = images ? 'first.jpg' : 'picture.png';
  const invalid = '<!DOCTYPE p:sld [<!ENTITY x "unselected source">]>' + slide('');
  const parts = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/ppt/main.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/></Types>',
    '_rels/.rels': rels(['main', 'officeDocument', 'ppt/main.xml']),
    'ppt/main.xml': `<p:presentation ${XML}><p:sldIdLst><p:sldId id="256" r:id="s1"/><p:sldId id="257" r:id="s2"/>${thirdSlide ? '<p:sldId id="258" r:id="s3"/>' : ''}</p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>`,
    'ppt/_rels/main.xml.rels': rels(['s1', 'slide', 'slides/first.xml'], ['s2', 'slide', 'slides/second.xml'],
      ...(thirdSlide ? [['s3', 'slide', 'slides/third.xml']] : [])),
    'ppt/slides/first.xml': poison === true ? invalid
      : slide(shape(2, paragraph('First slide only'), 100, 100) + table(3, 200) + picture(4, 400)),
    'ppt/slides/second.xml': poison === 2 ? invalid : slide(shape(5, paragraph('Second slide only &#xE044;'), 100, 100) + table(7, 200)
      + shape(8, '<a:p><d:m><m:oMath><m:r><m:t>x+1</m:t></m:r></m:oMath></d:m></a:p>', 130, 240) + picture(9, 400)
      + shape(10, paragraph('[Table carried literally]'), 100, 550)
      + shape(11, '<a:p><d:m><m:oMath><m:r><m:t>x+1</m:t></m:r></m:oMath></d:m>'
        + '<a:r><a:rPr baseline="30000"/><a:t>2</a:t></a:r></a:p>'
        + '<a:p><a:r><a:t>Start</a:t></a:r><a:r><a:rPr baseline="-25000"/>'
        + '<a:t>&lt;&amp;&gt;</a:t></a:r><a:r><a:t> Complete</a:t></a:r></a:p>', 100, 600)),
    'ppt/slides/_rels/first.xml.rels': unavailablePictures ? rels(['image', 'image', 'https://example.invalid/image.png', 'External'])
      : rels(['image', 'image', `../media/${firstImage}`]),
    'ppt/slides/_rels/second.xml.rels': rels(['image', 'image', `../media/${unavailablePictures ? 'missing.png' : images ? 'second.jpg' : firstImage}`]),
    [`ppt/media/${firstImage}`]: images?.[0] ?? png,
    ...(images && { 'ppt/media/second.jpg': images[1] }),
    ...(thirdSlide && {
      'ppt/slides/third.xml': slide(shape(2, paragraph('Third slide only'), 100, 100) + table(3, 200) + picture(4, 400)),
      'ppt/slides/_rels/third.xml.rels': rels(['image', 'image', `../media/${firstImage}`]),
    }),
  };
  return Buffer.from(zipSync(Object.fromEntries(Object.entries(parts).map(([name, payload]) => [name, typeof payload === 'string' ? strToU8(payload) : payload]))));
}

async function service(t, input, config = {}) {
  const workspace = await sharedWorkers.workspace('pptx');
  const pooled = await sharedWorkers.dependencies(config);
  const app = new DocumentService(config, { ...pooled, workspace });
  const derived = app.derive.bind(app);
  const calls = [];
  app.derive = async (op, args, options) => {
    if (op === 'parse') calls.push(args.page);
    return derived(op, args, options);
  };
  t.after(async () => { await app.close(); await removeTemporaryWorkspace(workspace); });
  const source = { path: 'deck.pptx', identity: 'presentation-fixture', world: 'test', scope: 'test',
    stat: async () => ({ kind: 'file', version: 'v1', size: input.byteLength }), open: async function* () { yield input; } };
  return { app, args: { source, format: 'pptx' }, calls, workspace };
}

function pictureGrid({ first, second, last = 'B', value = '', id = 20, height = 60 }) {
  const cell = (body, fill) => `<a:tc><a:txBody><a:bodyPr/>${body}</a:txBody>${fill ? '<a:tcPr>' + fill + '</a:tcPr>' : ''}</a:tc>`;
  const row = (art, label, text) => `<a:tr h="${height}">${cell(typeof art === 'string' ? art : paragraph(text), art?.picture)}${cell(paragraph(label))}</a:tr>`;
  return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
    <p:xfrm>${bounds(120, 220, 400, 120)}</p:xfrm><a:graphic><a:graphicData uri="${A}/table"><a:tbl>
      <a:tblGrid><a:gridCol w="200"/><a:gridCol w="200"/></a:tblGrid>
      ${row(first, 'A', '')}${row(second, last, value)}
    </a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
}

const blipCell = offsets => ({ picture: `<a:blipFill><a:blip r:embed="image"/><a:stretch><a:fillRect ${offsets}/></a:stretch></a:blipFill>` });
const cropGrid = { first: blipCell('r="-100000" b="-100000"'), second: blipCell('r="-100%" t="-100%"') };

async function inkDeck({ rotate, differentId, customType } = {}) {
  const bytes = unzipSync(file());
  const p14 = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
  const stroke = (id, y) => {
    const area = bounds(190500, y, 381000, 190500);
    return `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:p14="${p14}">
      <mc:Choice Requires="p14"><p:contentPart r:id="pad">
      <p14:nvContentPartPr><p14:cNvPr id="${differentId ? id + 1 : id}"/></p14:nvContentPartPr>
      <p14:xfrm>${area}</p14:xfrm></p:contentPart></mc:Choice>
      <mc:Fallback><p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Ink ${id}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="pen"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
        <p:spPr><a:xfrm${rotate ? ' rot="900000"' : ''}>${area}</a:xfrm></p:spPr>
      </p:pic></mc:Fallback></mc:AlternateContent>`;
  };
  bytes['[Content_Types].xml'] = strToU8(Buffer.from(bytes['[Content_Types].xml']).toString().replace('</Types>',
    `<Override PartName="/ppt/ink/page.xml" ContentType="${customType ?? 'application/inkml+xml'}"/></Types>`));
  const base = picture(2, 0).replace(bounds(100, 0, 100, 100), bounds(0, 0, 952500, 952500));
  bytes['ppt/slides/first.xml'] = strToU8(slide(base + stroke(3, 190500) + stroke(4, 571500)));
  bytes['ppt/slides/_rels/first.xml.rels'] = strToU8(rels(['image', 'image', '../media/picture.png'],
    ['pen', 'image', '../media/pen.png'], ['pad', 'customXml', '../ink/page.xml']));
  bytes['ppt/ink/page.xml'] = strToU8(`<ink xmlns="http://www.w3.org/2003/InkML"><definitions><brush xml:id="highlight">
    <brushProperty name="color" value="#FFDD00"/><brushProperty name="rasterOp" value="maskPen"/>
    </brush></definitions><trace brushRef="#highlight">0 0, 20 0</trace></ink>`);
  bytes['ppt/media/picture.png'] = await sharp({ create: { width: 100, height: 100, channels: 3, background: '#aaccee' } }).png().toBuffer();
  bytes['ppt/media/pen.png'] = await sharp({ create: { width: 40, height: 20, channels: 4, background: 'black' } }).png().toBuffer();
  return Buffer.from(zipSync(bytes));
}

suite('PPTX resources', { concurrency: suiteConcurrency(4) }, () => {

test('a checked ink layer projects one image while retaining all source appearances and mask pen coverage', async t => {
  const { app, args } = await service(t, await inkDeck());
  const page = await app.readResource({ ...args, page: 1 });
  assert.deepEqual(page.lines.map(l => l.text), ['[Slide 1]', '[figure slides/1/figures/4 · 2 ink strokes]']);
  const path = page.root + '/slides/1/figures/';
  assert.deepEqual(page.references.filter(r => r.kind === 'image').map(r => r.uri), [path + '4/image.png']);
  const load = async n => (await app.renderResource({ ...args, resourceUri: path + n + '/image.png', imageOutput: 'attachment' })).image;
  const layer = await app.renderResource({ ...args, resourceUri: path + '4/image.png', imageOutput: 'attachment' });
  assert.equal(layer.label.evidence, 'ink composite');
  const original = await load(2);
  assert.deepEqual(await load(3), original);
  assert.equal((await sharp(original).metadata()).width, 40);
  const rgba = await sharp(layer.image).ensureAlpha().raw().toBuffer();
  for (const [y, blue] of [[20, 238], [60, 0], [100, 238], [140, 0]]) {
    const start = 4 * (y * 200 + 70);
    assert.deepEqual([...rgba.subarray(start, start + 4)], [170, 204, blue, 255]);
  }
  const all = await app.readResource({ ...args, limit: 60 });
  assert.equal(all.lines.filter(l => l.text.includes('slides/1/figures')).length, 1);
  const md = await app.exportResource({ ...args, pages: '1', exportFormat: 'markdown', include_assets: true });
  assert.equal(md.assetFiles.length, 1);
  const text = md.mainFiles.find(file => file.name === md.main).data.toString();
  assert.match(text, /!\[Figure 4 · 2 ink strokes\]/u);
  assert.doesNotMatch(text, /slides\/1\/figures/u);
});

test('saved Visio labels follow only the full placement and survive export beside its own image', async t => {
  const parts = unzipSync(file());
  const drawing = object('diagram', 'Visio.Drawing.11', { saved: true }).replace('Saved preview', 'Picture 10');
  const cropped = drawing.replace('id="99"', 'id="100"').replace('</p:blipFill>', '<a:srcRect t="40000"/></p:blipFill>');
  parts['ppt/slides/first.xml'] = strToU8(slide(frame(10, drawing) + frame(20, cropped)));
  parts['ppt/slides/_rels/first.xml.rels'] = strToU8(rels(['image', 'image', '../media/fields.emf'],
    ['diagram', 'oleObject', '../embeddings/diagram.bin']));
  parts['ppt/media/fields.emf'] = fieldDiagram();
  parts['ppt/embeddings/diagram.bin'] = strToU8('unrecognized payload');
  const { app, args } = await service(t, Buffer.from(zipSync(parts)));
  const page = await app.readResource({ ...args, page: 1 });
  const text = page.lines.map(l => l.text).join('\n');
  assert.match(text, /\[figure slides\/1\/figures\/1 · Visio preview\]\n\[labels\] 6 │ 5 │ 6\n  甲 │ 乙 │ 丙/u);
  assert.match(text, /\[figure slides\/1\/figures\/2 · Visio preview\]/u);
  assert.equal(text.match(/\[labels\]/gu)?.length, 1);
  assert.doesNotMatch(text, /Visio\.Drawing|PPTX_EMBEDDED_DOCUMENT_UNAVAILABLE/u);
  for (const exportFormat of ['markdown', 'html']) {
    const result = await app.exportResource({ ...args, pages: '1', exportFormat, include_assets: true });
    const source = result.mainFiles[0].data.toString();
    assert.match(source, exportFormat === 'markdown' ? /!\[Figure 1 · Visio preview\]/u : /<img /u);
    assert.match(source, /甲 │ 乙 │ 丙/u);
    if (exportFormat === 'markdown') assert.match(source, /6 │ 5 │ 6  \n/u);
  }
});

test('ink folding requires verified shapes, unambiguous geometry and a published layer', async t => {
  for (const opts of [{ differentId: true }, { customType: 'application/xml' }, { rotate: true }, { budget: true }]) {
    const { app, args } = await service(t, await inkDeck(opts), opts.budget ? { maxImageBytes: 512 } : {});
    const page = await app.readResource({ ...args, page: 1 });
    assert.equal(page.lines.filter(l => l.text.includes('slides/1/figures')).length, 3);
    assert.equal(page.lines.filter(l => l.text.includes('ink stroke')).length, opts.rotate || opts.budget ? 2 : 0);
  }
});

async function tableDeck(t, body) {
  const bytes = unzipSync(file());
  bytes['ppt/slides/first.xml'] = strToU8(slide(body));
  bytes['ppt/media/picture.png'] = await sharp({ create: { width: 240, height: 72, channels: 3, background: 'blue' } }).png().toBuffer();
  const { app, args } = await service(t, Buffer.from(zipSync(bytes)));
  const page = await app.readResource({ ...args, page: 1 });
  const path = page.root + '/slides/1/tables/1/';
  const grid = await app.readResource({ ...args, resourceUri: path + 'reading.txt' });
  return { app, args, page, grid, path, png: bytes['ppt/media/picture.png'] };
}

test('coherent cell crops use the table address once for the shared grid, with inline export evidence', async t => {
  const { app, args, page, grid, path, png } = await tableDeck(t, pictureGrid(cropGrid));
  const source = path + 'image.png';
  for (const view of [page, grid]) {
    const lines = view.lines.map(row => row.text).join('\n');
    assert.equal(lines.match(/slides\/1\/tables\/1/gu)?.length, 1, lines);
    assert.equal(lines.match(/\[crop\]/gu)?.length, 2, lines);
    assert.match(lines, /read_image/u);
    assert.doesNotMatch(lines, /figures\/|\.png|image cell/u);
    assert.deepEqual(view.references.filter(item => item.kind === 'image').map(item => item.uri), [source]);
    assert.ok(!view.alerts.some(alert => alert.code === 'TABLE_IMAGE_CELLS'));
  }
  const saved = await app.renderResource({ ...args, resourceUri: source, imageOutput: 'attachment' });
  assert.equal(saved.evidenceKind, 'embedded-asset');
  assert.deepEqual(saved.image, Buffer.from(png));
  const md = await app.exportResource({ ...args, pages: '1', exportFormat: 'markdown', include_assets: true });
  const text = md.mainFiles.find(file => file.name === md.main).data.toString();
  assert.equal(md.assetFiles.length, 1);
  assert.equal((text.match(/!\[/gu) ?? []).length, 1);
  assert.doesNotMatch(text, /read_image/u);
});

test('repeating a whole picture preserves the text in a mixed cell and the image in both exported cells', async t => {
  const fill = blipCell('');
  const { app, args, page, grid, path } = await tableDeck(t, pictureGrid({ first: fill, second: fill, value: 'Marker' }));
  for (const view of [page, grid]) {
    const lines = view.lines.map(row => row.text).join('\n');
    assert.match(lines, /Marker \[image slides\/1\/figures\/1\]/u);
    assert.doesNotMatch(lines, /crop|\.png/u);
    assert.equal(view.references.filter(r => r.kind === 'image').length, 1);
  }
  for (const exportFormat of ['markdown', 'html']) {
    const out = await app.exportResource({ ...args, resourceUri: path + 'reading.txt', exportFormat, include_assets: true });
    const text = out.mainFiles.find(file => file.name === out.main).data.toString();
    assert.equal(out.assetFiles.length, 1);
    assert.match(text, /Marker (?:<img|!\[)/u);
    assert.equal((text.match(/<img|!\[/gu) ?? []).length, 2);
    assert.doesNotMatch(text, /slides\/1\/figures/u);
  }
});

test('image addresses inside slide tables are local to the slide for selected and complete readings', async t => {
  const parts = unzipSync(file()), fill = blipCell('');
  parts['ppt/slides/second.xml'] = strToU8(slide(pictureGrid({ first: fill, second: fill, value: 'Marker' })));
  const bytes = Buffer.from(zipSync(parts));
  const { app, args } = await service(t, bytes);
  const all = await app.readResource({ ...args, limit: 200 });
  const expected = 'Marker [image slides/2/figures/1]';
  assert.ok(all.lines.some(row => row.text.includes(expected)));
  const selected = await service(t, bytes);
  assert.ok((await selected.app.readResource({ ...selected.args, page: 2 })).lines.some(row => row.text.includes(expected)));
});

test('crop coordinates distinguish placements of one image when they do not match the table grid', async t => {
  const { app, page, args } = await tableDeck(t, pictureGrid({ ...cropGrid, second: blipCell('l="-100000"') }));
  const images = page.references.filter(r => r.kind === 'image');
  assert.equal(images.length, 2);
  const results = await Promise.all(images.map(r => app.renderResource({ ...args, resourceUri: r.uri })));
  assert.deepEqual(results.map(r => [r.width, r.height]), [[120, 36], [120, 72]]);
});

test('an alternate math table must agree on frame, cell ownership, text and image alignment', async t => {
  const math = value => `<a:p><d:m><m:oMath><m:r><m:t>${value}</m:t></m:r></m:oMath></d:m></a:p>`;
  const primary = pictureGrid({ first: math('x'), second: math('y'), height: 0 });
  const alternate = spec => `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
    <mc:Choice Requires="d">${primary}</mc:Choice><mc:Fallback>${pictureGrid(spec)}</mc:Fallback></mc:AlternateContent>`;
  for (const [spec, accepted] of [[cropGrid, true], [{ ...cropGrid, last: 'changed' }, false],
    [{ ...cropGrid, id: 21 }, false], [{ ...cropGrid, second: cropGrid.first }, false]]) {
    const { app, args, path, page, grid } = await tableDeck(t, alternate(spec));
    const table = grid.lines.map(row => row.text).join('\n');
    assert.match(table, /\$x\$/u);
    assert.match(table, /\$y\$/u);
    assert.doesNotMatch(table, /crop|image|figures|changed/u);
    assert.ok(!page.references.some(r => r.kind === 'image'));
    const state = await app.resources.registry.load(page.source.mount);
    assert.equal(state.resources['slides/1/tables/1/image.png'].evidenceKind, accepted ? 'embedded-asset' : 'page-crop');
    if (accepted) assert.equal((await app.renderResource({ ...args, resourceUri: path + 'image.png' })).width, 240);
  }
});

test('progressive slides retain figure routes and exported images when the deck folds repeated placements', async t => {
  const parts = unzipSync(file()), pages = [1, 2, 3, 4, 5, 6];
  parts['ppt/main.xml'] = strToU8(`<p:presentation ${XML}><p:sldIdLst>${pages.map(n => `<p:sldId id="${255+n}" r:id="s${n}"/>`).join('')}</p:sldIdLst></p:presentation>`);
  parts['ppt/_rels/main.xml.rels'] = strToU8(rels(...pages.map(n => [`s${n}`, 'slide', `slides/step${n}.xml`])));
  for (const n of pages) {
    const overlay = shape(9, paragraph(`Step ${n}: position ${n * 5}`), 20, 500);
    const group = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="10" name="Layer"${n % 2 ? '' : ' hidden="1"'}/></p:nvGrpSpPr>
      <p:grpSpPr>${n > 1 && n % 2 ? '<a:effectLst><a:softEdge rad="500000"/></a:effectLst>' : ''}</p:grpSpPr>
      ${picture(8, 5100)}</p:grpSp>`;
    const figures = picture(2, 10) + picture(3, 130)
      + picture(4, 250).replace('Source image 4', `Current point ${n}`)
      + picture(5, 370).replace('<a:xfrm>', '<a:xfrm flipH="1">') + picture(6, n * 600)
      + picture(7, 4000).replace('<p:nvPr/>', '<p:nvPr><a:videoFile r:link="video"/></p:nvPr>');
    parts[`ppt/slides/step${n}.xml`] = strToU8(slide(figures + group + overlay));
    parts[`ppt/slides/_rels/step${n}.xml.rels`] = strToU8(rels(['image', 'image', '../media/picture.png']));
  }
  const deckBytes = Buffer.from(zipSync(parts));
  const { app, args } = await service(t, deckBytes);
  const deck = await app.readResource({ ...args, limit: 100 });
  const lines = deck.lines.map(line => line.text);
  assert.deepEqual(lines.filter(line => line.includes('[repeated')), pages.slice(1).map(() =>
    '[repeated figures 1–2 · see slides/1]'));
  for (const n of pages) {
    for (const id of n % 2 ? [3, 4, 5, 7] : [3, 4, 5]) {
      const caption = id === 3 ? ` · alt "Current point ${n}"` : '';
      assert.ok(lines.includes(`[figure slides/${n}/figures/${id}${caption}]`));
    }
    assert.ok(!lines.includes(`[figure slides/${n}/figures/6]`));
    assert.ok(lines.includes('[video · original unavailable]'));
    if (n % 2 === 0) assert.ok(!lines.includes(`[figure slides/${n}/figures/7]`));
    assert.ok(lines.includes(`Step ${n}: position ${n * 5}`));
  }
  const hiddenDeck = await app.readResource({ ...args, resourceUri: deck.root + '/hidden/reading.txt', limit: 100 });
  for (const n of [2, 4, 6]) {
    assert.ok(hiddenDeck.lines.some(line => line.text.includes(`slides/${n}/figures/7`)));
  }
  const allDeck = await app.readResource({ ...args, resourceUri: deck.root + '/all/reading.txt', limit: 100 });
  for (const n of pages) {
    assert.ok(allDeck.lines.some(line => line.text.includes(`slides/${n}/figures/7`)));
  }
  const leaf = await app.readResource({ ...args, resourceUri: deck.root + '/slides/5/reading.txt' });
  assert.ok(leaf.lines.some(line => line.text === '[figure slides/5/figures/1]'));
  assert.deepEqual((await app.renderResource({ ...args, resourceUri: deck.root + '/slides/5/figures/1/image.png' })).image, png);
  const exported = await app.exportResource({ ...args, exportFormat: 'html', pages: '1-', include_assets: true });
  assert.equal(exported.assetRecords.filter(asset => asset.status === 'available').length, 39);
  assert.equal(exported.mainFiles[0].data.toString().match(/<img /gu)?.length, 39);
  const narrow = await service(t, deckBytes, { readMaxLineLength: 32 });
  const narrowView = await narrow.app.readResource({ ...narrow.args, limit: 100 });
  assert.ok(narrowView.lines.some(line => line.text === '[figure slides/5/figures/1]'));
  assert.ok(narrowView.lines.every(line => !line.text.includes('[repeated')));
});

test('PPTX cover evidence follows layer order and validated opacity', async t => {
  const parts = unzipSync(file());
  const pic = (id, rel, y) => `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Cover"/></p:nvPicPr>
    <p:blipFill><a:blip r:embed="${rel}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
    <p:spPr><a:xfrm>${bounds(99, y, 40, 12)}</a:xfrm><a:prstGeom prst="rect"/></p:spPr></p:pic>`;
  const picturePath = 'ppt/media/transparent.png';
  parts[picturePath] = await sharp({ create: { width: 2, height: 2, channels: 4,
    background: { r: 128, g: 128, b: 128, alpha: 0 } } }).png().toBuffer();
  parts['ppt/slides/_rels/first.xml.rels'] = strToU8(rels(
    ['image', 'image', '../media/picture.png'], ['alpha', 'image', '../media/transparent.png']));
  parts['ppt/slides/first.xml'] = strToU8(slide(shape(14, paragraph('Covered author text'), 100, 101) + pic(15, 'image', 100)
    + shape(16, paragraph('Through transparent image'), 100, 201) + pic(17, 'alpha', 200)
    + pic(18, 'image', 300) + shape(19, paragraph('In front of image'), 100, 301)));
  const { app, args } = await service(t, Buffer.from(zipSync(parts)));
  const read = await app.readResource({ ...args, page: 1, limit: 80 });
  const lines = read.lines.map(line => line.text).join('\n');
  assert.doesNotMatch(lines, /Covered author text/u);
  assert.match(lines, /Through transparent image/u);
  assert.match(lines, /In front of image/u);
  const records = await app.readResource({ ...args, resourceUri: read.root + '/meta/slides/1/ir.json', limit: 1000 });
  assert.ok(JSON.parse(records.lines.map(line => line.text).join('\n')).records.some(({ item }) =>
    item.text === 'Covered author text' && item.occluded === true));
});

test('PPTX exposes visual layers beside a table and keeps numeric overlay rows as values', async t => {
  const parts = unzipSync(file());
  const values = (id, y, x, title, entries) => `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table"/></p:nvGraphicFramePr>
    <p:xfrm>${bounds(x, y, 300, 120)}</p:xfrm><a:graphic><a:graphicData uri="${A}/table">
      <a:tbl><a:tblPr firstRow="1"/><a:tblGrid><a:gridCol w="150"/><a:gridCol w="150"/></a:tblGrid>
      ${[title, entries].map(row => `<a:tr h="60">${row.map(value => `<a:tc><a:txBody>${paragraph(value)}</a:txBody></a:tc>`).join('')}</a:tr>`).join('')}
      </a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
  const custom = (id, x) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Path"/></p:nvSpPr>
    <p:spPr><a:xfrm>${bounds(x, 205, 10, 15)}</a:xfrm><a:custGeom><a:pathLst><a:path>
      <a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="10" y="15"/></a:lnTo>
    </a:path></a:pathLst></a:custGeom></p:spPr></p:sp>`;
  parts['ppt/slides/first.xml'] = strToU8(slide(custom(20, 130) + values(21, 200, 100, ['Monday', 'Tuesday'], ['Task', 'Quiz'])
    + values(22, 203, 100, ['9.14', '9.15'], ['9.21', '9.22']) + custom(23, 150)));
  const { app, args } = await service(t, Buffer.from(zipSync(parts)));
  const read = await app.readResource({ ...args, page: 1, limit: 80 });
  const lines = read.lines.map(line => line.text).join('\n');
  assert.ok(read.alerts.some(a => a.code === 'TABLE_OVERLAP_DETECTED'));
  assert.ok(read.alerts.some(a => a.code === 'TABLE_OVERLAY_SHAPES'));
  assert.doesNotMatch(lines, /inspect slides\//u);
  assert.match(lines, /r1c1="9\.14" r1c2="9\.15"/u);
  const data = await app.readResource({ ...args, resourceUri: read.root + '/meta/slides/1/tables/2/record.json', limit: 250 });
  const evidence = JSON.parse(data.lines.map(line => line.text).join('\n'));
  assert.equal(evidence.firstRowStyle, true);
  assert.equal(evidence.projection.sourceHeader, false);
  assert.deepEqual(evidence.overlappingTables.map(({ ordinal, position }) => [ordinal, position]), [[1, 'below']]);
  assert.deepEqual(evidence.visualOverlays.map(({ sourceObject, geometry }) => [sourceObject, geometry]),
    [['ppt/slides/first.xml#shape-23', 'custom-path']]);
});

test('saved formula images require matching local tag evidence and merge across runs without losing preview access', async t => {
  const parts = unzipSync(file());
  const source = value => `\\documentclass{article}&#10;\\usepackage{amsmath}&#10;\\begin{document}&#10;$${value}$&#10;\\end{document}`;
  const picture = (id, x, y, name, latex, extra = '') => `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Picture ${id}"
    title="IguanaTex Bitmap Display" descr="${source(latex)}"/><p:cNvPicPr/><p:nvPr><p:custDataLst><p:tags r:id="${name}"/>${extra}</p:custDataLst></p:nvPr></p:nvPicPr>
    <p:blipFill><a:blip r:embed="image"/><a:stretch/></p:blipFill><p:spPr><a:xfrm>${bounds(x, y, 16, 8)}</a:xfrm></p:spPr></p:pic>`;
  const text = `<p:sp><p:nvSpPr><p:cNvPr id="6"/></p:nvSpPr><p:spPr><a:xfrm>${bounds(10, 50, 200, 20)}</a:xfrm></p:spPr>
    <p:txBody><a:bodyPr wrap="none"/><a:p><a:r><a:t>从  </a:t></a:r><a:r><a:t>  到    .</a:t></a:r></a:p></p:txBody></p:sp>`;
  parts['ppt/slides/first.xml'] = strToU8(slide(text + picture(7, 60, 54, 'one', 'M_1') + picture(8, 150, 54, 'two', 'M_2')
    + picture(9, 100, 140, 'one', 'wrong') + picture(10, 100, 175, 'remote', 'external')
    + picture(11, 100, 210, 'one', 'M_1', '<p:tags r:id="two"/>') + table(20, 280)
    + picture(21, 340, 320, 'two', 'M_2')));
  parts['ppt/slides/_rels/first.xml.rels'] = strToU8(rels(['one', 'tags', '../tags/a.xml'], ['two', 'tags', '../tags/b.xml'],
    ['image', 'image', '../media/picture.png'], ['remote', 'tags', 'https://invalid.example/tags', 'External']));
  for (const [part, formula] of [['a', 'M_1'], ['b', 'M_2']]) {
    parts[`ppt/tags/${part}.xml`] = strToU8(`<p:tagLst xmlns:p="${P}"><p:tag name="LATEXADDIN" val="${source(formula)}"/></p:tagLst>`);
  }
  const { app, args } = await service(t, Buffer.from(zipSync(parts)));
  const model = await app.readResource({ ...args, page: 1, limit: 88 });
  const result = model.lines.map(l => l.text).join('\n');
  assert.match(result, /从 \$M_1\$ 到 \$M_2\$\./);
  assert.doesNotMatch(result, /Iguana|documentclass|external|wrong|structure unverified/);
  assert.match(result, /1 formula by position/);
  assert.equal(result.match(/\[figure slides/g)?.length, 3);
  const crop = await app.readResource({ ...args, resourceUri: model.root + '/slides/1/tables/1', limit: 12 });
  assert.match(crop.lines.map(line => line.text).join('\n'), /\$M_2\$/);
  assert.ok(crop.references.some(ref => ref.label === 'Saved formula previews by cell'));
  const evidence = await app.readResource({ ...args, resourceUri: model.root + '/meta/slides/1/tables/1/record.json', limit: 200 });
  const previews = JSON.parse(evidence.lines.map(line => line.text).join('\n')).formulaPreviews;
  assert.deepEqual(previews.map(({ row, column, resource }) => [row, column, resource]), [[1, 1, 'slides/1/figures/6/image.png']]);
});

test('PPTX binds independent equations to literal gaps in a single line and locates unresolved text overlays', async t => {
  const parts = unzipSync(file());
  const positioned = (id, x, y, width, height, content) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}"/></p:nvSpPr>
    <p:spPr><a:xfrm>${bounds(x, y, width, height)}</a:xfrm></p:spPr>
    <p:txBody><a:bodyPr wrap="none"/>${content}</p:txBody></p:sp>`;
  const math = text => `<a:p><d:m><m:oMath><m:r><m:t>${text}</m:t></m:r></m:oMath></d:m></a:p>`;
  parts['ppt/slides/first.xml'] = strToU8(slide(
    positioned(2, 50, 50, 400, 50, paragraph('For    and    define.'))
    + positioned(4, 200, 55, 55, 35, math('y')) + positioned(3, 110, 55, 55, 35, math('x'))
    + positioned(5, 50, 160, 400, 100, paragraph('First row') + paragraph('Second row'))
    + positioned(6, 200, 200, 55, 35, math('z'))));
  const { app, args } = await service(t, Buffer.from(zipSync(parts)));
  const read = await app.readResource({ ...args, page: 1, limit: 80 });
  const lines = read.lines.map(line => line.text).join('\n');
  assert.match(lines, /^For \$x\$ and \$y\$ define\.$/mu);
  assert.match(lines, /^\[positioned equation; verify text association\] \$z\$$/mu);
  const visual = read.alerts.find(item => item.code === 'PPTX_VISUAL_DETAIL');
  const number = read.lines.find(line => line.text.includes('positioned equation')).number;
  assert.deepEqual(visual?.lines, [{ start: number, end: number }]);
  assert.deepEqual(visual.unit, { kind: 'slide', index: 1 });
  const detail = await app.readResource({ ...args, resourceUri: read.root + '/meta/slides/1/ir.json', limit: 1000 });
  const records = JSON.parse(detail.lines.map(line => line.text).join('\n')).records.map(({ item }) => item);
  const prose = records.find(item => item.text === 'For    and    define.');
  assert.deepEqual(prose.prov[0].readingPosition.formulas.map(({ sourceObject, start, end }) => [sourceObject, start, end]), [
    ['ppt/slides/first.xml#shape-3/paragraph-1', 3, 7],
    ['ppt/slides/first.xml#shape-4/paragraph-1', 10, 14],
  ]);
  assert.equal(records.find(item => item.text === '$z$').positionedOverText, 'ppt/slides/first.xml#shape-5');
});

const equation = (id, name, x, y = 240) => frame(id, object(name, 'Equation.DSMT4', { saved: true }))
  .replace(/<p:xfrm>.*?<\/p:xfrm>/u, '<p:xfrm>' + bounds(x, y, 40, 12) + '</p:xfrm>');
const mtef = (character, extra = []) => mathTypeOle(Buffer.concat([
  Buffer.from([5, 1, 0, 6, 0]), Buffer.from('DSMT6\0\0'),
  Buffer.from([1, 0, 2, 0, 131, character.charCodeAt(0), 0, ...extra, 0, 0]),
]));

function groupedPicture({ offset = 1880000, second = false, missing = false, gap = '         ' } = {}) {
  const parts = unzipSync(file());
  const box = bounds(0, 0, 6500000, 456000);
  const text = shape(22, paragraph('给定初始值' + gap + '，再计算第二次迭代结果'), 0, 0)
    .replace(bounds(0, 0, 20, 10), box);
  const art = picture(23, 0).replace(bounds(100, 0, 100, 100), bounds(offset, 2000, 600000, 355000));
  const group = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="21" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr><a:xfrm>${box}<a:chOff x="0" y="0"/><a:chExt cx="6500000" cy="456000"/></a:xfrm></p:grpSpPr>
    ${text}${art}${second ? picture(24, 80000) : ''}</p:grpSp>`;
  parts['ppt/slides/first.xml'] = strToU8(slide(group));
  if (missing) delete parts['ppt/media/picture.png'];
  return Buffer.from(zipSync(parts));
}

test('a grouped image occupies a unique saved paragraph gap with a working route and in-place exports', async t => {
  const { app, args } = await service(t, groupedPicture());
  const page = await app.readResource({ ...args, page: 1 });
  const line = '给定初始值 [figure slides/1/figures/1]，再计算第二次迭代结果';
  assert.deepEqual(page.lines.map(l => l.text), ['[Slide 1]', line]);
  const figures = page.references.filter(r => r.kind === 'image');
  assert.equal(figures.length, 1);
  assert.equal(figures[0].uri, page.root + '/slides/1/figures/1/image.png');
  assert.deepEqual(figures[0].lines, [{ start: 2, end: 2 }]);
  for (const exportFormat of ['html', 'markdown']) {
    const result = await app.exportResource({ ...args, pages: '1', exportFormat, include_assets: true });
    const body = result.mainFiles.find(file => file.name === result.main).data.toString();
    assert.match(body, exportFormat === 'html' ? /给定初始值 <img [^>]+>，再计算/u : /给定初始值 !\[Figure 1\]\([^)]+\)，再计算/u);
    assert.equal(body.split('image-001.png').length - 1, 1);
    assert.equal(result.assetFiles.length, 1);
  }
});

test('narrow output, displaced or missing pictures, other members and extra gaps keep independent rows', async t => {
  for (const opts of [{ narrow: true }, { offset: 4650000 }, { second: true }, { missing: true }, { gap: '     a     ' }]) {
    const { app, args } = await service(t, groupedPicture(opts), opts.narrow ? { readMaxLineLength: 32 } : {});
    const reading = await app.readResource({ ...args, page: 1 });
    const lines = reading.lines.map(l => l.text);
    assert.ok(lines.some(line => /^给定初始值 [ a]+，再计算/u.test(line)), lines.join('\n'));
    assert.ok(lines.some(line => /^\[figure/u.test(line)), lines.join('\n'));
  }
});

test('a picture border follows its placed equation, never another paragraph reusing the preview ID', async t => {
  const parts = unzipSync(file());
  const outline = '<a:prstGeom prst="rect"/><a:ln w="38100"><a:solidFill><a:srgbClr val="3333FF"/></a:solidFill></a:ln>';
  const object = equation(14, 'decoded', 130).replace('</p:pic>', '<p:spPr>' + outline + '</p:spPr></p:pic>');
  const framed = picture(23, 400).replace('</p:spPr>', outline + '</p:spPr>');
  parts['ppt/slides/first.xml'] = strToU8(slide(shape(99, paragraph('caption'), 10, 110) + object + framed));
  parts['ppt/slides/_rels/first.xml.rels'] = strToU8(rels(['image', 'image', '../media/picture.png'],
    ['decoded', 'oleObject', '../embeddings/decoded.bin']));
  parts['ppt/embeddings/decoded.bin'] = mtef('x');
  for (const width of [32, 180]) {
    const { app, args } = await service(t, Buffer.from(zipSync(parts)), { readMaxLineLength: width });
    const reading = await app.readResource({ ...args, page: 1, limit: 50 });
    const body = reading.lines.map(line => line.text).join('\n');
    assert.match(body, /\ncaption\n\[blue box\] \$x\$\n\[blue box\][ \n]\[figure /u);
    assert.equal((body.match(/\[blue box\]/gu) ?? []).length, 2);
  }
});

test('positioned decoded equation previews remain available as table cell evidence', async t => {
  const parts = unzipSync(file());
  const page = 'ppt/slides/first.xml', relationships = 'ppt/slides/_rels/first.xml.rels';
  const equations = equation(14, 'decoded', 130) + equation(15, 'partial', 325) + equation(16, 'overlay', 130, 204);
  parts[page] = strToU8(Buffer.from(parts[page]).toString().replace('</p:spTree>', equations + '</p:spTree>'));
  parts[relationships] = strToU8(rels(['image', 'image', '../media/picture.png'],
    ['decoded', 'oleObject', '../embeddings/decoded.bin'], ['partial', 'oleObject', '../embeddings/partial.bin'],
    ['overlay', 'oleObject', '../embeddings/overlay.bin']));
  parts['ppt/embeddings/decoded.bin'] = mtef('x');
  parts['ppt/embeddings/partial.bin'] = mtef('y', [102, 1, 0x7a]);
  parts['ppt/embeddings/overlay.bin'] = mtef('z');
  const { app, args } = await service(t, Buffer.from(zipSync(parts)));
  const view = item => item.lines.map(line => line.text).join('\n');
  const reading = await app.readResource({ ...args, page: 1, limit: 150 });
  assert.match(view(reading), /r2c1="\$x\$"/u);
  assert.match(view(reading), /1 positioned formula outside the grid/u);
  assert.match(view(reading), /^\$z\$$/mu);
  assert.doesNotMatch(view(reading), /\[(?:figure|equation preview) slides\/1\/figures\/2\//u);
  assert.match(view(reading), /\[equation preview slides\/1\/figures\/3\]/u);
  const grid = await app.readResource({ ...args, resourceUri: reading.root + '/slides/1/tables/1/reading.txt' });
  assert.ok(grid.references.some(reference => reference.label === 'Saved formula previews by cell'));
  assert.ok(grid.references.some(reference => reference.label === 'Slide text with positioned formulas'));
  const path = 'slides/1/figures/2/image.png';
  const evidence = await app.readResource({ ...args, resourceUri: reading.root + '/meta/slides/1/tables/1/record.json', limit: 150 });
  const data = JSON.parse(view(evidence));
  assert.deepEqual(data.formulaPreviews, [{ row: 1, column: 0, picture: 'slide:1:pictures:2', resource: path }]);
  assert.equal(data.formulaOverlaySources.length, 1);
  const image = await app.renderResource({ ...args, resourceUri: `${reading.root}/${path}` });
  assert.deepEqual(image.image, png);
  const overlayImage = await app.renderResource({ ...args, resourceUri: reading.root + '/slides/1/figures/4/image.png' });
  assert.deepEqual(overlayImage.image, png);
  const full = await app.readResource({ ...args, limit: 100 });
  const ledger = await app.readResource({ ...args, resourceUri: reading.root + '/issues.txt', limit: 200 });
  const count = ledger.lines.find(line => line.text.startsWith('[Summary]')).text.match(/(\d+ actionable issues?(?:, \d+ info)?)/u)?.[1];
  assert.ok(count);
  assert.equal(full.explore.find(item => item.route === 'issues.txt').summary, count);
  const exported = await app.exportResource({ ...args, pages: '1', exportFormat: 'html' });
  assert.ok(exported.assetRecords.some(entry => entry.sourceRoute === path && entry.status === 'available'));
  assert.ok(!exported.mainFiles[0].data.toString().includes(path));
  const html = await app.exportResource({ ...args, resourceUri: reading.root + '/meta/slides/1/tables/1/table.html', exportFormat: 'html', includeEvidence: true });
  const evidenceFiles = new Map(html.evidenceFiles.map(entry => [entry.name, entry.data]));
  assert.equal(JSON.parse(evidenceFiles.get('tables/slides/1/tables/1/record.json')).formulaPreviews[0].resource, path);
  assert.deepEqual(html.assetFiles[0].data, png);

  const narrow = await service(t, Buffer.from(zipSync(parts)), { readMaxLineLength: 18 });
  const selected = await narrow.app.readResource({ ...narrow.args, page: 1 });
  const state = await narrow.app.resources.registry.load(selected.source.mount);
  const wrapped = state.resources['slides/1/tables/1/reading.txt'];
  const overlay = wrapped.alerts.find(alert => alert.params?.positionedFormulaOverlay);
  assert.deepEqual(overlay.lines, [{ start: 1, end: wrapped.lines.length }]);
});

test('embedded Office routes expose native reading and are bound to the verified containing file', async t => {
  const child = file();
  const parts = unzipSync(file());
  const page = 'ppt/slides/first.xml', relationships = 'ppt/slides/_rels/first.xml.rels';
  const ole = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="14" name="Embedded deck"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
    <p:xfrm>${bounds(100, 650, 800, 200)}</p:xfrm><a:graphic><a:graphicData uri="${P}/ole">
    <p:oleObj progId="PowerPoint.Show.12" r:id="object" showAsIcon="1"><p:embed/>${picture(15, 650)}</p:oleObj>
    </a:graphicData></a:graphic></p:graphicFrame>`;
  const duplicateOle = ole.replace('id="14"', 'id="16"').replace('y="650"', 'y="900"');
  parts[page] = strToU8(Buffer.from(parts[page]).toString().replace('</p:spTree>', ole + duplicateOle + '</p:spTree>'));
  parts[relationships] = strToU8(rels(['image', 'image', '../media/picture.png'], ['object', 'package', '../embeddings/object.bin']));
  parts['ppt/embeddings/object.bin'] = child;
  const { app, args, workspace } = await service(t, Buffer.from(zipSync(parts)));
  const parsed = await app.derive('parse', { ...args, page: 1 });
  assert.equal(Object.keys(parsed.artifacts).filter(name => /^embedded-documents-.*\.pptx$/.test(name)).length, 1);
  assert.equal((await app.derive('parse', { ...args, page: 1 })).metadata.derivedId, parsed.metadata.derivedId);
  const parent = await app.readResource({ ...args, page: 1, limit: 200 });
  const reading = parent.lines.map(line => line.text).join('\n');
  const route = 'embedded/Source%20image%2015.pptx';
  const stableUri = `docio://${parent.source.mount}/${route}`;
  const root = stableUri + '/versions/1';
  const uri = `${root}/reading.txt`;
  assert.ok(reading.includes(`[embedded PPTX ${root}; preview slides/1/figures/2]`), reading);
  assert.ok(reading.includes(`[embedded PPTX ${root}; preview slides/1/figures/3]`), reading);
  assert.ok(!reading.includes('[figure slides/1/figures/2]'), reading);
  assert.ok(reading.includes('[figure slides/1/figures/1]'), reading);
  assert.ok(parent.references.some(reference => reference.uri === root && reference.inline));
  const index = await app.readResource({ ...args, resourceUri: parent.root + '/slides/1/embedded/index.txt' });
  assert.match(index.lines[0].text, /PPTX.*preview slides\/1\/figures\/2/);
  const evidence = await app.readResource({ ...args, resourceUri: parent.root + '/meta/slides/1/report.json', limit: 200 });
  const [placement, duplicate] = JSON.parse(evidence.lines.map(line => line.text).join('\n')).embedded;
  assert.equal(placement.relationshipId, 'object');
  assert.equal(placement.relatedPart, 'ppt/embeddings/object.bin');
  assert.equal(placement.uri, root);
  assert.equal(placement.previewRoute, 'slides/1/figures/2/image.png');
  assert.equal(duplicate.uri, root);
  assert.equal(duplicate.previewRoute, 'slides/1/figures/3/image.png');
  assert.notEqual(placement.sourceObject, duplicate.sourceObject);
  assert.equal(placement.file, undefined);
  assert.equal((await app.resolveResource({ uri })).sourcePath, args.source.path);
  const selected = await app.exportResource({ ...args, pages: '1,2', exportFormat: 'text' });
  assert.ok(selected.mainFiles[0].data.toString().includes(`[embedded PPTX ${root}; preview slides/1/figures/2]`));

  const nested = await app.readResource({ ...args, resourceUri: uri, limit: 200 });
  assert.equal(nested.source.displayPath, args.source.path);
  assert.equal(nested.source.mount, `${parent.source.mount}/embedded/Source image 15.pptx`);
  assert.equal(nested.root, root);
  assert.equal(nested.resourceUri, uri);
  assert.match(nested.lines.map(line => line.text).join('\n'), /Second slide only/);
  const imageUri = nested.root + '/slides/1/figures/1/image.png';
  const image = await app.renderResource({ ...args, resourceUri: imageUri });
  assert.equal(image.width, 1);
  const imageExport = await app.exportResource({ ...args, resourceUri: imageUri, exportFormat: 'png' });
  assert.deepEqual(imageExport.mainFiles[0].data, image.image);
  const reopened = new DocumentService({}, { ...await sharedWorkers.dependencies(), workspace });
  try {
    assert.deepEqual((await reopened.readResource({ ...args, resourceUri: uri, limit: 200 })).lines, nested.lines);
  } finally {
    await reopened.close();
  }

  await assert.rejects(app.readResource({ ...args, resourceUri: uri, source: { ...args.source, identity: 'other-source' } }),
    { code: 'DOCUMENT_RESOURCE_ACCESS_DENIED' });
  await assert.rejects(app.readResource({ ...args, format: 'docx', resourceUri: 'docio://expired-embedded.docx/reading.txt' }),
    { code: 'DOCUMENT_RESOURCE_NOT_FOUND' });
  const replaced = { ...args.source, stat: async () => ({ kind: 'file', version: 'v2', size: child.byteLength }),
    open: async function* () { yield child; } };
  await assert.rejects(app.readResource({ ...args, resourceUri: stableUri, source: replaced }), { code: 'DOCUMENT_RESOURCE_SOURCE_CHANGED' });
  assert.deepEqual((await app.readResource({ ...args, resourceUri: uri, source: replaced, limit: 200 })).lines, nested.lines);
});

test('embedded filenames preserve a unique original and use payload hashes for duplicates across slides', async t => {
  const first = docx('<w:p><w:r><w:t>First embedded paragraph</w:t></w:r></w:p>'
    + '<w:p><w:r><w:t>Second embedded paragraph</w:t></w:r></w:p>');
  const second = docx('<w:p><w:r><w:t>Different embedded document</w:t></w:r></w:p>');
  const preserved = '客户 预算 #1.DOCX';
  const names = {
    unique: [first, preserved],
    firstDuplicate: [first, 'duplicate.docx'],
    secondDuplicate: [second, 'DUPLICATE.DOCX'],
  };
  const parts = unzipSync(file());
  function addObjects(slideName, ids) {
    const path = `ppt/slides/${slideName}.xml`;
    const objects = ids.map((id, index) => `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${18 + index}" name="Document icon"/>
      </p:nvGraphicFramePr><p:xfrm>${bounds(160, 950 + index * 250, 800, 200)}</p:xfrm><a:graphic><a:graphicData uri="${P}/ole">
      <p:oleObj r:id="${id}" progId="Package" showAsIcon="1"><p:embed/></p:oleObj></a:graphicData></a:graphic></p:graphicFrame>`).join('');
    parts[path] = strToU8(Buffer.from(parts[path]).toString().replace('</p:spTree>', objects + '</p:spTree>'));
    parts[`ppt/slides/_rels/${slideName}.xml.rels`] = strToU8(rels(['image', 'image', '../media/picture.png'],
      ...ids.map(id => [id, 'oleObject', `../embeddings/${id}.bin`])));
  }
  addObjects('first', ['unique', 'firstDuplicate']);
  addObjects('second', ['secondDuplicate']);
  for (const [id, [payload, name]] of Object.entries(names)) {
    parts[`ppt/embeddings/${id}.bin`] = namedOlePackage(payload, name);
  }
  const { app, args } = await service(t, Buffer.from(zipSync(parts)));
  const selected = await app.readResource({ ...args, page: 1, limit: 100 });
  const whole = await app.readResource({ ...args, limit: 200 });
  const originalRoute = 'embedded/客户%20预算%20%231.DOCX';
  const selectedText = selected.lines.map(line => line.text).join('\n');
  const wholeText = whole.lines.map(line => line.text).join('\n');
  assert.ok(selectedText.includes(`[embedded DOCX docio://${selected.source.mount}/${originalRoute}/versions/1]`), selectedText);
  assert.ok(wholeText.includes(`[embedded DOCX docio://${selected.source.mount}/${originalRoute}/versions/1]`), wholeText);
  assert.ok(selectedText.includes(`[embedded DOCX docio://${selected.source.mount}/embedded/duplicate.docx/versions/1]`), selectedText);
  assert.ok(wholeText.includes(`[embedded DOCX docio://${selected.source.mount}/embedded/duplicate.docx/versions/1]`), wholeText);
  assert.ok(wholeText.includes(`[embedded DOCX docio://${selected.source.mount}/embedded/DUPLICATE-2.DOCX/versions/1; name="DUPLICATE.DOCX"]`), wholeText);
  const uri = `${selected.root.replace(/\/versions\/\d+$/, '')}/${originalRoute}`;
  const canonical = await app.resolveResource({ uri });
  assert.equal(canonical.sourcePath, args.source.path);
  assert.equal(canonical.format, 'docx');
  const childArgs = { ...args, format: 'docx', resourceUri: uri };
  const child = await app.readResource({ ...childArgs, limit: 1 });
  assert.equal(child.lines[0].text, 'First embedded paragraph');
  assert.equal(child.root, uri + '/versions/1');
  assert.equal(child.resourceUri, uri + '/versions/1/reading.txt');
  const explicit = await app.readResource({ ...childArgs, resourceUri: uri + '/reading.txt', limit: 1 });
  assert.deepEqual(explicit, child);
  const next = await app.readResource({ ...childArgs, resourceUri: uri + '/reading.txt', offset: 2, limit: 1 });
  assert.equal(next.lines[0].text, 'Second embedded paragraph');
  assert.deepEqual(await app.readResource({ ...args, resourceUri: whole.root, limit: 1 }),
    await app.readResource({ ...args, resourceUri: whole.root + '/reading.txt', limit: 1 }));
});

test('multiple embedded workbooks on one slide group each preview and sheet inventory by sourceObject without absorbing standalone figures', async t => {
  const wb1 = fixtureWorkbook([
    { name: 'Revenue', rows: [{ cells: ['Q1', 100] }] },
    { name: 'Costs', rows: [{ cells: ['Q1', 40] }] },
  ]);
  const wb2 = fixtureWorkbook([
    { name: 'Headcount', rows: [{ cells: ['Eng', 12] }] },
  ]);
  const parts = unzipSync(file());
  const page = 'ppt/slides/first.xml', relationships = 'ppt/slides/_rels/first.xml.rels';
  const ole1 = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="20" name="Object 1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
    <p:xfrm>${bounds(100, 650, 800, 200)}</p:xfrm><a:graphic><a:graphicData uri="${P}/ole">
    <p:oleObj progId="Excel.Sheet.12" r:id="wb1"><p:embed/>${picture(21, 650).replace('descr="Source image 21"', '')}</p:oleObj>
    </a:graphicData></a:graphic></p:graphicFrame>`;
  const ole2 = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="22" name="Object 2"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
    <p:xfrm>${bounds(100, 900, 800, 200)}</p:xfrm><a:graphic><a:graphicData uri="${P}/ole">
    <p:oleObj progId="Excel.Sheet.12" r:id="wb2"><p:embed/>${picture(23, 900).replace('descr="Source image 23"', '')}</p:oleObj>
    </a:graphicData></a:graphic></p:graphicFrame>`;
  parts[page] = strToU8(Buffer.from(parts[page]).toString().replace('</p:spTree>', ole1 + ole2 + '</p:spTree>'));
  parts[relationships] = strToU8(rels(
    ['image', 'image', '../media/picture.png'],
    ['wb1', 'package', '../embeddings/wb1.xlsx'],
    ['wb2', 'package', '../embeddings/wb2.xlsx'],
  ));
  parts['ppt/embeddings/wb1.xlsx'] = wb1;
  parts['ppt/embeddings/wb2.xlsx'] = wb2;

  const { app, args } = await service(t, Buffer.from(zipSync(parts)));
  const parent = await app.readResource({ ...args, page: 1, limit: 200 });
  const text = parent.lines.map(line => line.text).join('\n');
  const uri1 = `docio://${parent.source.mount}/embedded/Revenue.xlsx/versions/1`;
  const uri2 = `docio://${parent.source.mount}/embedded/Headcount.xlsx/versions/1`;

  assert.ok(text.includes('[figure slides/1/figures/1]'), text);
  assert.ok(text.includes(`[embedded XLSX ${uri1}; sheets: "Revenue", "Costs"; preview slides/1/figures/2]`), text);
  assert.ok(text.includes(`[embedded XLSX ${uri2}; sheets: "Headcount"; preview slides/1/figures/3]`), text);
  assert.ok(!text.includes('[figure slides/1/figures/2]'), text);
  assert.ok(!text.includes('[figure slides/1/figures/3]'), text);

  const previewImg = await app.renderResource({ ...args, resourceUri: `${parent.root}/slides/1/figures/2/image.png` });
  assert.equal(previewImg.width, 1);

  const index = await app.readResource({ ...args, resourceUri: `${parent.root}/slides/1/embedded/index.txt` });
  const indexText = index.lines.map(line => line.text).join('\n');
  assert.match(indexText, /sheets: "Revenue", "Costs"; preview slides\/1\/figures\/2/u);
  assert.match(indexText, /sheets: "Headcount"; preview slides\/1\/figures\/3/u);
});

test('public PPTX single-slide reads skip corrupt unselected slides and publish only scoped evidence', async t => {
  const bytes = file(true), before = Buffer.from(bytes);
  const { app, args, calls } = await service(t, bytes);
  const selected = await app.readResource({ ...args, page: 2, limit: 200 });
  assert.deepEqual(calls, [2]);
  const contents = selected.lines.map(line => line.text).join('\n');
  assert.match(contents, /^\[Slide 2\]\nSecond slide only \[unknown symbol\]/);
  assert.match(contents, /\$x\+1\$<sup>2<\/sup>/);
  assert.doesNotMatch(contents, /First slide only/);
  const { resources, journal, failures } = await app.resources.registry.load(selected.source.mount);
  assert.equal(journal.sealed, false);
  assert.deepEqual(failures, {});
  assert.ok(Object.keys(resources).every(route => /^(meta\/)?slides\/2\//.test(route)));
  const report = resources['meta/slides/2/report.json'].raw;
  assert.ok(report.compatibility.unmapped.every(source => source.slide === 2));
  assert.ok(report.coverage);
  assert.equal(report.diagnostics.compatibilityAudit, undefined);
  assert.equal(report.diagnostics.coverage, undefined);
  const tableSource = resources['meta/slides/2/tables/1/record.json'].raw;
  assert.match(tableSource.data.table_cells.find(cell => cell.formulaSource).formulaSource, /^slide:2:texts:/);
  const image = await app.renderResource({ ...args, resourceUri: selected.root + '/slides/2/figures/1/image.png' });
  assert.equal(image.width, 1);
  assert.equal(image.height, 1);
  const replay = await app.readResource({ ...args, resourceUri: selected.resourceUri, limit: 200 });
  assert.deepEqual(replay.lines, selected.lines);
  await assert.rejects(app.readResource(args), { code: 'DOCUMENT_CORRUPT' });
  assert.equal((await app.readResource({ ...args, page: 2 })).source.version, selected.source.version);
  assert.deepEqual(bytes, before);
});

test('selected and full PPTX publication agree on slide-local routes, evidence and numbered paths in either order', async t => {
  const bytes = file();
  const early = await service(t, bytes), late = await service(t, bytes);
  const first = await early.app.readResource({ ...early.args, page: 2, limit: 200 });
  const wholeAfterPage = await early.app.readResource({ ...early.args, limit: 200 });
  const firstAgain = await early.app.readResource({ ...early.args, page: 2, limit: 200 });
  const wholeBeforePage = await late.app.readResource({ ...late.args, limit: 200 });
  const last = await late.app.readResource({ ...late.args, page: 2, limit: 200 });
  assert.deepEqual(early.calls, [2, undefined]);
  assert.deepEqual(late.calls, [undefined, 2]);
  assert.deepEqual(firstAgain, first);
  assert.deepEqual(last, first);
  assert.deepEqual(wholeBeforePage, wholeAfterPage);
  const earlyState = await early.app.resources.registry.load(first.source.mount), lateState = await late.app.resources.registry.load(last.source.mount);
  const scoped = state => Object.fromEntries(Object.entries(state.resources).filter(([route]) => route.startsWith('slides/2/')));
  assert.deepEqual(scoped(earlyState), scoped(lateState));
  assert.equal(earlyState.resources['slides/2/reading.txt'].sourceAccounting.issuesUri, `docio://${first.source.mount}/issues.txt`);
  assert.equal(earlyState.resources['slides/2/reading.txt'].sourceAccounting.coverageUri, `docio://${first.source.mount}/meta/slides/2/source-map.json`);
  const concurrent = await service(t, bytes);
  const [wholeParallel, selectedParallel] = await Promise.all([
    concurrent.app.readResource({ ...concurrent.args, limit: 200 }),
    concurrent.app.readResource({ ...concurrent.args, page: 2, limit: 200 }),
  ]);
  assert.deepEqual(wholeParallel, wholeBeforePage);
  assert.deepEqual(selectedParallel, first);
});

test('cold text and JSON PPTX exports materialize their selected slide without a whole-document read', async t => {
  const { app, args, calls } = await service(t, file(true));
  const selected = await app.exportResource({ ...args, exportFormat: 'text', pages: '2', include_assets: true });
  assert.deepEqual(calls, [2]);
  const textBody = selected.mainFiles[0].data.toString();
  assert.match(textBody, /^\[Slide 2\]/);
  assert.match(textBody, /\$x\+1\$<sup>2<\/sup>/);
  assert.doesNotMatch(textBody, /First slide only/);
  assert.ok(selected.assetRecords.some(record => record.sourceRoute === 'slides/2/figures/1/image.png' && record.status === 'available'));
  assert.equal(selected.assetFiles.length, 1);
  const structured = await app.exportResource({ ...args, exportFormat: 'json', pages: '2' });
  const raw = JSON.parse(structured.mainFiles[0].data);
  assert.deepEqual(raw.slides.map(slide => slide.slide), [2]);
  assert.ok(raw.slides[0].records.some(({ kind, item }) => kind === 'tables' && item.self_ref === 'slide:2:tables:1'));
  assert.ok(raw.slides[0].records.some(({ kind, item }) => kind === 'texts' && item.text === '$x+1$<sup>2</sup>'));
  assert.deepEqual(calls, [2]);
});

test('open slide exports use the source count and preserve full slide records', async t => {
  const cold = await service(t, file(false, undefined, true));
  const read = pages => cold.app.exportResource({ ...cold.args, exportFormat: 'json', pages, include_assets: true });
  const tail = await read('2-');
  assert.deepEqual(JSON.parse(tail.mainFiles[0].data).slides.map(slide => slide.slide), [2, 3]);
  assert.deepEqual((await read('2-3')).mainFiles, tail.mainFiles);
  const mixed = await read('3-,-1');
  assert.deepEqual(JSON.parse(mixed.mainFiles[0].data).slides.map(slide => slide.slide), [1, 3]);
  await assert.rejects(read('4-'), { code: 'DOCUMENT_PAGE_OUT_OF_RANGE' });
  await assert.rejects(read('all'), { code: 'INVALID_ARGS' });
});

test('all and sparse PPTX exports submit one child parse and preserve isolated single-slide evidence', async t => {
  const whole = await service(t, file());
  await whole.app.resources.bind(whole.args);
  let publications = 0;
  const registry = whole.app.resources.registry, locked = registry.locked.bind(registry);
  registry.locked = async (...args) => { publications++; return locked(...args); };
  const all = await whole.app.exportResource({ ...whole.args, exportFormat: 'json', pages: '1-', include_assets: true });
  assert.deepEqual(whole.calls, [undefined]);
  assert.equal(publications, 1);
  assert.deepEqual(JSON.parse(all.mainFiles[0].data).slides.map(slide => slide.slide), [1, 2]);
  assert.deepEqual(all.assetRecords.map(record => record.sourceRoute),
    ['slides/1/figures/1/image.png', 'slides/2/figures/1/image.png']);

  const sparse = await service(t, file(2, undefined, true));
  const worker = sparse.app.officeWorker, request = worker.request.bind(worker), childParses = [];
  worker.request = async (op, data, options) => {
    if (op === 'parse') childParses.push(data.slidePages ?? data.page);
    return request(op, data, options);
  };
  const selected = await sparse.app.exportResource({ ...sparse.args, exportFormat: 'json', pages: '3,1', include_assets: true });
  const records = JSON.parse(selected.mainFiles[0].data).slides;
  assert.deepEqual(records.map(slide => slide.slide), [1, 3]);
  assert.deepEqual(childParses, [[1, 3]]);
  assert.ok(selected.assetRecords.some(record => record.sourceRoute === 'slides/3/figures/1/image.png'));
  const warm = await sparse.app.exportResource({ ...sparse.args, exportFormat: 'json', pages: '1,3', include_assets: true });
  assert.deepEqual(warm.mainFiles, selected.mainFiles);
  assert.deepEqual(warm.assetFiles, selected.assetFiles);
  assert.deepEqual(childParses, [[1, 3]]);
  const open = await sparse.app.exportResource({ ...sparse.args, exportFormat: 'json', pages: '-1,3-', include_assets: true });
  assert.deepEqual(open.mainFiles, selected.mainFiles);
  const singleton = await sparse.app.exportResource({ ...sparse.args, exportFormat: 'json', pages: '3' });
  assert.deepEqual(JSON.parse(singleton.mainFiles[0].data).slides, [records[1]]);
  assert.deepEqual(childParses, [[1, 3], 3]);
});

test('published PPTX pictures resolve checked slices from one pack after a service restart', async t => {
  const jpeg = await Promise.all(['#ffffff', '#ff00ff'].map(background =>
    sharp({ create: { width: 2, height: 2, channels: 3, background } }).jpeg().toBuffer()));
  const { app, args, workspace } = await service(t, file(false, jpeg));
  const reading = await app.readResource(args);
  const registry = app.resources.registry;
  const state = await registry.load(reading.source.mount);
  const routes = [1, 2].map(page => `slides/${page}/figures/1/image.png`);
  const locations = routes.map(route => state.presentationPictures[state.resources[route].artifact]);
  assert.equal(locations[0].file, locations[1].file);
  const directory = await registry.directory(state.mount);
  assert.deepEqual((await readdir(directory)).filter(name => /\.(?:jpg|pptimg)$/.test(name)), [locations[0].file]);

  await app.close();
  const restarted = new DocumentService({}, { ...await sharedWorkers.dependencies(), workspace });
  t.after(() => restarted.close());
  const render = route => restarted.renderResource({ ...args, resourceUri: `${reading.root}/${route}`, imageOutput: 'attachment' });
  assert.deepEqual((await render(routes[1])).image, jpeg[1]);
  const filePath = join(directory, locations[0].file);
  const bytes = await readFile(filePath);
  bytes[locations[0].offset] ^= 1;
  await writeFile(filePath, bytes);
  await assert.rejects(render(routes[0]), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  assert.deepEqual((await render(routes[1])).image, jpeg[1]);
  await rm(filePath);
  await assert.rejects(render(routes[1]), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
});

for (const concurrent of [false, true]) test(`separately published PPTX slides reuse registered pictures (${concurrent ? 'concurrent' : 'sequential'})`, async t => {
  const jpeg = await Promise.all(['#ffffff', '#ff00ff'].map(background =>
    sharp({ create: { width: 2, height: 2, channels: 3, background } }).jpeg().toBuffer()));
  const parts = unzipSync(file(false, jpeg));
  const slidePath = 'ppt/slides/second.xml';
  const sharedPicture = picture(12, 700).replace('r:embed="image"', 'r:embed="shared"');
  parts[slidePath] = strToU8(Buffer.from(parts[slidePath]).toString().replace('</p:spTree>', `${sharedPicture}</p:spTree>`));
  parts['ppt/slides/_rels/second.xml.rels'] = strToU8(rels(['image', 'image', '../media/second.jpg'], ['shared', 'image', '../media/first.jpg']));
  const { app, args } = await service(t, Buffer.from(zipSync(parts)));
  const read = page => app.readResource({ ...args, page });
  const registry = app.resources.registry;
  const readState = async reading => registry.load((await reading).source.mount);
  const first = read(1), second = concurrent ? read(2) : undefined;
  const firstState = await readState(first);
  const shared = firstState.resources['slides/1/figures/1/image.png'].artifact;
  const state = await readState(second ?? read(2));
  assert.deepEqual(state.presentationPictures[shared], firstState.presentationPictures[shared]);
  assert.equal(state.resources['slides/2/figures/2/image.png'].artifact, shared);
  assert.equal(Object.keys(state.presentationPictures).length, jpeg.length);
  const directory = await registry.directory(state.mount);
  const packs = (await readdir(directory)).filter(name => name.endsWith('.pptimg'));
  const stored = await Promise.all(packs.map(name => readFile(join(directory, name))));
  assert.equal(stored.reduce((sum, bytes) => sum + bytes.length, 0), jpeg[0].length + jpeg[1].length);
});

for (const readMaxLineLength of [18, 26]) test(`narrow PPTX readings keep tables and pictures at ${readMaxLineLength} characters`, async t => {
  const { app, args } = await service(t, file(), { readMaxLineLength });
  const root = await app.readResource({ ...args, limit: 200 });
  const slide = await app.readResource({ ...args, page: 2, limit: 200 });
  const table = 'slides/2/tables/1/reading.txt', figure = 'slides/2/figures/1/image.png';
  for (const read of [root, slide]) {
    const { lines } = read;
    assert.ok(lines.every(line => line.text.length <= readMaxLineLength));
    assert.ok(lines.some(line => line.text === '[Slide 2]'));
    assert.ok(lines.some(line => line.text === '[table 1; 2x2]'));
    assert.ok(lines.some(line => line.text === '[figure 1]'));
    assert.ok(lines.map(line => line.text.replace(/^\[continued\] /u, '')).join('').includes('\\[Table carried literally]'));
    for (const token of ['<sub>', '</sub>', '&lt;', '&amp;', '&gt;']) {
      assert.ok(lines.some(line => line.text.includes(token)), `complete ${token} at width ${readMaxLineLength}`);
    }
    for (const name of [table, figure]) {
      const ref = read.references.find(item => item.uri === `${read.root}/${name}`);
      assert.equal(ref?.status, 'available');
      assert.equal(ref.inline, false);
    }
  }
  const png = await app.renderResource({ ...args, resourceUri: `${slide.root}/${figure}` });
  assert.deepEqual([png.width, png.height], [1, 1]);
  const exported = await app.exportResource({ ...args, exportFormat: 'text', pages: '2', include_assets: true, includeEvidence: true });
  assert.ok(exported.assetRecords.some(record => record.sourceRoute === figure && record.status === 'available'));
  const evidenceMap = new Map(exported.evidenceFiles.map(file => [file.name, file.data]));
  assert.ok(evidenceMap.has(`tables/${table}`));
  assert.match(evidenceMap.get(`tables/${table.replace('reading.txt', 'record.json')}`).toString(), /Merged heading/);
});

test('whole-deck table formula pointers resolve against published structure and map IDs', async t => {
  const { app, args } = await service(t, file());
  const read = await app.readResource(args);
  const json = async route => JSON.parse((await app.exportResource({ ...args, exportFormat: 'json', resourceUri: `${read.root}/${route}` })).mainFiles[0].data);
  const whole = await json('meta/ir.json');
  const map = await json('meta/source-map.json');
  const table = await json('meta/slides/2/tables/1/record.json');
  const rawTable = whole.tables.find(item => item.self_ref === table.self_ref);
  const formula = table.data.table_cells.find(cell => cell.formulaSource);
  assert.equal(rawTable.data.table_cells.find(cell => cell.formulaSource).formulaSource, formula.formulaSource);
  const source = whole.texts.find(item => item.self_ref === formula.formulaSource);
  assert.equal(source.text, '$x+1$');
  assert.ok(map.entries.some(block => block.blockId === table.self_ref && block.page === 2));
  const objectIds = new Set([...whole.texts, ...whole.tables, ...whole.pictures].map(item => item.self_ref));
  assert.ok(map.entries.filter(block => /:(texts|tables|pictures):/u.test(block.blockId)).every(block => objectIds.has(block.blockId)));
});

test('published presentation evidence keeps formatting and cursors across a restart and verifies data bytes', async t => {
  const { app, args, workspace } = await service(t, file());
  const root = await app.readResource({ ...args, limit: 3 });
  const slide = await app.readResource({ ...args, page: 2, limit: 3 });
  const registry = app.resources.registry;
  const state = await registry.load(root.source.mount);
  const directory = await registry.directory(state.mount);
  const inlineEvidence = ['meta/slides/2/figures/1/record.json', 'meta/slides/2/tables/1/record.json', 'meta/slides/2/report.json'];
  const routes = ['meta/ir.json', 'meta/source-map.json', 'meta/slides/2/ir.json', 'meta/slides/2/source-map.json', ...inlineEvidence];
  const windows = await Promise.all(routes.map(route => app.readResource({ ...args, resourceUri: `${root.root}/${route}`, limit: 5 })));
  for (const base of ['', 'slides/2/']) {
    const data = state.resources['meta/' + base + 'ir.json'];
    const reading = state.resources[base + 'reading.txt'];
    assert.deepEqual(data.lines, []);
    assert.equal(reading.raw, undefined);
    assert.equal(reading.presentationEvidence.artifact, data.presentationEvidence.artifact);
  }
  for (const route of inlineEvidence) {
    assert.equal(state.resources[route].jsonText, true);
    assert.deepEqual(state.resources[route].lines, []);
    assert.ok(state.resources[route].raw);
  }
  await app.close();
  const restarted = new DocumentService({}, { ...await sharedWorkers.dependencies(), workspace });
  t.after(() => restarted.close());
  for (const body of [root, slide]) {
    assert.deepEqual(await restarted.readResource({ ...args, resourceUri: body.resourceUri, limit: 3 }), body);
  }
  for (const [index, route] of routes.entries()) {
    const first = windows[index];
    const selected = { ...args, resourceUri: `${root.root}/${route}` };
    const next = await restarted.readResource({ ...selected, offset: 6, limit: 5 });
    const json = (await restarted.exportResource({ ...selected, exportFormat: 'json' })).mainFiles[0].data;
    const text = (await restarted.exportResource({ ...selected, exportFormat: 'text' })).mainFiles[0].data;
    const lines = json.toString('utf8').slice(0, -1).split('\n');
    assert.deepEqual(json, text);
    assert.equal(first.totalLines, lines.length);
    assert.equal(next.totalLines, lines.length);
    assert.deepEqual([...first.lines, ...next.lines].map(line => line.text), lines.slice(0, 10));
  }
  const capped = await restarted.resources.materializeEbookText(state, state.resources['meta/ir.json'], false,
    { offset: 2, limit: 20, maxBytes: 1 });
  assert.deepEqual(capped.lines, [windows[0].lines[1].text]);
  assert.deepEqual(capped.lineWindow, { start: 2, total: windows[0].totalLines });
  const body = { ...args, resourceUri: root.resourceUri, include_assets: false };
  const formats = ['text', 'markdown', 'html'];
  const outputs = [];
  for (const exportFormat of formats) outputs.push((await restarted.exportResource({ ...body, exportFormat })).mainFiles[0].data);
  const dataPath = join(directory, state.resources['meta/ir.json'].presentationEvidence.artifact);
  await writeFile(dataPath, '{}');
  const data = { ...args, resourceUri: root.root + '/meta/ir.json' };
  await assert.rejects(restarted.readResource(data), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  await assert.rejects(restarted.exportResource({ ...data, exportFormat: 'json' }), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  await assert.rejects(restarted.exportResource({ ...body, exportFormat: 'json' }), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
  for (const [index, exportFormat] of formats.entries()) {
    assert.deepEqual((await restarted.exportResource({ ...body, exportFormat })).mainFiles[0].data, outputs[index]);
  }
  assert.deepEqual(await restarted.readResource({ ...args, resourceUri: root.resourceUri, limit: 3 }), root);
});

test('oversized presentation evidence uses bounded payload files and keeps its complete window', async t => {
  const { app, args } = await service(t, file(), { maxArtifactBytes: 2048 });
  const { state } = await app.resources.bind(args, true);
  const registry = app.resources.registry;
  const raw = { texts: Array.from({ length: 30 }, (_, index) => ({ text: `${index}: ${'长'.repeat(45)}` })) };
  const view = { type: 'text', lines: ['[Slide 1]'], raw, references: [], alerts: [] };
  const published = await registry.locked(state.mount, async current => {
    await publishPresentationEvidence(registry, current, view, undefined);
    return current;
  });
  assert.match(published.resources['meta/ir.json'].presentationEvidence.artifact, /\.payload$/u);
  const json = JSON.stringify(raw, null, 2).split('\n');
  const selected = { ...args, resourceUri: registry.uri(published.mount, 'meta/ir.json') };
  const offset = json.length - 3;
  const read = await app.readResource({ ...selected, offset, limit: 4 });
  assert.equal(read.totalLines, json.length);
  assert.deepEqual(read.lines.map(line => line.text), json.slice(offset - 1));
  await assert.rejects(app.exportResource({ ...selected, exportFormat: 'json' }), { code: 'DOCUMENT_TOO_LARGE' });
});

test('packed presentation evidence remains readable after restarting with a smaller artifact budget', async t => {
  const maxArtifactBytes = 128 * 1024;
  const { app, args, workspace } = await service(t, file(), { maxArtifactBytes: 2 * 1024 * 1024 });
  const { state } = await app.resources.bind(args, true);
  const registry = app.resources.registry;
  const strings = Array.from({ length: 1600 }, (_, index) => '界🌙' + Array.from({ length: 4 }, (_, n) =>
    createHash('sha256').update(`${index}/${n}`).digest('hex')).join(''));
  const view = {
    type: 'text', lines: strings.map((_, index) => `Paragraph ${index + 1}`), references: [], alerts: [],
    raw: { texts: strings.map(text => ({ text })) },
    blocks: strings.map((label, index) => ({ blockId: `slide:1:texts:${index + 1}`, locations: [{ page: 1 }],
      startLine: index + 1, endLine: index + 1, label })),
  };
  const published = await registry.locked(state.mount, async current => {
    for (const slide of [undefined, 1]) {
      const body = structuredClone(view);
      await publishPresentationEvidence(registry, current, body, slide);
      registry.publish(current, slide ? 'slides/1/reading.txt' : 'reading.txt', body);
    }
    current.journal.lines = view.lines;
    return current;
  });
  const directory = await registry.directory(state.mount);
  const evidenceRoutes = ['meta/ir.json', 'meta/source-map.json', 'meta/slides/1/ir.json', 'meta/slides/1/source-map.json'];
  for (const route of evidenceRoutes) {
    const chunks = published.resources[route].presentationEvidence.chunks;
    assert.ok(chunks.length > 2);
    assert.equal(new Set(chunks.map(chunk => chunk.file)).size, 1);
    assert.ok((await readFile(join(directory, chunks[0].file))).length > maxArtifactBytes);
  }
  const selected = route => ({ ...args, resourceUri: registry.uri(published.mount, route), offset: 500, limit: 10 });
  const routes = [...evidenceRoutes, 'reading.txt', 'slides/1/reading.txt'];
  const first = [];
  for (const route of routes) first.push(await app.readResource(selected(route)));
  await app.close();
  const restarted = new DocumentService({ maxArtifactBytes }, { workspace });
  t.after(() => restarted.close());
  for (const [index, route] of routes.entries()) {
    assert.deepEqual(await restarted.readResource({ ...selected(route) }), first[index]);
  }
  for (const route of evidenceRoutes) {
    await assert.rejects(restarted.exportResource({ ...selected(route), exportFormat: 'json' }), { code: 'DOCUMENT_TOO_LARGE' });
  }
  const chunk = published.resources['meta/ir.json'].presentationEvidence.chunks[1];
  const path = join(directory, chunk.file), bytes = await readFile(path);
  bytes[chunk.offset] ^= 1;
  await writeFile(path, bytes);
  await assert.rejects(restarted.readResource(selected('meta/ir.json')), { code: 'DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH' });
});

test('unavailable figure references retain their own reasons and lines on each slide', async t => {
  const { app, args } = await service(t, file(false, undefined, false, true));
  const read = await app.readResource({ ...args, limit: 200 });
  const images = read.references.filter(item => item.kind === 'image');
  assert.deepEqual(images.map(({ label, reason }) => [label, reason]), [
    ['Figure 1', 'embedded-image-external'], ['Figure 1', 'embedded-image-unavailable'],
  ]);
  assert.deepEqual(images.map(reference => read.units.spans.find(span => reference.lines[0].start >= span.startLine
    && reference.lines[0].end <= span.endLine)?.unit), [1, 2]);
  const bundle = await app.exportResource({ ...args, exportFormat: 'text', include_assets: true });
  assert.deepEqual(bundle.assetRecords.map(item => item.reason), ['embedded-image-external', 'embedded-image-unavailable']);
});

for (const tablePreview of [false, true]) test(`whole-presentation ${tablePreview ? 'formula preview' : 'picture'} budget and selected-page pixels retain their own frozen evidence`, async t => {
  async function image(seed) {
    const width = 250, height = 160, channels = 3, pixels = Buffer.alloc(width * height * channels);
    let value = seed;
    for (let i = 0; i < pixels.length; i++) {
      value ^= value << 13;
      value ^= value >>> 17;
      value ^= value << 5;
      pixels[i] = value & 255;
    }
    return sharp(pixels, { raw: { width, height, channels } }).jpeg().toBuffer();
  }
  const jpeg = await Promise.all([image(522), image(963)]);
  let bytes = file(false, jpeg);
  if (tablePreview) {
    const parts = unzipSync(bytes), page = 'ppt/slides/second.xml';
    parts[page] = strToU8(Buffer.from(parts[page]).toString().replace(picture(9, 400), equation(9, 'decoded', 325)));
    parts['ppt/slides/_rels/second.xml.rels'] = strToU8(rels(['image', 'image', '../media/second.jpg'], ['decoded', 'oleObject', '../embeddings/decoded.bin']));
    parts['ppt/embeddings/decoded.bin'] = mtef('y');
    bytes = Buffer.from(zipSync(parts));
  }
  const first = await service(t, bytes, { maxArtifactBytes: 45 * 1024 });
  const second = await service(t, bytes, { maxArtifactBytes: 45 * 1024 });
  const whole = await first.app.readResource({ ...first.args, limit: 200 });
  assert.ok(whole.references.some(item => item.kind === 'image' && item.status === 'unavailable' && item.reason === 'embedded-image-total-byte-budget'));
  const group = await first.app.exportResource({ ...first.args, exportFormat: 'text', pages: '1-', include_assets: true, includeEvidence: true });
  assert.equal(group.coverage.assets, 'partial');
  assert.ok(!group.assetRecords.some(record => record.sourceRoute === 'slides/2/figures/1/image.png' && record.status === 'available'));
  if (tablePreview) {
    const evidence = new Map(group.evidenceFiles.map(file => [file.name, file.data]));
    const preview = JSON.parse(evidence.get('tables/slides/2/tables/1/record.json')).formulaPreviews[0];
    assert.equal(preview.resource, 'meta/slides/2/figures/1/record.json');
    assert.equal(JSON.parse(evidence.get(`tables/${preview.resource.slice('meta/'.length)}`)).limitation, 'embedded-image-total-byte-budget');
  }
  const selectedExport = await first.app.exportResource({ ...first.args, exportFormat: 'text', pages: '2', include_assets: true });
  assert.deepEqual(selectedExport.assetFiles[0]?.data, jpeg[1]);
  const page = await first.app.readResource({ ...first.args, page: 2, limit: 200 });
  const early = await second.app.readResource({ ...second.args, page: 2, limit: 200 });
  const wholeAfterPage = await second.app.readResource({ ...second.args, limit: 200 });
  assert.deepEqual(wholeAfterPage, whole);
  const groupAfterPage = await first.app.exportResource({ ...first.args, exportFormat: 'text', pages: '1-', include_assets: true, includeEvidence: true });
  assert.deepEqual(groupAfterPage.mainFiles, group.mainFiles);
  assert.deepEqual(groupAfterPage.assetFiles, group.assetFiles);
  assert.deepEqual(early, page);
  const state = await first.app.resources.registry.load(page.source.mount);
  const base = 'slides/2/figures/1';
  assert.equal(state.resources[`meta/${base}/record.json`].raw.evidence, 'embedded-asset');
  if (tablePreview) {
    const table = await first.app.exportResource({ ...first.args, exportFormat: 'json', include_assets: true,
      resourceUri: `${page.root}/meta/slides/2/tables/1/record.json` });
    const preview = JSON.parse(table.mainFiles[0].data).formulaPreviews[0];
    assert.equal(preview.resource, `${base}/image.png`);
    assert.deepEqual(table.assetFiles[0]?.data, jpeg[1]);
  }
  const resourceUri = `${page.root}/${base}/image.png`;
  const read = await first.app.renderResource({ ...first.args, resourceUri, imageOutput: 'attachment' });
  assert.equal(read.resourceUri, resourceUri);
  assert.deepEqual([read.width, read.height, read.mimeType], [250, 160, 'image/jpeg']);
  assert.deepEqual(read.image, jpeg[1]);
  const standard = await service(t, bytes);
  const standardPage = await standard.app.readResource({ ...standard.args, page: 2 });
  const explicit = await standard.app.exportResource({ ...standard.args, resourceUri: `${standardPage.root}/${base}/image.png`, exportFormat: 'png' });
  const png = explicit.mainFiles.find(file => file.name === 'image.png').data;
  assert.equal((await sharp(png).metadata()).format, 'png');
  assert.deepEqual(await sharp(png).raw().toBuffer(), await sharp(jpeg[1]).raw().toBuffer());
});

test('PPTX filters single default whole-deck section while keeping meaningful sections', async t => {
  const P14 = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
  const buildDeck = (sectionName) => Buffer.from(zipSync({
    '[Content_Types].xml': strToU8(`<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
</Types>`),
    '_rels/.rels': strToU8(`<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`),
    'ppt/_rels/presentation.xml.rels': strToU8(`<Relationships xmlns="${PKG}">
      <Relationship Id="rId1" Type="${R}/slide" Target="slides/slide1.xml"/>
      <Relationship Id="rId2" Type="${R}/slide" Target="slides/slide2.xml"/>
    </Relationships>`),
    'ppt/presentation.xml': strToU8(`<p:presentation xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}">
      <p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/></p:sldIdLst>
      <p:sldSz cx="9144000" cy="6858000"/>
      <p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}">
        <p14:sectionLst xmlns:p14="${P14}">
          <p14:section name="${sectionName}" id="{S1}"><p14:sldIdLst><p14:sldId id="256"/><p14:sldId id="257"/></p14:sldIdLst></p14:section>
        </p14:sectionLst>
      </p:ext></p:extLst>
    </p:presentation>`),
    'ppt/slides/slide1.xml': strToU8(`<p:sld xmlns:a="${A}" xmlns:p="${P}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>One</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`),
    'ppt/slides/slide2.xml': strToU8(`<p:sld xmlns:a="${A}" xmlns:p="${P}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>Two</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`),
  }));

  const workspace = await workspaceTemporary('dsh-pptx-sec-');
  const svc = new DocumentService({ resourceNamespace: 'pptx-sec' }, { workspace });
  t.after(async () => {
    await svc.close();
    await rm(workspace, { recursive: true, force: true });
  });

  const defaultSrc = memorySource('default-sec.pptx', buildDeck('默认节'));
  const r1 = await svc.readResource({ source: defaultSrc, format: 'pptx', limit: 50 });
  const out1 = await planOutline(await svc.readNavigation({ source: defaultSrc, format: 'pptx', resourceUri: r1.resourceUri }), { offset: 1, limit: 50, maxBytes: 16384 });
  assert.doesNotMatch(out1.lines.map(l => l.text).join('\n'), /默认节/);

  const namedSrc = memorySource('named-sec.pptx', buildDeck('Core Topics'));
  const r2 = await svc.readResource({ source: namedSrc, format: 'pptx', limit: 50 });
  const out2 = await planOutline(await svc.readNavigation({ source: namedSrc, format: 'pptx', resourceUri: r2.resourceUri }), { offset: 1, limit: 50, maxBytes: 16384 });
  assert.match(out2.lines.map(l => l.text).join('\n'), /Section: Core Topics \(slides 1-2\)/);
});

test('the host preserves table overlay cautions across cached and rescaled slide-frame crops', async t => {
  const parts = unzipSync(file());
  parts['ppt/main.xml'] = strToU8(new TextDecoder().decode(parts['ppt/main.xml'])
    .replace('cx="9144000" cy="6858000"', 'cx="800" cy="600"'));
  parts['ppt/slides/first.xml'] = strToU8(slide(table(3, 200) + table(4, 210)));
  const renders = [];
  const h = await hostHarness(t, { provider: {
    generation: 'table-crop',
    async renderImages(request, signal) {
      await request.source.read(signal, 10_000_000);
      renders.push(request.dpi);
      const width = request.dpi, height = request.dpi * 3 / 4;
      const png = await sharp({ create: { width, height, channels: 3, background: '#345' } }).png().toBuffer();
      return { pageCount: 2, dpi: request.dpi, missingFonts: [],
        images: [{ page: 1, width, height, png }] };
    },
  } });
  await writeFile(join(h.directory, 'overlap.pptx'), zipSync(parts));
  const owner = await h.call('read', { file_path: 'overlap.pptx', pages: '1' });
  assert.equal(owner.isError, false, JSON.stringify(owner.error));
  const file_path = 'docio://overlap.pptx/versions/1/slides/1/tables/1';
  for (const dpi of [96, 96, 144]) {
    const crop = await h.call('read_image', { file_path, dpi });
    assert.equal(crop.isError, false, JSON.stringify(crop.error));
    assert.match(crop.content[0].text, /page crop/);
    assert.match(crop.content[0].text, /overlapping layers/);
    assert.equal(crop.value.notes.find(note => note.code === 'SLIDE_REGION')?.params.overlay, true);
    assert.equal(crop.value.images[0].image.width, dpi * 3 / 8);
  }
  assert.deepEqual(renders, [96, 144]);
  assert.match((await h.call('read', { file_path })).content[0].text, /read_image\(pages="1"\)/);
});

test('table notation follows visible records across the slide and its table routes', async t => {
  const parts = unzipSync(file());
  parts['ppt/slides/first.xml'] = strToU8(slide(table(3, 200) + table(4, 210)));
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'records.pptx'), zipSync(parts));
  const start = await h.call('read', { file_path: 'records.pptx', pages: '1', lines: '1-2' });
  assert.equal(start.isError, false, JSON.stringify(start.error));
  assert.match(start.content[0].text, /\[table /);
  assert.doesNotMatch(start.content[0].text, /rNcM/);
  const base = 'docio://records.pptx/versions/1/slides/1';
  const record = await h.call('read', { file_path: base + '/tables/2', lines: '1' });
  assert.equal(record.isError, false, JSON.stringify(record.error));
  assert.match(record.content[0].text, /\(Note: rNcM="text".*merged/);
  assert.match(record.content[0].text, /1: r1c1:r1c2="Merged heading"/);
  const again = await h.call('read', { file_path: base, lines: '3-4,6-7' });
  assert.equal(again.isError, false, JSON.stringify(again.error));
  assert.match(again.content[0].text, /overlapping tables/);
  assert.match(again.content[0].text, /3: r1c1:r1c2="Merged heading"/);
  assert.doesNotMatch(again.content[0].text, /rNcM/);
});

});
