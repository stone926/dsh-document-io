import test, { suite } from 'node:test';
import assert from 'node:assert/strict';
import { join } from 'node:path';
import { PDFDocument, PDFName, PDFString } from '@cantoo/pdf-lib';
import sharp from 'sharp';
import { DocumentService } from '../dist/document-service.js';
import { planSearch } from '../dist/presentation/search.js';
import { openPdfiumDocument } from '../dist/pdf/pdfium-engine.js';
import { pdfHorizontalArrowShafts, pdfVectorDiagramClusters } from '../dist/pdf/pdf-native-vector-diagrams.js';
import { sharedWorkers, suiteConcurrency } from './helpers/worker-pool.js';
import { cidSymbolFontWithUnicodeGlyph, pdfCidPuaBytes, pdfDocumentBytes, pdfRenderCalibration } from './pdf-native-fixture.js';
import { removeTemporaryWorkspace } from './workspace-temporary.js';

async function setup(t, bytes, config = {}, workspaceSuffix = '') {
  const root = await sharedWorkers.workspace('pdf');
  const workspace = join(root, workspaceSuffix);
  const pooled = await sharedWorkers.dependencies(config);
  const service = new DocumentService(config, { ...pooled, workspace });
  const source = {
    identity: 'pdfium-public-reading', path: 'fixture.pdf', version: 'v1', scope: 'scope', world: 'world',
    stat: async () => ({ kind: 'file', version: 'v1', size: bytes.length }),
    open: async function* () { yield bytes; },
  };
  t.after(async () => { await service.close(); await removeTemporaryWorkspace(root); });
  return { service, args: { source, format: 'pdf', workspace, includeEvidence: true } };
}

function artifact(bundle, name) {
  const all = [...(bundle.mainFiles ?? []), ...(bundle.evidenceFiles ?? []), ...(bundle.assetFiles ?? [])];
  let file = all.find(item => item.name === name);
  if (!file && ['data.json', 'reading.txt', 'document.md', 'document.html'].includes(name)) {
    file = (bundle.mainFiles ?? []).find(item => item.name === bundle.main);
  }
  assert.ok(file, name);
  return Buffer.from(file.data).toString('utf8');
}

function placedText(...commands) {
  return [{ commands: ['BT /F1 16 Tf 50 740 Td', ...commands, 'ET'].join('\n') }];
}

function actualText(value) {
  return `<< /ActualText <FEFF${Buffer.from(value, 'utf16le').swap16().toString('hex')}> >>`;
}

async function readJson(service, args, resourceUri) {
  const result = await service.readResource({ ...args, resourceUri, limit: 500 });
  return JSON.parse(result.lines.map(line => line.text).join('\n'));
}

suite('PDFium public reading', { concurrency: suiteConcurrency(4) }, () => {

test('PDFium locates vector diagrams through nested Form transforms and keeps clipped paths and outlined text out', async t => {
  const page = (...commands) => [{ commands: commands.join('\n') }];
  const drawing = 'q 0.5 0 0 0.5 160 250 cm /Fm Do Q';
  const denseOutline = (x, y) => Array.from({ length: 40 }, (_, i) =>
    `${x + i % 7 * 2} ${y + i % 5 * 2} ${i ? 'l' : 'm'}`).join(' ') + ' f';
  const outlineRow = Array.from({ length: 16 }, (_, i) => denseOutline(120 + (i % 4) * 13, 400 + Math.floor(i / 4) * 11));
  const zigzag = Array.from({ length: 22 }, (_, i) =>
    `${20 + i * 3} ${20 + i % 2 * 45} ${i ? 'l' : 'm'}`).join(' ') + ' S';
  const heading = 'BT /F1 12 Tf 50 740 Td (Illustration) Tj ET';
  const bytes = pdfDocumentBytes([page(heading, drawing), page(heading, `q 0 0 10 10 re W n ${drawing} Q`, ...outlineRow), page(drawing)], {
    form: {
      box: [0, 0, 400, 400], matrix: [1.5, 0, 0, 1.5, 31, 10], commands: '/Fm Do',
      child: { box: [0, 0, 120, 120], matrix: [0, 1, -1, 0, 130, 0], commands: zigzag },
    },
  });
  const { service, args } = await setup(t, bytes);
  const reading = await service.readResource({ ...args, page: 1 });
  assert.equal(reading.lines[1].text, '[1 vector region]');
  assert.ok(reading.alerts.some(alert => alert.code === 'PDF_VISUAL_GRAPHICS_PRESENT' && alert.count === 1));
  const plain = await service.exportResource({ ...args, exportFormat: 'text', pages: '1' });
  assert.match(artifact(plain, 'reading.txt'), /1 vector region\] page image omitted/u);
  const portable = await service.exportResource({ ...args, exportFormat: 'markdown', pages: '1', include_assets: true });
  assert.ok(artifact(portable, 'document.md').includes('[1 vector region] See assets/page-0001.png'));
  assert.ok(reading.references.some(ref => ref.kind === 'image' && ref.uri.endsWith('/pages/1/image.png')));
  const data = await readJson(service, args, `${reading.root}/meta/pages/1/ir.json`);
  assert.ok(data.pages[0].diagnostics.alerts.every(item => !/[.。]$/u.test(item.message)));
  assert.deepEqual(data.pages[0].vectorDiagramClusters, [[224.25, 474.75, 258, 522]]);
  const control = await service.readResource({ ...args, page: 2 });
  assert.deepEqual(control.lines.map(line => line.text), ['[page 2]', 'Illustration']);
  assert.ok(control.alerts.every(alert => alert.code !== 'PDF_VISUAL_GRAPHICS_PRESENT'));
  const visualOnly = await service.readResource({ ...args, page: 3 });
  assert.deepEqual(visualOnly.lines.map(line => line.text),
    ['[page 3]', '[1 vector region]', '[visual-only page]']);
});

test('PDFium recognizes filled, stroked and equilibrium arrow shafts while retaining real text decoration', async t => {
  const text = (x, y, value) => `BT /F1 10 Tf ${x} ${y} Td (${value}) Tj ET`;
  const bytes = pdfDocumentBytes([[{ commands: [
    text(80, 700, 'Reduce'), '80 698.5 m 114 698.5 l 114 699.5 l 80 699.5 l f',
    '121 699 m 113 696.5 l 115 697 115 701 113 701.5 c 121 699 l f',
    text(80, 640, 'Other'), '1 w 80 638 m 103 638 l S', '99 635 m 103 638 l 99 641 l S',
    '80 634 m 103 634 l S',
    text(80, 580, 'Title'), '80 578 m 99 578 l S',
    text(80, 540, 'Choose value:'), '150 539 m 173 539 l S',
    text(80, 500, 'CO2Et'), '112 499 m 135 499 l S',
  ].join('\n') }]]);
  const doc = await openPdfiumDocument(bytes);
  t.after(() => doc.close());
  const native = doc.readPage(1);
  const arrows = pdfHorizontalArrowShafts(native);
  assert.equal(arrows.incomplete, false);
  assert.deepEqual([...arrows.shafts].map(box => [box[0], (box[1] + box[3]) / 2]), [[80, 93], [80, 154], [80, 158]]);
  assert.equal(native.filledRules.length, 1);
  const { service, args } = await setup(t, bytes);
  const reading = await service.readResource({ ...args, page: 1 });
  assert.deepEqual(reading.lines.map(line => line.text),
    ['[page 1]', 'Reduce', 'Other', '<u>Title</u>', 'Choose value: [blank]', 'CO2Et']);
});

test('PDF vector clustering bounds dense overlap and reports an exhausted spatial budget', () => {
  const primitive = { bbox: [20, 20, 100, 100], segments: 2, obliqueSegments: 2 };
  const analyze = vectorPrimitives => pdfVectorDiagramClusters({ vectorPrimitives }, new Set(), undefined, []);
  assert.deepEqual(analyze(Array.from({ length: 2_000 }, () => primitive)),
    { regions: [[20, 20, 100, 100]], incomplete: false });
  assert.deepEqual(analyze([{ ...primitive, bbox: [20, 20, 100, 2_000_000] }]),
    { regions: [], incomplete: true });
});

test('PDFium recognizes separate detailed contours without treating rectangular table frames as diagrams', async t => {
  const text = 'BT /F1 12 Tf 50 740 Td (Geometry control) Tj ET';
  const outline = '0 0 m 0 30 l 3 34 l 10 34 l 10 30 l 19 30 l 19 34 l 26 34 l 29 30 l 29 0 l 25 -3 l 24 -3 l 23 -3 l 22 -3 l 21 -3 l 20 -3 l 19 -3 l 18 -3 l 5 -3 l h S';
  const at = (shape, x) => `q 1 0 0 1 ${x} 600 cm ${shape} Q`;
  const page = shape => [{ commands: [text, at(shape, 100), at(shape, 140)].join('\n') }];
  const { service, args } = await setup(t, pdfDocumentBytes([page(outline), page('0 0 29 34 re S 0 16 m 29 16 l S')]));
  const imageReading = await service.readResource({ ...args, page: 1 });
  assert.ok(imageReading.alerts.some(alert => alert.code === 'PDF_VISUAL_GRAPHICS_PRESENT' && alert.count === 1));
  const tableReading = await service.readResource({ ...args, page: 2 });
  assert.deepEqual(tableReading.lines.map(line => line.text), ['[page 2]', 'Geometry control']);
  assert.ok(tableReading.alerts.every(alert => alert.code !== 'PDF_VISUAL_GRAPHICS_PRESENT'));
});

test('PDFium maps filled rules, blank cells, and wrapped text into the same physical table row', async t => {
  const text = (x, y, value) => `BT /F1 10 Tf ${x} ${y} Td (${value}) Tj ET`;
  const heading = text(50, 750, 'Course list');
  const columns = [50, 110, 270, 370, 550];
  const rows = [720, 690, 650, 620, 590];
  const horizontal = rows.map(y => `50 ${y} 500 0.5 re f`);
  const vertical = columns.map(x => `${x} 590 0.5 130.5 re f`);
  const cellClip = 'q 270.5 620.5 99.5 29.5 re W n';
  const cellOverflow = text(267, 633, 'Wide');
  const cells = [text(60, 706, 'No.'), text(125, 706, 'Course'), text(290, 706, 'Teacher'),
    text(390, 706, 'Code'), text(60, 670, '1'), text(125, 679, 'Long | course'),
    text(125, 665, 'continued'), text(390, 670, 'A1'), text(60, 633, '2'),
    text(125, 633, 'Geometry'), `${cellClip}\n${cellOverflow}\nQ`, text(390, 633, 'B1'),
    text(60, 603, '3'), text(125, 603, 'History'), text(290, 603, 'T. Lee')];
  const page = (...commands) => [{ commands: commands.join('\n') }];
  const partial = vertical.map((rule, index) => index === 2 ? '270 690 0.5 30.5 re f' : rule);
  const unclipped = cells.map(command => command.includes(cellClip) ? cellOverflow : command);
  const bytes = pdfDocumentBytes([page(heading, ...cells, ...horizontal, ...vertical),
    page(heading, ...cells, ...horizontal, ...partial), page(heading, ...cells), page(heading, ...unclipped, ...horizontal, ...vertical)],
    { unicode: { '31': '1', '32': '2', '33': '3' } });
  const { service, args } = await setup(t, bytes);
  const reading = await service.readResource({ ...args, page: 1 });
  assert.deepEqual(reading.lines.map(line => line.text), ['[page 1]', 'Course list', '| No. | Course | Teacher | Code |',
    '| 1 | Long \\| course<br>continued |  | A1 |', '| 2 | Geometry | Wide | B1 |', '| 3 | History | T. Lee |  |']);

  const map = await readJson(service, args, `${reading.root}/meta/pages/1/source-map.json`);
  const data = await readJson(service, args, `${reading.root}/meta/pages/1/ir.json`);
  const source = data.pages[0].text.split(/\r\n?|\n/);
  const wrapped = map.entries[3];
  assert.equal(wrapped.bboxScope, 'source-table-row');
  assert.equal(wrapped.cells.length, 4);
  assert.deepEqual(wrapped.cells[2], []);
  assert.deepEqual(wrapped.cells[1].map(([line, start, end]) => source[line - 1].slice(start, end)), ['Long | course', 'continued']);
  assert.ok(data.pages[0].declarations.length);
  const merged = await service.readResource({ ...args, page: 2 });
  assert.deepEqual(merged.lines.map(line => line.text), ['[page 2]', 'Course list', '| No. | Course | Teacher | Code |',
    '| 1 | [colspan=2] Long \\| course<br>continued | A1 |', '| 2 | [colspan=2] Geometry Wide | B1 |',
    '| 3 | [colspan=2] History T. Lee |  |']);
  const mergedMap = await readJson(service, args, `${merged.root}/meta/pages/2/source-map.json`);
  assert.deepEqual(mergedMap.entries[3].cellSpans, [[1, 1], [1, 2], null, [1, 1]]);
  for (const physicalPage of [3, 4]) {
    const fallback = await service.readResource({ ...args, page: physicalPage });
    assert.ok(fallback.lines.some(line => line.text.includes('Long | course')));
    assert.ok(fallback.lines.every(line => !line.text.startsWith('| ')));
  }
});

test('ruled table cell spans retain UTF-16 source offsets when mapped or unresolved characters change length', async t => {
  const horizontal = [720, 690, 660, 630].map(y => `50 ${y} 200 0.5 re f`);
  const vertical = [50, 150, 250].map(x => `${x} 630 0.5 90.5 re f`);
  const draw = (x, y, value, font = 'F1') => `BT /${font} 12 Tf ${x} ${y} Td (${value}) Tj ET`;
  const commands = [draw(60, 704, 'A'), draw(165, 704, 'a', 'F2'), draw(60, 675, 'B'), draw(165, 675, 'X'),
    draw(60, 645, 'C'), draw(165, 645, 'END'), ...horizontal, ...vertical].join('\n');
  const bytes = pdfDocumentBytes([[{ commands }]], { fallbackFont: 'Symbol', unicode: { '61': '\u{F0000}', '58': '\ue100' } });
  const { service, args } = await setup(t, bytes);
  const reading = await service.readResource({ ...args, page: 1 });
  assert.deepEqual(reading.lines.map(line => line.text), ['[page 1]', '| A | α |', '| B | [unknown symbol] |', '| C | END |']);
  const map = await readJson(service, args, `${reading.root}/meta/pages/1/source-map.json`);
  const data = await readJson(service, args, `${reading.root}/meta/pages/1/ir.json`);
  const source = data.pages[0].text.split(/\r\n?|\n/);
  const mapped = map.entries[1], unknown = map.entries[2];
  for (const [entry, raw] of [[mapped, '\u{F0000}'], [unknown, '\ue100']]) {
    assert.equal(entry.bboxScope, 'source-table-row');
    assert.equal(entry.transformationScope, 'source-table-cells');
    assert.deepEqual(entry.cells[1].map(([line, start, end]) => source[line - 1].slice(start, end)), [raw]);
  }
  assert.equal(mapped.puaMappings[0].decoded, 'α');
  assert.equal(unknown.unmappedPuaMarkers[0].sourceCodepoint, 'U+E100');
});

test('PDFium retains short cell rules joined by wider crossing rules', async t => {
  const rows = [720, 711, 702, 693];
  const columns = [50, 110, 210, 370];
  const bars = rows.map(y => [50.5, y - 0.5, 320, 1]);
  const posts = columns.flatMap(x => rows.map((y, index) => {
    const low = x === 50 || index === rows.length - 1 ? y - 9.5 : y - 8.5;
    const high = x === 50 ? y + (index === 0 ? 0.5 : -0.5) : y;
    return [x - 0.5, low, 1, high - low];
  }));
  const bottom = columns.slice(1).map((x, index) => [columns[index] + 0.5, 683.5, x - columns[index] - 1, 1]);
  const text = rows.flatMap((y, index) => ['ABCD'[index], 'EFGH'[index], 'IJKL'[index]].map((value, column) =>
    'BT /F1 6 Tf ' + (columns[column] + 15) + ' ' + (y - 7) + ' Td (' + value + ') Tj ET'));
  const commands = [...text, ...[...bars, ...posts, ...bottom].map(box => box.join(' ') + ' re f')].join('\n');
  const bytes = pdfDocumentBytes([[{ commands }]]);
  const { service, args } = await setup(t, bytes);
  const reading = await service.readResource({ ...args, page: 1 });
  assert.deepEqual(reading.lines.map(line => line.text), [
    '[page 1]', '| A | E | I |', '| B | F | J |', '| C | G | K |', '| D | H | L |',
  ]);
});

function declarationSpans(page) {
  return (page.declarations ?? []).map(({ kind, nativeRange, logicalRange }) => ({
    kind, nativeRange, logicalRange,
    native: (page.nativeText ?? page.text).slice(...nativeRange),
    logical: page.text.slice(...logicalRange),
  }));
}

test('PDFium reads independently framed panels in row order with source fragments and stable continuation', async t => {
  const frames = [[45, 505], [335, 505], [45, 260], [335, 260]];
  const text = (x, y, value) => `BT /F1 9 Tf ${x} ${y} Td (${value}) Tj ET`;
  const long = 'i'.repeat(90);
  const draw = ([x, y]) => `q ${x} ${y} 230 175 re S Q`;
  const page = (positions, decorations = [], drawFrame = draw) => [{ commands: [
    text(500, 750, '2026-01-01'), text(535, 30, '4'),
    ...positions.flatMap(index => {
      const [x, y] = frames[index];
      const title = index === 1 ? '[panel 99]' : `Slide ${index + 1}`;
      const body = index === 0 ? long : index === 2 ? 'Unresolved ~' : 'Text';
      return [drawFrame([x, y]), text(x + 10, y + 10, `Department ${index + 1}`),
        text(x + 10, y + 145, title), text(x + 10, y + 125, body)];
    }),
    ...decorations,
  ].join('\n') }];
  const emptyDeclaration = `/Span << /ActualText ( ) >> BDC ${text(55, 565, 'X')} EMC`;
  const hidden = position => `/OC /Guides BDC ${draw(position)} EMC`;
  const document = await PDFDocument.load(pdfDocumentBytes([page([3, 1, 2, 0]), page([2, 1, 0]), page([0, 2, 3]),
    page([0, 1, 2, 3], [text(278, 570, 'Gap')]), page([0, 1, 2, 3], [], () => ''),
    page([0, 1, 2, 3], [emptyDeclaration]), page([0, 1, 2, 3], [], hidden)], { unicode: { '7e': '\uf065' } }));
  const optional = document.context.register(document.context.obj({ Type: 'OCG', Name: PDFString.of('Guides') }));
  document.catalog.set(PDFName.of('OCProperties'), document.context.obj({ OCGs: [optional], D: { OFF: [optional] } }));
  document.getPage(6).node.Resources().set(PDFName.of('Properties'), document.context.obj({ Guides: optional }));
  const bytes = await document.save({ useObjectStreams: false });
  const { service, args } = await setup(t, bytes, { lineWidth: 64, readMaxLineLength: 64 });
  const first = await service.readResource({ ...args, page: 1, limit: 5 });
  const second = await service.readResource({ ...args, resourceUri: first.resourceUri, offset: 6 });
  const complete = await service.readResource({ ...args, page: 1 });
  assert.deepEqual(first.lines.concat(second.lines), complete.lines);
  assert.deepEqual(complete.lines.map(line => line.text), [
    '[page 1]', '2026-01-01', '[panel 1]', 'Slide 1', long.slice(0, 63), '[continued] ' + long.slice(63),
    'Department 1', '[panel 2]', '\\[panel 99]', 'Text', 'Department 2', '[panel 3]', 'Slide 3',
    'Unresolved [unknown symbol]', 'Department 3', '[panel 4]', 'Slide 4', 'Text', 'Department 4', '[page-margin]', '4',
  ]);

  const exported = await service.exportResource({ ...args, exportFormat: 'text', pages: '1' });
  const { lines: sourceMap } = JSON.parse(artifact(exported, 'source-map.json'));
  const raw = await readJson(service, args, `${complete.root}/meta/pages/1/ir.json`);
  const rawLines = raw.pages[0].text.split(/\r\n?|\n/);
  assert.deepEqual(sourceMap.filter(line => line.reason === 'panel-marker').map(line => [line.panel, line.bbox]), [
    [1, [45, 112, 275, 287]], [2, [335, 112, 565, 287]], [3, [45, 357, 275, 532]], [4, [335, 357, 565, 532]],
  ]);
  const pieces = sourceMap.slice(4, 6);
  assert.deepEqual(pieces[0].sourceRangeUtf16, pieces[1].sourceRangeUtf16);
  assert.equal(rawLines[pieces[0].sourceLine - 1].slice(...pieces[0].sourceRangeUtf16), long);
  assert.equal(sourceMap[13].unmappedPuaMarkers[0].marker, '[U+F065]');
  assert.equal(rawLines[sourceMap[13].sourceLine - 1].slice(...sourceMap[13].sourceRangeUtf16), 'Unresolved \uf065');

  const partial = await service.readResource({ ...args, page: 2 });
  assert.deepEqual(partial.lines.filter(line => /^\[panel /u.test(line.text)).map(line => line.text), ['[panel 1]', '[panel 2]', '[panel 3]']);
  const authoredBlank = await service.readResource({ ...args, page: 6 });
  const blankExport = await service.exportResource({ ...args, exportFormat: 'text', pages: '6' });
  const blankMap = JSON.parse(artifact(blankExport, 'source-map.json')).lines;
  assert.ok(authoredBlank.lines.some(({ number, text }) => text === ' ' && blankMap[number - 1].panel === 1
    && blankMap[number - 1].declarationRange?.length === 2));
  for (const page of [3, 4, 5, 7]) {
    const ordinary = await service.readResource({ ...args, page });
    assert.ok(ordinary.lines.every(line => !/^\[panel [1-4]\]$/u.test(line.text)), `physical page ${page}`);
    assert.ok(ordinary.lines.some(line => line.text.startsWith('[continued] ')));
  }
});

async function rgbImage(bytes) {
  const { data, info } = await sharp(bytes).removeAlpha().raw().toBuffer({ resolveWithObject: true });
  assert.equal(info.channels, 3);
  return { width: info.width, height: info.height, pixel(x, y) {
    const offset = (y * info.width + x) * info.channels;
    return [...data.subarray(offset, offset + info.channels)];
  } };
}

test('PDFium publishes correct rotated page pixels through image reads and PNG exports', async t => {
  const { bytes, size, samples } = pdfRenderCalibration();
  const { service, args } = await setup(t, bytes);
  const reading = await service.readResource({ ...args, page: 1 });
  const resourceUri = `${reading.root}/pages/1/image.png`;
  const read = await service.renderResource({ ...args, resourceUri });
  const direct = await service.renderResource({ ...args, page: 1 });
  assert.equal(direct.label.index, 1);
  assert.equal(direct.label.total, 1);
  assert.deepEqual(direct.image, read.image);

  const exported = await service.exportResource({ ...args, exportFormat: 'png', pages: '1' });
  assert.deepEqual(exported.mainFiles[0].data, direct.image);
  const withAsset = await service.exportResource({ ...args, exportFormat: 'markdown', include_assets: true, pages: '1' });
  assert.deepEqual(withAsset.assetFiles.find(file => file.name === 'page-0001.png')?.data, direct.image);
  assert.match(artifact(withAsset, 'document.md'), /\[Page 1\]\(assets\/page-0001\.png\)/u);

  const image = await rgbImage(read.image);
  assert.deepEqual([image.width, image.height], size);
  for (const { name, pixel, rgb } of samples) assert.deepEqual(image.pixel(...pixel), rgb, name);
});

test('PDF portable asset links preserve authored text resembling a generated image reference', async t => {
  const literal = 'See pages/1/image.png';
  const { service, args } = await setup(t, pdfDocumentBytes([[literal]]));
  const without = await service.exportResource({ ...args, exportFormat: 'markdown' });
  assert.ok(artifact(without, 'document.md').includes(literal));
  assert.equal(without.assetFiles.length, 0);
  const withImage = await service.exportResource({ ...args, exportFormat: 'html', include_assets: true });
  const html = artifact(withImage, 'document.html');
  assert.ok(html.includes(literal));
  assert.match(html, /href="assets\/page-0001\.png"/u);
});

test('PDFium reduces a large full page to its pixel budget and draws a small upright region at target DPI', async t => {
  const bytes = pdfDocumentBytes([[{ commands: [
    '1 0 0 rg 180 3020 50 40 re f',
    '0 0 1 rg 240 3020 50 40 re f',
  ].join('\n') }]], { mediaBox: [0, 0, 2400, 3200] });
  const { service, args } = await setup(t, bytes, { maxImagePixels: 1_000_000 });
  const full = await service.renderResource({ ...args, page: 1 });
  assert.ok(full.width < 4800 && full.height < 6400);
  assert.ok(full.width * full.height <= 1_000_000);
  assert.ok(Math.abs(full.width / full.height - 3 / 4) < 0.002);
  const crop = await service.render({ ...args, page: 1, crop: { coordOrigin: 'BOTTOMLEFT', l: 230, t: 3090, r: 730, b: 2740 } });
  const image = await rgbImage(crop.image);
  assert.deepEqual([image.width, image.height], [1000, 700]);
  assert.deepEqual(image.pixel(70, 100), [0, 0, 255]);
  assert.deepEqual(image.pixel(10, 100), [255, 255, 255]);
});

test('PDFium publishes complete text and page maps in a deep workspace', async t => {
  const bytes = pdfDocumentBytes([['AB', '[page 99]'], [], ['last page']]);
  const segment = 'nested-project-'.repeat(5);
  const { service, args } = await setup(t, bytes, {}, join(segment, segment, segment, segment));
  const first = await service.readResource({ ...args, limit: 1 });
  assert.deepEqual(first.lines, [{ number: 1, text: '[page 1]', marker: 'page' }]);
  assert.equal(first.totalLines, 7);
  assert.equal(first.facts.pagesWithoutText, 1);
  const rest = await service.readResource({ ...args, resourceUri: first.resourceUri, offset: 2 });
  assert.deepEqual(rest.lines.map(line => line.text), [
    'AB', '\\[page 99]', '[page 2]', '[visual-only page]', '[page 3]', 'last page',
  ]);
  assert.deepEqual(rest.lines.map(line => line.marker), [
    undefined, undefined, 'page', 'visual-only-page', 'page', undefined,
  ]);
  assert.deepEqual(rest.units.spans, [
    { unit: 1, startLine: 2, endLine: 3 }, { unit: 2, startLine: 4, endLine: 5 }, { unit: 3, startLine: 6, endLine: 7 },
  ]);
  const leaf = await service.readResource({ ...args, resourceUri: first.root + '/pages/3/reading.txt' });
  assert.deepEqual(leaf.lines, [{ number: 1, text: '[page 3]', marker: 'page' }, { number: 2, text: 'last page' }]);

  const json = await service.exportResource({ ...args, exportFormat: 'json', pages: [1, 3] });
  const raw = JSON.parse(artifact(json, 'data.json'));
  assert.equal(raw.pageCount, 3);
  assert.deepEqual(raw.selection, { kind: 'pages', pages: [1, 3] });
  assert.deepEqual(raw.pages.map(({ page, text }) => ({ page, text })), [
    { page: 1, text: 'AB\r\n[page 99]' }, { page: 3, text: 'last page' },
  ]);
  const index = JSON.parse(artifact(json, 'page-index.json'));
  assert.deepEqual(index.pages.map(({ page, markerLine, sourceTextPointer }) => [page, markerLine, sourceTextPointer]), [
    [1, 1, '/pages/0/text'], [3, 4, '/pages/1/text'],
  ]);
  const map = JSON.parse(artifact(json, 'source-map.json'));
  assert.deepEqual(map.lines.map(({ page, origin, reason }) => [page, origin, reason]), [
    [1, 'generated', 'page-marker'], [1, 'source', undefined], [1, 'source', undefined],
    [3, 'generated', 'page-marker'], [3, 'source', undefined],
  ]);
  assert.ok(map.lines[2].rules.includes('reserved-page-marker'));
});

test('declared ActualText replaces text objects in a nested marked span once', async t => {
  const replacement = 'Logical\nReplacement';
  const nativeReplacement = 'Logical ReplacementLogical Replacement';
  const namedReplacement = 'Named 𝑥';
  const bytes = pdfDocumentBytes([
    placedText('([) Tj', `/Span ${actualText(replacement)} BDC`, '/Span BMC', '(X) Tj', 'EMC', '(Y) Tj', 'EMC', '(]) Tj'),
    placedText('([) Tj', '/Span /Named BDC', '(Z) Tj', 'EMC', '(]) Tj'),
    ['plain end'],
  ], { font: 'Courier', markedContentProperties: { Named: actualText(namedReplacement) } });
  const { service, args } = await setup(t, bytes);
  const page = await service.readResource({ ...args, page: 1, offset: 2 });
  assert.deepEqual(page.lines, [{ number: 2, text: '[Logical' }, { number: 3, text: 'Replacement]' }]);
  assert.deepEqual(page.part, { kind: 'page', index: 1, total: 3 });
  const entry = (await readJson(service, args, `${page.root}/meta/pages/1/ir.json`)).pages[0];
  assert.equal(entry.text, `[${replacement}]`);
  assert.equal(entry.nativeText, `[${nativeReplacement}]`);
  assert.deepEqual(declarationSpans(entry), [{
    kind: 'ActualText', nativeRange: [1, 1 + nativeReplacement.length], logicalRange: [1, 1 + replacement.length],
    native: nativeReplacement, logical: replacement,
  }]);
  const evidence = entry.declarations[0].source;
  assert.equal(evidence.type, 'marked-content');
  assert.equal(evidence.objectPaths.length, 2);
  assert.equal(evidence.showRange[1] - evidence.showRange[0], 2);
  const pageMap = await readJson(service, args, `${page.root}/meta/pages/1/source-map.json`);
  assert.deepEqual(pageMap.entries.map(line => line.declarationRange), [undefined, [0, 1], [0, 1]]);

  const reading = await service.readResource(args);
  assert.deepEqual(reading.lines.map(line => line.text), [
    '[page 1]', '[Logical', 'Replacement]', '[page 2]', `[${namedReplacement}]`, '[page 3]', 'plain end',
  ]);
  const frozen = await service.readNavigation(args);
  const search = pattern => planSearch(frozen, { pattern, offset: 1, targetBytes: 4096, maxBytes: 8192, args: {} });
  assert.deepEqual((await search('Logical Replacement')).lines.map(line => line.number), [2]);
  assert.deepEqual((await search('ReplacementLogical')).lines, []);
  const bundle = await service.exportResource({ ...args, exportFormat: 'json', pages: '1-2' });
  assert.equal(artifact(bundle, 'reading.txt'), `[page 1]\n[${replacement}]\n[page 2]\n[${namedReplacement}]\n`);
  const raw = JSON.parse(artifact(bundle, 'data.json'));
  assert.deepEqual(raw.selection, { kind: 'pages', pages: [1, 2] });
  assert.deepEqual(raw.pages[0], entry);
  // Some PDFium builds omit the supplementary character from the native span.
  // Inspect the same PDF without declaration binding to verify the exact native evidence.
  const native = await openPdfiumDocument(bytes, undefined, null);
  t.after(() => native.close());
  const nativePage = native.readPage(2).text;
  assert.match(nativePage, /^\[Named (?:𝑥)?\]$/u);
  assert.equal(raw.pages[1].nativeText ?? raw.pages[1].text, nativePage);
  assert.equal(raw.pages[1].text, `[${namedReplacement}]`);
  assert.deepEqual(declarationSpans(raw.pages[1]), [{
    kind: 'ActualText', nativeRange: [1, nativePage.length - 1], logicalRange: [1, 1 + namedReplacement.length],
    native: nativePage.slice(1, -1), logical: namedReplacement,
  }]);
  const map = JSON.parse(artifact(bundle, 'source-map.json'));
  assert.deepEqual(map.lines.map(line => [line.page, line.line, line.declarationRange]), [
    [1, 1, undefined], [1, 2, [0, 1]], [1, 3, [0, 1]], [2, 4, undefined], [2, 5, [0, 1]],
  ]);
});

test('unchanged ActualText retains the native bounds of a fully covered line', async t => {
  const text = 'Unchanged line';
  const bytes = pdfDocumentBytes([
    placedText(`/Span ${actualText(text)} BDC`, `(${text}) Tj`, 'EMC'),
    placedText(`(${text}) Tj`),
  ], { font: 'Courier' });
  const { service, args } = await setup(t, bytes);
  const bundle = await service.exportResource({ ...args, exportFormat: 'json' });
  const raw = JSON.parse(artifact(bundle, 'data.json'));
  assert.deepEqual(declarationSpans(raw.pages[0]), [{
    kind: 'ActualText', nativeRange: [0, text.length], logicalRange: [0, text.length], native: text, logical: text,
  }]);
  const [{ bbox, bboxScope, declarationRange }, nativeLine] = JSON.parse(artifact(bundle, 'source-map.json')).lines
    .filter(line => line.origin === 'source');
  assert.ok(bbox);
  assert.equal(bboxScope, 'source-native-line');
  assert.ok(bbox.every((coordinate, index) => Math.abs(coordinate - nativeLine.bbox[index]) < 0.001));
  assert.deepEqual(declarationRange, [0, 1]);
});

test('one ToUnicode character code records its whole sequence beside independently drawn text', async t => {
  const math = '𝑥̂';
  const bytes = pdfDocumentBytes([
    placedText('<5B015D205B66695D> Tj'),
    placedText('<5B585D> Tj'),
    placedText('([fi]) Tj'),
  ], { font: 'Times-Roman', fontEncoding: '<< /Type /Encoding /BaseEncoding /StandardEncoding /Differences [1 /fi] >>',
    unicode: { '01': 'fi', '58': math } });
  const { service, args } = await setup(t, bytes);
  const reading = await service.readResource(args);
  assert.deepEqual(reading.lines.map(line => line.text), ['[page 1]', '[fi] [fi]', '[page 2]', `[${math}]`, '[page 3]', '[fi]']);
  const bundle = await service.exportResource({ ...args, exportFormat: 'text' });
  assert.equal(artifact(bundle, 'reading.txt'), `[page 1]\n[fi] [fi]\n[page 2]\n[${math}]\n[page 3]\n[fi]\n`);
  const raw = JSON.parse(artifact(bundle, 'raw.json'));
  assert.deepEqual(raw.pages.map(declarationSpans), [[{
    kind: 'ToUnicode', nativeRange: [1, 3], logicalRange: [1, 3], native: 'fi', logical: 'fi',
  }], [{
    kind: 'ToUnicode', nativeRange: [1, 4], logicalRange: [1, 4], native: math, logical: math,
  }], []]);
  assert.deepEqual(raw.pages.slice(0, 2).map(page => {
    const { source } = page.declarations[0];
    return { operator: source.operator, byteRange: source.byteRange, sourceCode: source.sourceCode, codeCount: source.codeCount };
  }), [
    { operator: 'Tj', byteRange: [1, 2], sourceCode: '01', codeCount: 1 },
    { operator: 'Tj', byteRange: [1, 2], sourceCode: '58', codeCount: 1 },
  ]);
  const map = JSON.parse(artifact(bundle, 'source-map.json'));
  assert.deepEqual(map.lines.map(line => line.declarationRange), [undefined, [0, 1], undefined, [0, 1], undefined, undefined]);
});

test('an empty ActualText declaration explicitly omits painted text', async t => {
  const bytes = pdfDocumentBytes([placedText('/Span << /ActualText () >> BDC', '(XY) Tj', 'EMC')]);
  const { service, args } = await setup(t, bytes);
  const reading = await service.readResource(args);
  assert.deepEqual(reading.lines, [
    { number: 1, text: '[page 1]', marker: 'page' },
    { number: 2, text: '[no reading text; page contains a blank text alternative]' },
  ]);
  assert.ok(!reading.alerts.some(alert => alert.code === 'PDF_NO_NATIVE_TEXT'));
  const entry = (await readJson(service, args, `${reading.root}/meta/ir.json`)).pages[0];
  assert.equal(entry.text, '');
  assert.equal(entry.nativeText, 'XY');
  assert.deepEqual(declarationSpans(entry), [{
    kind: 'ActualText', nativeRange: [0, 2], logicalRange: [0, 0], native: 'XY', logical: '',
  }]);
});

test('a declared wrap hyphen and a declared noncharacter retain their distinct source values', async t => {
  const bytes = pdfDocumentBytes([['recom-', 'mendation'], ['AXB']], { unicode: { '2D': '-', '58': '\ufffe' } });
  const { service, args } = await setup(t, bytes);
  const bundle = await service.exportResource({ ...args, exportFormat: 'json' });
  const raw = JSON.parse(artifact(bundle, 'data.json'));
  assert.equal(raw.pages[0].nativeText, 'recom\ufffemendation');
  assert.equal(raw.pages[0].text, 'recom-mendation');
  assert.deepEqual(declarationSpans(raw.pages[0]), [{
    kind: 'ToUnicode', nativeRange: [5, 6], logicalRange: [5, 6], native: '\ufffe', logical: '-',
  }]);
  assert.deepEqual(declarationSpans(raw.pages[1]), [{
    kind: 'ToUnicode', nativeRange: [1, 2], logicalRange: [1, 2], native: '\ufffe', logical: '\ufffe',
  }]);
  assert.equal(artifact(bundle, 'reading.txt'), '[page 1]\nrecom-mendation\n[page 2]\nA\\ufffeB\n');
  assert.deepEqual(bundle.alerts.filter(alert => alert.code === 'PDF_NONCHARACTERS').map(alert => alert.unit.index), [2]);
});

test('undeclared PDFium wrap-hyphen sentinel restores hyphen for reading and search without false noncharacter loss', async t => {
  const bytes = pdfDocumentBytes([['Plat-', 'form'], ['AXB']], { unicode: { '58': '￾' } });
  const { service, args } = await setup(t, bytes);
  const reading = await service.readResource(args);
  assert.deepEqual(reading.lines.map(line => line.text), ['[page 1]', 'Plat-form', '[page 2]', 'A\\ufffeB']);
  assert.deepEqual(reading.alerts.filter(alert => alert.code === 'PDF_NONCHARACTERS').map(alert => alert.unit.index), [2]);
  const frozen = await service.readNavigation(args);
  const hit = await planSearch(frozen, { pattern: 'Platform', offset: 1, targetBytes: 4096, maxBytes: 8192, args: {} });
  assert.deepEqual(hit.lines.map(line => line.number), [2]);
  assert.match(hit.lines[0].text, /matched dehyphenated/u);
  const bundle = await service.exportResource({ ...args, exportFormat: 'json' });
  const raw = JSON.parse(artifact(bundle, 'data.json'));
  assert.equal(raw.pages[0].nativeText, 'Plat￾form');
  assert.equal(raw.pages[0].text, 'Plat-form');
  assert.deepEqual(raw.pages[0].wrapHyphenOffsets, [4]);
  assert.equal(raw.pages[0].diagnostics.counts.noncharacters, 0);
  const map = JSON.parse(artifact(bundle, 'source-map.json'));
  assert.ok(map.lines[1].rules.includes('pdfium-wrap-hyphen'));
  assert.deepEqual(map.lines[1].softHyphens, [4]);
});

test('native Chinese text and unsupported private-use code points retain source evidence', async t => {
  const bytes = pdfDocumentBytes([['ABC']], { unicode: { '41': '中', '42': '文', '43': '\uf0b3' } });
  const { service, args } = await setup(t, bytes);
  const result = await service.readResource(args);
  assert.deepEqual(result.lines.map(line => line.text), ['[page 1]', '中文[unknown symbol]']);
  assert.ok(result.alerts.some(alert => alert.code === 'SYMBOL_PUA_UNMAPPED' && alert.count === 1 && alert.unit?.index === 1));
  const json = await service.exportResource({ ...args, exportFormat: 'json' });
  const raw = JSON.parse(artifact(json, 'data.json')).pages[0];
  assert.equal(raw.text, '中文\uf0b3');
  assert.equal(raw.diagnostics.pua.unresolvedPrivateUseCharacters, 1);
  const mapped = JSON.parse(artifact(json, 'source-map.json')).lines[1];
  assert.equal(mapped.mapping, 'physical-page-only');
  assert.equal(mapped.unmappedPuaMarkers[0].sourceOffsetUtf16, 2);
  assert.equal(mapped.unmappedPuaMarkers[0].sourceCodepoint, 'U+F0B3');
});

test('a declared Symbol font maps private-use text without changing the source artifact', async t => {
  const bytes = pdfDocumentBytes([['a']], { font: 'Symbol', unicode: { '61': '\uf061' } });
  const { service, args } = await setup(t, bytes);
  const result = await service.readResource(args);
  assert.deepEqual(result.lines.map(line => line.text), ['[page 1]', 'α']);
  assert.ok(result.alerts.some(alert => alert.code === 'SYMBOL_PUA_DECODED' && alert.unit?.index === 1));
  const json = await service.exportResource({ ...args, exportFormat: 'json' });
  const raw = JSON.parse(artifact(json, 'data.json')).pages[0];
  assert.equal(raw.text, '\uf061');
  assert.equal(raw.diagnostics.pua.decodedPrivateUseCharacters, 1);
  const mapped = JSON.parse(artifact(json, 'source-map.json')).lines[1];
  const [evidence] = mapped.puaMappings;
  assert.ok(mapped.rules.includes('font-pua-decode'));
  assert.equal(evidence.sourceCodepoint, 'U+F061');
  assert.equal(evidence.decoded, 'α');
  assert.equal(evidence.sourceFont, 'Symbol');
  assert.match(evidence.mapSha256, /^[a-f0-9]{64}$/);
});

test('a page of repeated Symbol glyphs shares font evidence and retains every source position', async t => {
  const height = 40, width = 68;
  const page = Array.from({ length: height }, (_, row) => ({
    commands: `BT /F1 11 Tf 50 ${750 - row * 17} Td <${'61'.repeat(width)}> Tj ET`,
  }));
  const bytes = pdfDocumentBytes([page], { font: 'Symbol', unicode: { '61': '\uf061' } });
  const { service, args } = await setup(t, bytes);
  const result = await service.readResource(args);
  assert.equal(result.lines.length, height + 1);
  assert.equal(result.lines[0].text, '[page 1]');
  for (const line of result.lines.slice(1)) assert.equal(line.text, 'α'.repeat(width));
  const json = await service.exportResource({ ...args, exportFormat: 'json' });
  const raw = JSON.parse(artifact(json, 'data.json')).pages[0];
  assert.equal(raw.diagnostics.declarationIssues?.budgetExceeded, undefined);
  assert.equal(raw.diagnostics.pua.decodedPrivateUseCharacters, height * width);
  assert.equal(raw.diagnostics.pua.unresolvedPrivateUseCharacters, 0);
  const mappings = raw.diagnostics.pua.mappings;
  assert.deepEqual([mappings[0], mappings[width - 1], mappings[width], mappings.at(-1)].map(mapping => [
    mapping.decoded, mapping.source.sourceCode, mapping.sourceLine, mapping.source.byteRange,
  ]), [['α', '61', 1, [0, 1]], ['α', '61', 1, [67, 68]], ['α', '61', 2, [0, 1]], ['α', '61', 40, [67, 68]]]);
});

test('simple Symbol and Zapf Dingbats source glyphs take precedence over PUA labels', async t => {
  const cases = [
    ['Symbol', 'e6', '\uf8eb', '⎛', 'source-symbol-byte'],
    ['Symbol', '61', '\uf8eb', 'α', 'source-symbol-byte'],
    ['ZapfDingbats', '80', '\uf8d7', '❨', 'source-symbol-byte'],
    ['ZapfDingbats', '21', '\uf8d7', '✁', 'source-symbol-byte'],
    ['Symbol', '41', '\uf061', 'α', 'source-glyph-name', '<< /Differences [65 /alpha] >>'],
    ['Symbol', '61', '\uf061', 'β', 'source-glyph-name', '<< /Differences [97 /beta] >>'],
    ['Symbol', '41', '\ue007', 'β', 'source-glyph-name', '<< /Differences [65 /beta] >>'],
    ['Symbol', '61', '\uf061', '[unknown symbol]', 'unverified-simple-font-encoding', '<< /BaseEncoding /WinAnsiEncoding >>'],
  ];
  for (const [font, code, label, expected, rule, fontEncoding] of cases) await t.test(`${font} ${code} ${expected} ${rule}`, async subtest => {
    const bytes = pdfDocumentBytes([[String.fromCharCode(Number.parseInt(code, 16))]], { font, unicode: { [code]: label }, fontEncoding });
    const { service, args } = await setup(subtest, bytes);
    const reading = await service.readResource(args);
    assert.deepEqual(reading.lines.map(line => line.text), ['[page 1]', expected]);
    const json = await service.exportResource({ ...args, exportFormat: 'json' });
    const raw = JSON.parse(artifact(json, 'data.json')).pages[0];
    assert.equal(raw.text, label);
    const alert = reading.alerts.find(alert => alert.code === 'SYMBOL_PUA_CONFLICT');
    assert.equal(alert, undefined);
    if (expected.startsWith('[')) assert.equal(raw.diagnostics.pua.unmappedMarkers[0].reason, rule);
    else {
      const [proof] = raw.diagnostics.pua.mappings;
      assert.equal(proof.rule, rule);
      assert.equal(proof.source.sourceCode, code.toUpperCase());
      assert.equal(proof.conflict, undefined);
      if (rule === 'source-symbol-byte') assert.match(proof.encodingReduction, /direct-byte/);
    }
  });
});

test('valid supplemental PUA declarations retain their single painted Symbol glyph evidence', async t => {
  for (const [text, expected, rule, fontEncoding] of [
    ['\u{F0000}', 'α', 'source-symbol-byte'],
    ['\u{100010}', 'β', 'source-glyph-name', '<< /Differences [97 /beta] >>'],
  ]) await t.test(rule, async subtest => {
    const bytes = pdfDocumentBytes([['a']], { font: 'Symbol', unicode: { '61': text }, fontEncoding });
    const { service, args } = await setup(subtest, bytes);
    const reading = await service.readResource(args);
    assert.deepEqual(reading.lines.map(line => line.text), ['[page 1]', expected]);
    const json = await service.exportResource({ ...args, exportFormat: 'json' });
    const raw = JSON.parse(artifact(json, 'data.json')).pages[0];
    assert.equal(raw.text, text);
    const [proof] = raw.diagnostics.pua.mappings;
    assert.equal(proof.rule, rule);
    assert.equal(proof.source.sourceCode, '61');
    assert.deepEqual(raw.declarations[0].logicalRange, [0, 2]);
  });
  await t.test('different glyphs cannot jointly attest a surrogate pair', async subtest => {
    const bytes = pdfDocumentBytes([['ab']], { font: 'Symbol', unicode: { '61': '\uDB80', '62': '\uDC00' } });
    const { service, args } = await setup(subtest, bytes);
    const reading = await service.readResource(args);
    assert.deepEqual(reading.lines.map(line => line.text), ['[page 1]', '[unknown symbol]']);
    const json = await service.exportResource({ ...args, exportFormat: 'json' });
    const raw = JSON.parse(artifact(json, 'data.json')).pages[0];
    assert.equal(raw.diagnostics.declarationIssues.unboundTextShows, 1);
    assert.deepEqual(raw.diagnostics.pua.mappings, []);
  });
});

test('embedded PDF nominal recovery requires the source PUA and CIDToGIDMap to select the same glyph', async t => {
  const { service, args } = await setup(t, pdfCidPuaBytes({ unicode: 'E003' }));
  const result = await service.readResource(args);
  assert.deepEqual(result.lines.map(line => line.text), ['[page 1]', 'Δ']);
  assert.ok(result.alerts.some(alert => alert.code === 'SYMBOL_PUA_DECODED'));
  const json = await service.exportResource({ ...args, exportFormat: 'json' });
  const raw = JSON.parse(artifact(json, 'data.json')).pages[0];
  assert.equal(raw.text, '\ue003');
  assert.equal(raw.declarations[0].text, '\ue003');
  const [proof] = raw.diagnostics.pua.mappings;
  assert.equal(proof.basis, 'reverse-cmap');
  assert.equal(proof.source.sourceCode, '002A');
  assert.equal(proof.cid, 42);
  assert.equal(proof.glyphId, 1);
  assert.match(proof.cidToGidMap, /^\d+ 0 R$/);
  assert.match(proof.embeddedFontSha256, /^[a-f0-9]{64}$/);
  assert.deepEqual(JSON.parse(artifact(json, 'source-map.json')).lines[1].puaMappings, [proof]);
});

test('a CID Symbol font uses its bound Windows Symbol byte', async t => {
  for (const unicode of ['F024', 'F8EB', 'E007']) await t.test(unicode, async subtest => {
    const { service, args } = await setup(subtest, pdfCidPuaBytes({ unicode, symbol: true }));
    const reading = await service.readResource(args);
    assert.deepEqual(reading.lines.map(line => line.text), ['[page 1]', '∃']);
    const json = await service.exportResource({ ...args, exportFormat: 'json' });
    const raw = JSON.parse(artifact(json, 'data.json')).pages[0];
    const [proof] = raw.diagnostics.pua.mappings;
    assert.equal(proof.mappedByte, 0x24);
    assert.equal(proof.glyphId, 1);
    assert.equal(proof.rule, 'source-symbol-byte');
    assert.equal(proof.source.sourceCode, '002A');
    const alert = reading.alerts.find(alert => alert.code === 'SYMBOL_PUA_CONFLICT');
    assert.equal(proof.conflict, undefined);
    assert.equal(alert, undefined);
    assert.deepEqual(JSON.parse(artifact(json, 'source-map.json')).lines[1].puaMappings, [proof]);
  });
});

test('CID Symbol with materially competing Unicode and symbol maps stays unresolved in both modes', async t => {
  const fontFile = cidSymbolFontWithUnicodeGlyph();
  for (const [type0BaseFont, recoveryMode] of [['Symbol-Identity-H', 'strict'], ['ABCDEF+Symbol-Identity-H', 'heuristic']]) await t.test(type0BaseFont, async subtest => {
    const bytes = pdfCidPuaBytes({ symbol: true, unicode: 'F8EB', type0BaseFont, fontFile });
    const { service, args } = await setup(subtest, bytes, { recoveryMode });
    const result = await service.readResource(args);
    assert.deepEqual(result.lines.map(line => line.text), ['[page 1]', '[unknown symbol]']);
    const json = await service.exportResource({ ...args, exportFormat: 'json' });
    const [marker] = JSON.parse(artifact(json, 'data.json')).pages[0].diagnostics.pua.unmappedMarkers;
    assert.equal(marker.reason, 'no-admitted-glyph-candidate');
    assert.equal(marker.source.sourceCode, '002A');
    assert.deepEqual(marker.candidates.map(candidate => candidate.text), ['Δ', '∃']);
    assert.deepEqual(JSON.parse(artifact(json, 'source-map.json')).lines[1].unmappedPuaMarkers, [marker]);
  });
});

test('PDF embedded recovery keeps declared ActualText, public ToUnicode, and unresolved glyphs distinct', async t => {
  const cases = [
    [{ actualText: 'E008' }, '\ue008', 'ActualText'],
    [{ actualText: 'E007' }, '\ue007', 'ActualText'],
    [{ unicode: '0042' }, 'B', 'ToUnicode'],
    [{ malformedMap: true, symbol: true, unicode: 'F024' }, '[unknown symbol]', 'ToUnicode', 'unverified-embedded-font-glyph'],
    [{ identity: true, cid: 1, unicode: 'E003' }, 'Δ', 'ToUnicode'],
    [{}, '[unknown symbol]', 'ToUnicode', 'no-admitted-glyph-candidate'],
  ];
  for (const [options, projected, kind, reason] of cases) await t.test(reason ?? projected, async subtest => {
    const { service, args } = await setup(subtest, pdfCidPuaBytes(options));
    const result = await service.readResource(args);
    assert.deepEqual(result.lines.map(line => line.text), ['[page 1]', projected]);
    const json = await service.exportResource({ ...args, exportFormat: 'json' });
    const raw = JSON.parse(artifact(json, 'data.json')).pages[0];
    assert.equal(raw.declarations[0].kind, kind);
    assert.equal(raw.diagnostics.pua.mappings.length, options.identity ? 1 : 0);
    if (reason) assert.equal(raw.diagnostics.pua.unmappedMarkers[0].reason, reason);
  });
});

test('interleaved CJK font runs preserve geometry and mixed font weight after reordering', async t => {
  const reading = '国大学生外语能力大';
  const styledReading = '国大<strong>学</strong>生外<strong>语</strong>能力大';
  const unicode = Object.fromEntries(Array.from(reading, (character, index) => [(0x41 + index).toString(16), character]));
  const commands = [
    'BT /F1 16 Tf 50 740 Td [(AB) -600 (DE) -600 (GHI)] TJ ET',
    'BT /F2 16 Tf 69.2 740 Td [(C) -1200 (F)] TJ ET',
  ].join('\n');
  const frames = [[40, 620], [320, 620], [40, 410], [320, 410]];
  const framed = [
    ...frames.map(([x, y]) => `${x} ${y} 235 163 re S`),
    commands,
    ...frames.flatMap(([x, y], index) => [
      `BT /F1 9 Tf ${x + 12} ${y + 65} Td (body ${index + 1}) Tj ET`,
      `BT /F1 9 Tf ${x + 12} ${y + 40} Td (detail ${index + 1}) Tj ET`,
    ]),
  ].join('\n');
  const bytes = pdfDocumentBytes([[{ commands }], [{ commands: framed }]], { unicode, font: 'Courier', fallbackFont: 'Courier-Bold' });
  const { service, args } = await setup(t, bytes);
  const result = await service.readResource({ ...args, page: 1 });
  assert.deepEqual(result.lines.map(line => line.text), ['[page 1]', styledReading]);
  const json = await service.exportResource({ ...args, exportFormat: 'json' });
  const raw = JSON.parse(artifact(json, 'data.json')).pages[0];
  assert.equal(raw.text, '国大 生外 能力大 学 语');
  const map = JSON.parse(artifact(json, 'source-map.json'));
  const line = map.lines[1];
  assert.equal(line.sourceLine, 1);
  assert.equal(line.bboxScope, 'source-native-line');
  assert.ok(line.rules.includes('horizontal-glyph-order'));
  assert.equal(line.inlineSourceRangesUtf16.map(([start, end]) => raw.text.slice(start, end)).join(''), reading);
  assert.deepEqual(line.inlineStyles, [{ start: 2, end: 3, kind: 'bold' }, { start: 5, end: 6, kind: 'bold' }]);

  const panel = await service.readResource({ ...args, page: 2 });
  assert.deepEqual(panel.lines.slice(0, 3).map(line => line.text), ['[page 2]', '[panel 1]', styledReading]);
  const panelMap = await readJson(service, args, `${panel.root}/meta/pages/2/source-map.json`);
  assert.equal(panelMap.entries[2].bboxScope, 'source-native-line-fragment');
  assert.deepEqual(panelMap.entries[2].inlineSourceRangesUtf16, line.inlineSourceRangesUtf16);
  assert.deepEqual(panelMap.entries[2].inlineStyles, line.inlineStyles);
});

test('page and artifact budgets bound real extraction before a reading window is served', async t => {
  const bytes = pdfDocumentBytes([['first'], ['second']]);
  const { service, args } = await setup(t, bytes, { maxDocumentPages: 1 });
  await assert.rejects(service.readResource({ ...args, limit: 1 }), { code: 'DOCUMENT_TOO_LARGE', stage: 'pdf-text' });
  const page = await service.readResource({ ...args, page: 2 });
  assert.deepEqual(page.lines.map(line => line.text), ['[page 2]', 'second']);
  assert.deepEqual(page.part, { kind: 'page', index: 2, total: 2 });
  await assert.rejects(service.readResource({ ...args, page: 3 }), { code: 'DOCUMENT_PAGE_OUT_OF_RANGE', stage: 'pdf-text' });

  const largeProjection = pdfDocumentBytes([Array.from({ length: 24 }, (_, index) => `Line ${index}: ${'admission budget '.repeat(4)}`)]);
  const { service: small, args: smallArgs } = await setup(t, largeProjection, { maxArtifactBytes: 4096 });
  await assert.rejects(small.readResource({ ...smallArgs, page: 1, limit: 1 }), { code: 'DOCUMENT_TOO_LARGE', stage: 'pdf-text' });
});

test('corrupt PDFs surface a source error through the normal text entry point', async t => {
  const { service, args } = await setup(t, Buffer.from('%PDF-1.4\n%%EOF\n'));
  await assert.rejects(service.readResource(args), { code: 'DOCUMENT_CORRUPT', stage: 'pdf-text' });
});

test('unlocated structure claims retain their diagnostics on pages with no eligible declarations', async t => {
  const document = await PDFDocument.create({ updateMetadata: false });
  const page = document.addPage();
  page.drawText('Visible text', { x: 50, y: 500 });
  const { context } = document;
  const root = context.register(context.obj({ Type: 'StructTreeRoot', K: [
    { Type: 'StructElem', S: 'Span', Pg: page.ref, K: 0, ActualText: PDFString.of('missing marked content') },
    { Type: 'StructElem', S: 'Span', K: 0, ActualText: PDFString.of('missing page and content') },
  ] }));
  document.catalog.set(PDFName.of('StructTreeRoot'), root);
  const { service, args } = await setup(t, await document.save());
  const result = await service.readResource(args);
  assert.deepEqual(result.lines.map(line => line.text), ['[page 1]', 'Visible text']);
  const json = await service.exportResource({ ...args, exportFormat: 'json' });
  const [raw] = JSON.parse(artifact(json, 'data.json')).pages;
  assert.equal(raw.text, 'Visible text');
  assert.equal(raw.declarations, undefined);
  assert.deepEqual(raw.diagnostics.declarationIssues, {
    unboundActualText: 1, unboundTextShows: 0, structureInspectionUnavailable: true,
  });
  assert.ok(raw.diagnostics.alerts.some(alert => alert.code === 'PDF_DECLARATION_COVERAGE'));
});

async function symbolicSubset(t, mappings = []) {
  const document = await PDFDocument.create({ updateMetadata: false });
  const page = document.addPage([400, 200]);
  const { context } = document;
  const cmap = context.flateStream([
    '/CIDInit /ProcSet findresource begin',
    '12 dict begin',
    'begincmap',
    '/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def',
    '/CMapName /Adobe-Identity-UCS def',
    '/CMapType 2 def',
    '1 begincodespacerange',
    '<00><FF>',
    'endcodespacerange',
    ...(mappings.length ? [mappings.length + ' beginbfchar', ...mappings, 'endbfchar'] : []),
    'endcmap',
    'CMapName currentdict /CMap defineresource pop',
    'end',
    'end',
  ].join('\n'));
  const cmapRef = context.register(cmap);
  const descriptorRef = context.register(context.obj({
    Type: 'FontDescriptor',
    FontName: PDFName.of('AAAAAC+SimHei'),
    Flags: 4,
    FontBBox: [0, -150, 1000, 850],
    ItalicAngle: 0,
    Ascent: 850,
    Descent: -150,
    CapHeight: 700,
    StemV: 80,
  }));
  const fontRef = context.register(context.obj({
    Type: 'Font',
    Subtype: 'TrueType',
    BaseFont: PDFName.of('AAAAAC+SimHei'),
    FirstChar: 33,
    LastChar: 36,
    Widths: [1000, 1000, 1000, 1000],
    FontDescriptor: descriptorRef,
    ToUnicode: cmapRef,
  }));
  page.node.Resources().set(PDFName.of('Font'), context.obj({ TT2: fontRef }));
  const stream = context.flateStream('BT /TT2 16 Tf 50 120 Td (!"#$) Tj ET');
  page.node.set(PDFName.of('Contents'), context.register(stream));
  const saved = await document.save({ useObjectStreams: false });
  return { ...await setup(t, saved), saved };
}

test('partial symbolic TrueType declarations only verify codes that were actually mapped', async t => {
  const { service, args } = await symbolicSubset(t, ['<21><0041>', '<23><0023>', '<31><0042>']);
  const reading = await service.readResource(args);
  assert.equal(reading.alerts.find(a => a.code === 'PDF_FONT_ENCODING_UNVERIFIED').count, 2);
  assert.equal(reading.lines[1].text, 'A[unknown symbol]#[unknown symbol]');
  const json = await service.exportResource({ ...args, exportFormat: 'json' });
  const [raw] = JSON.parse(artifact(json, 'data.json')).pages;
  assert.deepEqual(raw.diagnostics.glyphReadings.map(entry => entry.source.sourceCode), ['22', '24']);
});

test('symbolic TrueType font without Encoding or ToUnicode mappings triggers PDF_FONT_ENCODING_UNVERIFIED', async t => {
  const { service, args } = await symbolicSubset(t);
  const result = await service.readResource(args);
  assert.ok(result.alerts.some(alert => alert.code === 'PDF_FONT_ENCODING_UNVERIFIED' && alert.unit?.index === 1));
  assert.equal(result.facts.quality, 'known-loss');
  assert.ok(result.lines.some(line => line.text.includes('[4 unknown symbols]')), JSON.stringify(result.lines));
});

test('parallel chunk extraction on a 130-page PDF produces identical ordered output to single-page extraction', async t => {
  const pages = Array.from({ length: 130 }, (_, index) => [`Page ${index + 1} line alpha`, `Value ${index * 3 + 7}`]);
  const bytes = pdfDocumentBytes(pages);
  const { service, args } = await setup(t, bytes);
  const head = await service.readResource({ ...args, limit: 10 });
  assert.equal(head.totalLines, 390);
  assert.deepEqual(head.lines.slice(0, 6).map(line => line.text), [
    '[page 1]', 'Page 1 line alpha', 'Value 7', '[page 2]', 'Page 2 line alpha', 'Value 10',
  ]);
  const tail = await service.readResource({ ...args, resourceUri: head.resourceUri, offset: 388, limit: 10 });
  assert.deepEqual(tail.lines.map(line => line.text), ['[page 130]', 'Page 130 line alpha', 'Value 394']);
  const single65 = await service.readResource({ ...args, page: 65 });
  assert.deepEqual(single65.lines.map(line => line.text), ['[page 65]', 'Page 65 line alpha', 'Value 199']);
  const mid = await service.readResource({ ...args, resourceUri: head.resourceUri, offset: 193, limit: 3 });
  assert.deepEqual(mid.lines.map(line => line.text), single65.lines.map(line => line.text));
});

test('TeX CMEX10 Type1 math glyph table maps standard extensible delimiter and operator names', async () => {
  const { type1MathGlyphText } = await import('../dist/pdf/pdf-native-type1-encoding.js');
  assert.equal(type1MathGlyphText('parenlefttp'), '⎛');
  assert.equal(type1MathGlyphText('parenleftbt'), '⎝');
  assert.equal(type1MathGlyphText('parenrighttp'), '⎞');
  assert.equal(type1MathGlyphText('parenrightbt'), '⎠');
  assert.equal(type1MathGlyphText('bracketlefttp'), '⎡');
  assert.equal(type1MathGlyphText('braceleftmid'), '⎨');
  assert.equal(type1MathGlyphText('unionmultidisplay'), '⨄');
  assert.equal(type1MathGlyphText('radicalbt'), '⎷');
  assert.equal(type1MathGlyphText('hatwide'), 'ˆ');
  assert.equal(type1MathGlyphText('tildewide'), '˜');
  assert.equal(type1MathGlyphText('vextendsingle'), '⏐');
  assert.equal(type1MathGlyphText('productdisplay'), '∏');
  assert.equal(type1MathGlyphText('integraldisplay'), '∫');
  assert.equal(type1MathGlyphText('radicalBig'), '√');
  assert.equal(type1MathGlyphText('unknownGlyph'), undefined);
});

});
