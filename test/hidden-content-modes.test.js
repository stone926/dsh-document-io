import assert from 'node:assert/strict';
import test from 'node:test';
import { readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { PDFDocument, rgb, PDFName, PDFNumber, PDFString, StandardFonts, pushGraphicsState, popGraphicsState, PDFOperator, PDFOperatorNames } from '@cantoo/pdf-lib';
import { zipSync, strToU8 } from 'fflate';
import { resolveAdapterCaps } from '../dist/config.js';
import { parseReadQueryArgs } from '../dist/host/query-args.js';
import { validateExportOptions } from '../dist/export/plan.js';
import { compileQuery } from '../dist/query/compile.js';
import { parseResourceUri } from '../dist/resource-uri.js';
import { hostHarness, makePptx } from './host-document-fixture.js';
import { docx, W } from './word-docx-fixture.js';

const caps = resolveAdapterCaps({});

test('content basis URI grammar supports hidden/ and all/, normalizes compound order, and rejects invalid combinations', () => {
  const hiddenRoot = parseResourceUri('docio://deck.pptx/hidden');
  assert.equal(hiddenRoot.nodeLevel, 'A');
  assert.equal(hiddenRoot.contentBasis, 'hidden');
  assert.equal(hiddenRoot.route, 'hidden/reading.txt');
  assert.equal(hiddenRoot.canonicalUri, 'docio://deck.pptx/hidden');

  const allSlide = parseResourceUri('docio://deck.pptx/versions/2/all/slides/4/reading.txt');
  assert.equal(allSlide.contentBasis, 'all');
  assert.equal(allSlide.version, 2);
  assert.equal(allSlide.route, 'all/slides/4/reading.txt');

  const compound = parseResourceUri('docio://book.xlsx/recalculated/all/reading.txt');
  assert.equal(compound.sourceBasis, 'recalculated');
  assert.equal(compound.contentBasis, 'all');
  assert.equal(compound.route, 'recalculated/all/reading.txt');

  // Reversed compound basis order is normalized to <sourceBasis>/<contentBasis>.
  const reversed = parseResourceUri('docio://book.xlsx/all/recalculated/reading.txt');
  assert.equal(reversed.sourceBasis, 'recalculated');
  assert.equal(reversed.contentBasis, 'all');
  assert.equal(reversed.route, 'recalculated/all/reading.txt');
  assert.equal(reversed.canonicalUri, 'docio://book.xlsx/recalculated/all/reading.txt');

  // Legacy Word-only review/ basis and unsupported non-reading leaves under hidden/ or all/ are rejected.
  for (const invalid of [
    'docio://memo.docx/review/reading.txt',
    'docio://memo.docx/review/changes.txt',
    'docio://deck.pptx/hidden/index.txt',
    'docio://deck.pptx/all/issues.txt',
    'docio://deck.pptx/hidden/slides/1/image.png',
    'docio://deck.pptx/hidden/all/reading.txt',
  ]) {
    assert.throws(() => parseResourceUri(invalid), { code: 'DOCUMENT_INVALID_URI' }, invalid);
  }

  // Stage order and tool capability are validated before binding a source.
  assert.throws(() => compileQuery('deck.pptx | outline | hidden', { tool: 'read', caps }), /must come before 'outline'/u);
  assert.throws(() => compileQuery('notes.txt | outline | hidden', { tool: 'read', caps }), /must come before 'outline'/u);
  assert.throws(() => compileQuery('docio://deck.pptx | hidden | outline', { tool: 'read_image', caps }), /read_image does not support hidden/u);
  // Legacy arguments are rejected before any source is read.
  for (const legacy of [
    { file_path: 'docio://deck.pptx/all/reading.txt', content: 'visible' },
    { file_path: 'deck.pptx', view: 'outline', content: 'hidden' },
    { file_path: 'notes.txt', content: 'hidden' },
  ]) {
    assert.throws(() => parseReadQueryArgs(legacy, caps), { code: 'INVALID_ARGS', message: /put paths and stages in query/u });
  }
  assert.throws(() => validateExportOptions({ format: 'pdf', content: 'all' }), { code: 'INVALID_ARGS' });
  assert.throws(() => validateExportOptions({ format: 'png', content: 'hidden' }), { code: 'INVALID_ARGS' });
  assert.equal(validateExportOptions({ format: 'markdown', content: 'all' }).content, 'all');
});

test('content stages reject plain text and URI conflicts through the query path', async t => {
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'notes.txt'), 'plain text only\n');
  await writeFile(join(h.directory, 'contract.docx'), docx('<w:p><w:r><w:t>Public clause</w:t></w:r></w:p>'));
  const plainHidden = await h.call('read', { query: 'notes.txt | hidden' });
  assert.equal(plainHidden.isError, true);
  assert.equal(plainHidden.error.info.code, 'INVALID_ARGS');
  assert.match(plainHidden.error.message, /content applies only to documents/u);

  const mounted = await h.call('read', { query: 'contract.docx' });
  assert.equal(mounted.isError, false, JSON.stringify(mounted.error));
  for (const [query, pattern] of [
    ['docio://contract.docx/all | visible', /content="visible" conflicts with the all\/ resource URI/u],
    ['docio://contract.docx/all | hidden', /content="hidden" conflicts with the all\/ resource URI/u],
    ['docio://contract.docx/hidden | all', /content="all" conflicts with the hidden\/ resource URI/u],
  ]) {
    const conflict = await h.call('read', { query });
    assert.equal(conflict.isError, true, query);
    assert.equal(conflict.error.info.code, 'INVALID_ARGS', query);
    assert.match(conflict.error.message, pattern, query);
  }
  const imageHidden = await h.call('read_image', { query: 'docio://contract.docx/hidden' });
  assert.equal(imageHidden.isError, true);
  assert.equal(imageHidden.error.info.code, 'INVALID_ARGS');
  assert.match(imageHidden.error.message, /hidden\/ is a text content view and cannot be rendered as an image/u);
});

test('Word supports visible, hidden, and all modes across vanish, webHidden, specVanish, hidden drawings, and tracked revisions', async t => {
  const h = await hostHarness(t);
  const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
  const hiddenDrawing = `<w:r><w:drawing><wp:inline xmlns:wp="${WP}"><wp:docPr id="9" name="SecretBox" hidden="1"/>`
    + `<a:graphic xmlns:a="${A}"><a:graphicData uri="${WPS}"><wps:wsp xmlns:wps="${WPS}"><wps:txbx><w:txbxContent>`
    + `<w:p><w:r><w:t>Hidden textbox note</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  const body = '<w:p><w:r><w:t>Public clause</w:t></w:r>'
    + '<w:r><w:rPr><w:vanish/></w:rPr><w:t>Vanish secret</w:t></w:r>'
    + '<w:r><w:rPr><w:webHidden/></w:rPr><w:t>WebHidden secret</w:t></w:r>'
    + '<w:r><w:rPr><w:specVanish/></w:rPr><w:t>SpecVanish secret</w:t></w:r>'
    + hiddenDrawing + '</w:p>'
    + '<w:p><w:del w:id="2" w:author="Ada"><w:r><w:delText>Deleted clause</w:delText></w:r></w:del>'
    + '<w:ins w:id="3" w:author="Ben"><w:r><w:t>Inserted clause</w:t></w:r></w:ins></w:p>';
  await writeFile(join(h.directory, 'contract.docx'), docx(body));

  const visible = await h.call('read', { query: 'contract.docx' });
  assert.equal(visible.isError, false, JSON.stringify(visible.error));
  const visText = visible.content[0].text;
  assert.match(visText, /Public clause/);
  assert.match(visText, /Inserted clause/);
  assert.doesNotMatch(visText, /Vanish secret|WebHidden secret|SpecVanish secret|Hidden textbox note|Deleted clause|\[hidden text/);
  assert.match(visText, /\(Hidden: 3 hidden texts, 1 hidden drawing, 1 deleted revision, 1 tracked insertion · add stage hidden\)/);

  // Zero-hit search on visible text suggests adding the hidden stage.
  const miss = await h.call('read', { query: "contract.docx | rg -Fi 'Deleted clause'" });
  assert.equal(miss.isError, false);
  assert.match(miss.content[0].text, /Hidden content exists \(.*\) · add stage hidden/);

  // The hidden stage and docio://.../hidden return identical hidden items.
  const hiddenByParam = await h.call('read', { query: 'contract.docx | hidden' });
  assert.equal(hiddenByParam.isError, false, JSON.stringify(hiddenByParam.error));
  const hiddenText = hiddenByParam.content[0].text;
  assert.match(hiddenText, /Vanish secret/);
  assert.match(hiddenText, /WebHidden secret/);
  assert.match(hiddenText, /SpecVanish secret/);
  assert.match(hiddenText, /Hidden textbox note/);
  assert.match(hiddenText, /Deleted clause/);
  assert.doesNotMatch(hiddenText, /Public clause/);

  const hiddenByUri = await h.call('read', { query: 'docio://contract.docx/hidden' });
  assert.equal(hiddenByUri.isError, false, JSON.stringify(hiddenByUri.error));
  assert.deepEqual(hiddenByUri.value.lines, hiddenByParam.value.lines);

  // The all stage shows visible + hidden + revisions inline.
  const all = await h.call('read', { query: 'contract.docx | all' });
  assert.equal(all.isError, false, JSON.stringify(all.error));
  const allText = all.content[0].text;
  assert.match(allText, /Public clause/);
  assert.match(allText, /Vanish secret/);
  assert.match(allText, /Deleted clause/);
  assert.match(allText, /Inserted clause/);

  // Export respects the all and hidden content stages.
  const expAll = await h.call('export', { query: 'contract.docx | all', format: 'markdown', output: 'all.md' });
  assert.equal(expAll.isError, false, JSON.stringify(expAll.error));
  const expAllBody = await readFile(expAll.value.file.path, 'utf8');
  assert.match(expAllBody, /Public clause/);
  assert.match(expAllBody, /Deleted clause/);

  const expHidden = await h.call('export', { query: 'contract.docx | hidden', format: 'text', output: 'hidden.txt' });
  assert.equal(expHidden.isError, false, JSON.stringify(expHidden.error));
  const expHiddenBody = await readFile(expHidden.value.file.path, 'utf8');
  assert.match(expHiddenBody, /Vanish secret/);
  assert.doesNotMatch(expHiddenBody, /Public clause/);
});

test('PowerPoint isolates hidden shapes, hidden groups, and hidden slides while keeping them accessible via content modes', async t => {
  const h = await hostHarness(t);
  const deck = makePptx([{ text: 'Visible slide one' }, { text: 'Backup hidden slide', hidden: true }]);
  const files = zipSync(Object.fromEntries(
    Object.entries((await import('fflate')).unzipSync(deck)).map(([name, bytes]) => {
      if (name !== 'ppt/slides/slide1.xml') return [name, bytes];
      const xml = new TextDecoder().decode(bytes).replace(
        '</p:spTree>',
        '<p:sp><p:nvSpPr><p:cNvPr id="5" name="DraftBox" hidden="1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        + '<p:spPr><a:xfrm><a:off x="0" y="2000"/><a:ext cx="1000" cy="1000"/></a:xfrm></p:spPr>'
        + '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Hidden shape draft</a:t></a:r></a:p></p:txBody></p:sp>'
        + '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="6" name="OldGroup" hidden="1"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        + '<p:grpSpPr><a:xfrm><a:off x="0" y="3000"/><a:ext cx="1000" cy="1000"/><a:chOff x="0" y="0"/><a:chExt cx="1000" cy="1000"/></a:xfrm></p:grpSpPr>'
        + '<p:sp><p:nvSpPr><p:cNvPr id="7" name="ChildText"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        + '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="500"/></a:xfrm></p:spPr>'
        + '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Inherited group hidden</a:t></a:r></a:p></p:txBody></p:sp></p:grpSp></p:spTree>',
      );
      return [name, strToU8(xml)];
    }),
  ));
  await writeFile(join(h.directory, 'deck.pptx'), files);

  const visible = await h.call('read', { query: 'deck.pptx' });
  assert.equal(visible.isError, false, JSON.stringify(visible.error));
  assert.match(visible.content[0].text, /Visible slide one/);
  assert.doesNotMatch(visible.content[0].text, /Hidden shape draft|Inherited group hidden|Backup hidden slide/);
  assert.match(visible.content[0].text, /\(Hidden: 1 hidden slide, 2 hidden shapes/);

  const hidden = await h.call('read', { query: 'deck.pptx | hidden' });
  assert.equal(hidden.isError, false, JSON.stringify(hidden.error));
  assert.match(hidden.content[0].text, /Hidden shape draft/);
  assert.match(hidden.content[0].text, /Inherited group hidden/);
  assert.match(hidden.content[0].text, /Backup hidden slide/);
  assert.doesNotMatch(hidden.content[0].text, /Visible slide one/);

  const all = await h.call('read', { query: 'deck.pptx | all' });
  assert.equal(all.isError, false, JSON.stringify(all.error));
  assert.match(all.content[0].text, /Visible slide one/);
  assert.match(all.content[0].text, /Hidden shape draft/);
  assert.match(all.content[0].text, /\[Slide 2 \(hidden\)\]/);
  assert.match(all.content[0].text, /Backup hidden slide/);

  // Explicit page read of a hidden slide still delivers it with [Slide 2 (hidden)].
  const explicitHiddenSlide = await h.call('read', { query: 'deck.pptx | pages 2' });
  assert.equal(explicitHiddenSlide.isError, false, JSON.stringify(explicitHiddenSlide.error));
  assert.match(explicitHiddenSlide.content[0].text, /Backup hidden slide/);
});

test('Excel unifies zero-height/zero-width hidden detection and supports visible, hidden, and all modes on read and CSV export', async t => {
  const h = await hostHarness(t);
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const wb = Buffer.from(zipSync({
    '[Content_Types].xml': strToU8(
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
      + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
      + '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
      + '</Types>',
    ),
    '_rels/.rels': strToU8(`<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
    'xl/workbook.xml': strToU8(`<workbook xmlns="${NS}" xmlns:r="${REL}"><sheets><sheet name="Main" sheetId="1" r:id="rId1"/><sheet name="Secret" sheetId="2" state="hidden" r:id="rId2"/></sheets></workbook>`),
    'xl/_rels/workbook.xml.rels': strToU8(`<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>`),
    'xl/worksheets/sheet1.xml': strToU8(
      `<worksheet xmlns="${NS}">`
      + '<cols><col min="2" max="2" width="0"/></cols>'
      + '<sheetData>'
      + '<row r="1"><c r="A1" t="inlineStr"><is><t>Item</t></is></c><c r="B1" t="inlineStr"><is><t>ZeroWidthCol</t></is></c></row>'
      + '<row r="2" ht="0"><c r="A2" t="inlineStr"><is><t>ZeroHeightRow</t></is></c><c r="B2"><v>77</v></c></row>'
      + '<row r="3"><c r="A3" t="inlineStr"><is><t>VisibleRow</t></is></c><c r="B3"><v>42</v></c></row>'
      + '</sheetData></worksheet>',
    ),
    'xl/worksheets/sheet2.xml': strToU8(
      `<worksheet xmlns="${NS}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>HiddenSheetCell</t></is></c></row></sheetData></worksheet>`,
    ),
  }));
  await writeFile(join(h.directory, 'metrics.xlsx'), wb);

  const visible = await h.call('read', { query: 'metrics.xlsx' });
  assert.equal(visible.isError, false, JSON.stringify(visible.error));
  assert.match(visible.content[0].text, /VisibleRow/);
  assert.match(visible.content[0].text, /\[row 2 hidden\]/);
  assert.doesNotMatch(visible.content[0].text, /ZeroHeightRow|ZeroWidthCol|HiddenSheetCell/);
  assert.match(visible.content[0].text, /\(Hidden: 1 hidden sheet, 1 hidden row, 1 hidden col/);

  const hidden = await h.call('read', { query: 'metrics.xlsx | hidden' });
  assert.equal(hidden.isError, false, JSON.stringify(hidden.error));
  assert.match(hidden.content[0].text, /ZeroHeightRow/);
  assert.match(hidden.content[0].text, /ZeroWidthCol/);
  assert.match(hidden.content[0].text, /HiddenSheetCell/);
  assert.doesNotMatch(hidden.content[0].text, /VisibleRow/);

  const all = await h.call('read', { query: 'metrics.xlsx | all' });
  assert.equal(all.isError, false, JSON.stringify(all.error));
  assert.match(all.content[0].text, /VisibleRow/);
  assert.match(all.content[0].text, /ZeroHeightRow.*\[hidden\]/);
  assert.match(all.content[0].text, /HiddenSheetCell/);

  const csvVisible = await h.call('export', { query: 'metrics.xlsx | range Main', format: 'csv', output: 'vis.csv' });
  assert.equal(csvVisible.isError, false, JSON.stringify(csvVisible.error));
  assert.equal(await readFile(csvVisible.value.file.path, 'utf8'), 'Item\r\nVisibleRow\r\n');
  assert.match(csvVisible.content[0].text, /Excluded 1 hidden\/filtered row and 1 hidden column; add stage all to include them/);

  const csvAll = await h.call('export', { query: 'metrics.xlsx | all | range Main', format: 'csv', output: 'all.csv' });
  assert.equal(csvAll.isError, false, JSON.stringify(csvAll.error));
  assert.match(await readFile(csvAll.value.file.path, 'utf8'), /ZeroHeightRow,77/);
});

test('PDF separates non-scan invisible Tr=3 text, reads annotation /F hidden flags, and discloses closed OCG layers', async t => {
  const h = await hostHarness(t);
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const page = doc.addPage([400, 300]);
  page.drawText('Visible paragraph line', { x: 24, y: 220, size: 14, font });
  // Emit a second line with Tr=3 (invisible text render mode).
  const fontKey = page.node.normalizedEntries().Resources.lookup(PDFName.of('Font')).keys()[0];
  page.pushOperators(
    pushGraphicsState(),
    PDFOperator.of(PDFOperatorNames.BeginText),
    PDFOperator.of(PDFOperatorNames.SetFontAndSize, [fontKey, PDFNumber.of(12)]),
    PDFOperator.of(PDFOperatorNames.SetTextRenderingMode, [PDFNumber.of(3)]),
    PDFOperator.of(PDFOperatorNames.MoveText, [PDFNumber.of(24), PDFNumber.of(160)]),
    PDFOperator.of(PDFOperatorNames.ShowText, [PDFString.of('Invisible watermark text')]),
    PDFOperator.of(PDFOperatorNames.EndText),
    popGraphicsState(),
  );
  // Add a hidden AcroForm text field (F=2 Hidden).
  const form = doc.getForm();
  const hiddenField = form.createTextField('InternalCode');
  hiddenField.setText('SECRET-99');
  hiddenField.addToPage(page, { x: 24, y: 80, width: 120, height: 20 });
  const widgets = hiddenField.acroField.getWidgets();
  widgets[0].dict.set(PDFName.of('F'), PDFNumber.of(2));
  // Add an OCG layer configured OFF by default.
  const ocg = doc.context.obj({ Type: PDFName.of('OCG'), Name: PDFString.of('InternalMarks') });
  const ocgRef = doc.context.register(ocg);
  doc.catalog.set(PDFName.of('OCProperties'), doc.context.obj({
    OCGs: [ocgRef],
    D: { BaseState: PDFName.of('ON'), OFF: [ocgRef] },
  }));
  await writeFile(join(h.directory, 'layered.pdf'), Buffer.from(await doc.save()));

  const visible = await h.call('read', { query: 'layered.pdf' });
  assert.equal(visible.isError, false, JSON.stringify(visible.error));
  assert.match(visible.content[0].text, /Visible paragraph line/);
  assert.doesNotMatch(visible.content[0].text, /Invisible watermark text/);
  assert.match(visible.content[0].text, /\(Hidden: .*invisible text line.*hidden layer.*hidden form field/);

  const hidden = await h.call('read', { query: 'layered.pdf | hidden' });
  assert.equal(hidden.isError, false, JSON.stringify(hidden.error));
  assert.match(hidden.content[0].text, /\[hidden text\] Invisible watermark text/);
  assert.match(hidden.content[0].text, /\[hidden form\] InternalCode = SECRET-99/);
  assert.match(hidden.content[0].text, /\[Hidden PDF layers \(OCG\): InternalMarks\]/);
  assert.doesNotMatch(hidden.content[0].text, /Visible paragraph line/);

  const all = await h.call('read', { query: 'layered.pdf | all' });
  assert.equal(all.isError, false, JSON.stringify(all.error));
  assert.match(all.content[0].text, /Visible paragraph line/);
  assert.match(all.content[0].text, /\[hidden text\] Invisible watermark text/);
  assert.match(all.content[0].text, /InternalMarks/);

  const forms = await h.call('read', { query: 'docio://layered.pdf/forms.txt' });
  assert.equal(forms.isError, false, JSON.stringify(forms.error));
  assert.match(forms.content[0].text, /InternalCode = SECRET-99 \[hidden\]/);
});

test('PDF white text on blank paper stays out of visible reading and prose exports, white on blue stays visible', async t => {
  const h = await hostHarness(t);
  const doc = await PDFDocument.create();
  const page = doc.addPage([450, 300]);
  page.drawText('Worked example', { x: 25, y: 255, size: 18 });
  page.drawText('Later proof', { x: 30, y: 165, color: rgb(1,1,1), size: 15 });
  page.drawRectangle({ x: 18, y: 45, width: 200, height: 60, color: rgb(0,.2,.8) });
  page.drawText('Visible formula', { x: 30, y: 60, size: 15, color: rgb(1,1,1) });
  await writeFile(join(h.directory, 'contrast.pdf'), Buffer.from(await doc.save()));
  const file_path = 'contrast.pdf';
  const visible = await h.call('read', { query: file_path + ' | pages 1' });
  assert.equal(visible.isError, false, JSON.stringify(visible.error));
  assert.match(visible.content[0].text, /Worked example[\s\S]*Visible formula/u);
  assert.match(visible.content[0].text, /Hidden: 1 invisible text line.*add stage hidden/u);
  assert.doesNotMatch(visible.content[0].text, /Later proof/u);
  const hidden = await h.call('read', { query: file_path + ' | hidden | pages 1' });
  assert.match(hidden.content[0].text, /\[hidden text\] Later proof/u);
  assert.doesNotMatch(hidden.content[0].text, /Visible formula/u);
  for (const [format, ext] of [['text','txt'], ['html','html'], ['markdown','md']]) {
    const out = await h.call('export', { query: file_path, format, output: 'contrast.' + ext });
    assert.equal(out.isError, false, JSON.stringify(out.error));
    const body = await readFile(out.value.file.path, 'utf8');
    assert.doesNotMatch(body, /Later proof/u);
    assert.match(body, /Visible formula/u);
  }
});

test('Ebook separates static hidden elements and nonlinear chapters while exempting popup footnotes', async t => {
  const h = await hostHarness(t);
  const epub = Buffer.from(zipSync({
    mimetype: [strToU8('application/epub+zip'), { level: 0 }],
    'META-INF/container.xml': strToU8('<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="book.opf" media-type="application/oebps-package+xml"/></rootfiles></container>'),
    'book.opf': strToU8(
      '<package xmlns="http://www.idpf.org/2007/opf" version="3.0">'
      + '<metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Hidden Test</dc:title></metadata>'
      + '<manifest><item id="c1" href="c1.xhtml" media-type="application/xhtml+xml"/><item id="c2" href="c2.xhtml" media-type="application/xhtml+xml"/></manifest>'
      + '<spine><itemref idref="c1"/><itemref idref="c2" linear="no"/></spine></package>',
    ),
    'c1.xhtml': strToU8(
      '<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops">'
      + '<head><style>.gone { display: none; } .ghost { visibility: hidden; } aside { display: none; }</style></head>'
      + '<body><h1>Chapter 1</h1>'
      + '<p>Visible sentence<a href="#fn1">1</a>.</p>'
      + '<div hidden="hidden">HtmlHidden secret</div>'
      + '<p class="gone">DisplayNone secret</p>'
      + '<p class="ghost">VisibilityHidden secret</p>'
      + '<aside id="fn1" epub:type="footnote"><p>Popup footnote text</p></aside>'
      + '</body></html>',
    ),
    'c2.xhtml': strToU8(
      '<html xmlns="http://www.w3.org/1999/xhtml"><body><h1>Answer Key</h1><p>Nonlinear answer 42</p></body></html>',
    ),
  }));
  await writeFile(join(h.directory, 'book.epub'), epub);

  const visible = await h.call('read', { query: 'book.epub' });
  assert.equal(visible.isError, false, JSON.stringify(visible.error));
  assert.match(visible.content[0].text, /Visible sentence/);
  // Popup footnote referenced by body anchor must be preserved in visible reading!
  assert.match(visible.content[0].text, /Popup footnote text/);
  assert.doesNotMatch(visible.content[0].text, /HtmlHidden secret|DisplayNone secret|VisibilityHidden secret/);
  assert.match(visible.content[0].text, /\(Hidden: 3 hidden blocks, 1 nonlinear section/);

  const hidden = await h.call('read', { query: 'book.epub | hidden' });
  assert.equal(hidden.isError, false, JSON.stringify(hidden.error));
  assert.match(hidden.content[0].text, /\[hidden \(html-hidden\)\] HtmlHidden secret/);
  assert.match(hidden.content[0].text, /\[hidden \(display-none\)\] DisplayNone secret/);
  assert.match(hidden.content[0].text, /\[hidden \(visibility-hidden\)\] VisibilityHidden secret/);
  assert.match(hidden.content[0].text, /Nonlinear answer 42/);
  assert.doesNotMatch(hidden.content[0].text, /Visible sentence/);

  const all = await h.call('read', { query: 'book.epub | all' });
  assert.equal(all.isError, false, JSON.stringify(all.error));
  assert.match(all.content[0].text, /Visible sentence/);
  assert.match(all.content[0].text, /DisplayNone secret/);
  assert.match(all.content[0].text, /Nonlinear answer 42/);

  // Clean document with no hidden content returns a gentle message for content="hidden" and reuses visible for content="all".
  const cleanEpub = Buffer.from(zipSync({
    mimetype: [strToU8('application/epub+zip'), { level: 0 }],
    'META-INF/container.xml': strToU8('<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="book.opf" media-type="application/oebps-package+xml"/></rootfiles></container>'),
    'book.opf': strToU8('<package xmlns="http://www.idpf.org/2007/opf" version="3.0"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Clean</dc:title></metadata><manifest><item id="c1" href="c1.xhtml" media-type="application/xhtml+xml"/></manifest><spine><itemref idref="c1"/></spine></package>'),
    'c1.xhtml': strToU8('<html xmlns="http://www.w3.org/1999/xhtml"><body><p>Clean body only</p></body></html>'),
  }));
  await writeFile(join(h.directory, 'clean.epub'), cleanEpub);
  const cleanVis = await h.call('read', { query: 'clean.epub' });
  assert.doesNotMatch(cleanVis.content[0].text, /\(Hidden:/);
  const cleanHidden = await h.call('read', { query: 'clean.epub | hidden' });
  assert.equal(cleanHidden.isError, false, JSON.stringify(cleanHidden.error));
  assert.match(cleanHidden.content[0].text, /No hidden content in this document/);
  const cleanAll = await h.call('read', { query: 'clean.epub | all' });
  assert.equal(cleanAll.isError, false, JSON.stringify(cleanAll.error));
  assert.match(cleanAll.content[0].text, /Clean body only/);
});
