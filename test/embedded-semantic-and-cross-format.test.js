import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { rm } from 'node:fs/promises';
import test, { suite } from 'node:test';
import { strToU8, unzipSync, zipSync } from 'fflate';
import { DocumentService } from '../dist/document-service.js';
import { chooseEmbeddedSemanticName, withNumericSuffix } from '../dist/office/embedded-document-payload.js';
import { fixtureWorkbook } from '../scripts/fixture-workbook.mjs';
import { memorySource } from './core-facts-fixtures.js';
import { sharedWorkers, suiteConcurrency } from './helpers/worker-pool.js';
import { pdfDocumentBytes } from './pdf-native-fixture.js';
import { embeddedStream } from './embedded-equation-fixture.js';
import { docx } from './word-docx-fixture.js';
import { removeTemporaryWorkspace } from './workspace-temporary.js';

async function openService(workspace) {
  return new DocumentService({}, { ...await sharedWorkers.dependencies(), workspace });
}

const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const O = 'urn:schemas-microsoft-com:office:office';
const V = 'urn:schemas-microsoft-com:vml';
const DC = 'http://purl.org/dc/elements/1.1/';
const CP = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties';
const PNG_1X1 = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC', 'base64');

function withCoreTitle(zipBytes, title) {
  const files = unzipSync(zipBytes);
  files['docProps/core.xml'] = strToU8(
    `<cp:coreProperties xmlns:cp="${CP}" xmlns:dc="${DC}"><dc:title>${title}</dc:title></cp:coreProperties>`,
  );
  return Buffer.from(zipSync(files));
}

function pdfWithTitle(lines, title) {
  const base = pdfDocumentBytes([lines]);
  const text = base.toString('latin1');
  // Insert an Info dictionary with /Title right before trailer if straightforward, or append incremental update.
  // Simpler: build a minimal valid PDF or keep base for title-less and test /Title via info injection.
  const idx = text.lastIndexOf('trailer');
  if (idx < 0 || !title) return base;
  const infoMarker = `<< /Title (${title}) >>`;
  const patched = text.slice(0, idx) + text.slice(idx).replace('<<', `<< /Info ${infoMarker}`);
  return Buffer.from(patched, 'latin1');
}

function minimalPptxWithOle(oleEntries) {
  const rels = items => `<Relationships xmlns="${PKG}">${items.map(([id, type, target]) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
  const frames = oleEntries.map((entry, i) => `<p:graphicFrame>
    <p:nvGraphicFramePr><p:cNvPr id="${10 + i}" name="${entry.hostName ?? `Object ${i + 1}`}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
    <p:xfrm><a:off x="100" y="${200 + i * 250}"/><a:ext cx="600" cy="180"/></p:xfrm>
    <a:graphic><a:graphicData uri="${P}/ole">
      <p:oleObj progId="${entry.progId ?? 'Package'}" r:id="${entry.id}" showAsIcon="1"><p:embed/></p:oleObj>
    </a:graphicData></a:graphic></p:graphicFrame>`).join('');
  const slide = `<p:sld xmlns:p="${P}" xmlns:r="${R}" xmlns:a="${A}"><p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr/>
    ${frames}
  </p:spTree></p:cSld></p:sld>`;
  const files = {
    '[Content_Types].xml': strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/>
      <Default Extension="bin" ContentType="application/octet-stream"/>
      <Default Extension="pdf" ContentType="application/pdf"/>
      <Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>
      <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
      <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
    </Types>`),
    '_rels/.rels': strToU8(rels([['rId1', 'officeDocument', 'ppt/presentation.xml']])),
    'ppt/presentation.xml': strToU8(`<p:presentation xmlns:p="${P}" xmlns:r="${R}"><p:sldIdLst><p:sldId id="256" r:id="s1"/></p:sldIdLst></p:presentation>`),
    'ppt/_rels/presentation.xml.rels': strToU8(rels([['s1', 'slide', 'slides/slide1.xml']])),
    'ppt/slides/slide1.xml': strToU8(slide),
    'ppt/slides/_rels/slide1.xml.rels': strToU8(rels(oleEntries.map(entry => [entry.id, entry.relType ?? 'package', `../embeddings/${entry.partName}`]))),
  };
  for (const entry of oleEntries) {
    files[`ppt/embeddings/${entry.partName}`] = entry.bytes;
  }
  return Buffer.from(zipSync(files));
}

suite('embedded semantic and cross-format', { concurrency: suiteConcurrency(3) }, () => {

test('L1-L4 semantic naming precedence, placeholder filtering, no L5 position prefix, and numeric suffix formatting', () => {
  const digest = 'abcdef1234567890abcdef1234567890abcdef1234567890abcdef1234567890';
  // L1 wins over L2/L3/L4
  assert.equal(chooseEmbeddedSemanticName({
    format: 'xlsx', digest, originalFilename: 'Q4 Budget.xlsx', documentTitle: 'Title', hostTitle: 'Host', sheetNames: ['Revenue'],
  }), 'Q4 Budget.xlsx');
  // L2 wins over L3/L4 when L1 absent
  assert.equal(chooseEmbeddedSemanticName({
    format: 'docx', digest, documentTitle: 'Architecture Spec', hostTitle: 'Host',
  }), 'Architecture Spec.docx');
  // L3 wins when L2 is default placeholder
  assert.equal(chooseEmbeddedSemanticName({
    format: 'xlsx', digest, documentTitle: 'Book1', hostTitle: 'Sales Breakdown', sheetNames: ['Revenue'],
  }), 'Sales Breakdown.xlsx');
  // L4 wins when L3 is English or Chinese default placeholder
  assert.equal(chooseEmbeddedSemanticName({
    format: 'xls', digest, hostTitle: '图表 9', sheetNames: ['Sheet1', '赔率算法'],
  }), '赔率算法.xls');
  // Fallback to 6-char short fingerprint when all L1-L4 are absent or default placeholders
  assert.equal(chooseEmbeddedSemanticName({
    format: 'xls', digest, hostTitle: '对象 2', sheetNames: ['Chart1', 'Sheet1', '工作表1'],
  }), 'abcdef.xls');
  // Suffix formatting preserves extension
  assert.equal(withNumericSuffix('Budget.xlsx', 1), 'Budget.xlsx');
  assert.equal(withNumericSuffix('Budget.xlsx', 2), 'Budget-2.xlsx');
  assert.equal(withNumericSuffix('abcdef.xls', 3), 'abcdef-3.xls');
});

test('6-char short fingerprint stays permanently pinned across content edits and service restarts', async t => {
  const workspace = await sharedWorkers.workspace('pinned-short-fp');
  t.after(() => removeTemporaryWorkspace(workspace));

  const wbV1 = fixtureWorkbook([{ name: 'Sheet1', rows: [{ cells: ['Alpha', 1] }] }]);
  const wbV2 = fixtureWorkbook([{ name: 'Sheet1', rows: [{ cells: ['Alpha', 999] }] }]);
  const expectedFp = createHash('sha256').update(wbV1).digest('hex').slice(0, 6);
  const v2Fp = createHash('sha256').update(wbV2).digest('hex').slice(0, 6);
  assert.notEqual(expectedFp, v2Fp);

  const source = memorySource('deck.pptx', minimalPptxWithOle([
    { id: 'ole1', partName: 'oleObject1.xlsx', progId: 'Excel.Sheet.12', hostName: 'Object 1', bytes: wbV1 },
  ]));

  const service1 = await openService(workspace);
  try {
    const readV1 = await service1.readResource({ source, format: 'pptx', page: 1, limit: 100 });
    const textV1 = readV1.lines.map(l => l.text).join('\n');
    assert.ok(textV1.includes(`embedded/${expectedFp}.xlsx/versions/1`), textV1);
    const childV1 = await service1.readResource({
      source, format: 'xlsx',
      resourceUri: `docio://${readV1.source.mount}/embedded/${expectedFp}.xlsx/versions/1/reading.txt`,
    });
    assert.match(childV1.lines.map(l => l.text).join('\n'), /B1=1/);
  } finally {
    await service1.close();
  }

  // Mutate the embedded workbook bytes (new sha256) inside the same part and restart the service.
  source.replace(minimalPptxWithOle([
    { id: 'ole1', partName: 'oleObject1.xlsx', progId: 'Excel.Sheet.12', hostName: 'Object 1', bytes: wbV2 },
  ]));

  const service2 = await openService(workspace);
  try {
    const readV2 = await service2.readResource({ source, format: 'pptx', page: 1, limit: 100 });
    const textV2 = readV2.lines.map(l => l.text).join('\n');
    // Must retain the ORIGINAL 6-char fingerprint and bump to /versions/2 (never rename to v2Fp)!
    assert.ok(textV2.includes(`embedded/${expectedFp}.xlsx/versions/2`), textV2);
    assert.ok(!textV2.includes(v2Fp), textV2);
    const childV2 = await service2.readResource({
      source, format: 'xlsx',
      resourceUri: `docio://${readV2.source.mount}/embedded/${expectedFp}.xlsx/versions/2/reading.txt`,
    });
    assert.match(childV2.lines.map(l => l.text).join('\n'), /B1=999/);
  } finally {
    await service2.close();
  }
});

test('PPTX supports embedded PDF (raw and CFB CONTENTS stream) and auto-increments duplicate semantic names', async t => {
  const workspace = await sharedWorkers.workspace('pptx-pdf-ole');
  const service = await openService(workspace);
  t.after(async () => {
    await service.close();
    await removeTemporaryWorkspace(workspace);
  });

  const pdfA = pdfDocumentBytes([['Invoice Alpha Total 500']]);
  const pdfB = pdfDocumentBytes([['Contract Beta Clause 7']]);
  const cfbPdfB = embeddedStream('CONTENTS', pdfB);
  const wbDup1 = withCoreTitle(fixtureWorkbook([{ name: 'Sheet1', rows: [{ cells: ['One', 10] }] }]), 'Quarterly');
  const wbDup2 = withCoreTitle(fixtureWorkbook([{ name: 'Sheet1', rows: [{ cells: ['Two', 20] }] }]), 'Quarterly');

  const deck = minimalPptxWithOle([
    { id: 'pdf1', partName: 'attachment1.pdf', progId: 'AcroExch.Document.DC', hostName: 'Invoice Pack', bytes: pdfA },
    { id: 'pdf2', partName: 'oleObject2.bin', progId: 'AcroExch.Document.DC', hostName: 'Signed Contract', bytes: cfbPdfB, relType: 'oleObject' },
    { id: 'wb1', partName: 'wb1.xlsx', progId: 'Excel.Sheet.12', hostName: 'Object 3', bytes: wbDup1 },
    { id: 'wb2', partName: 'wb2.xlsx', progId: 'Excel.Sheet.12', hostName: 'Object 4', bytes: wbDup2 },
  ]);
  const source = memorySource('attachments.pptx', deck);

  const slide = await service.readResource({ source, format: 'pptx', page: 1, limit: 100 });
  const text = slide.lines.map(l => l.text).join('\n');
  assert.ok(text.includes('[embedded PDF docio://attachments.pptx/embedded/Invoice%20Pack.pdf/versions/1]'), text);
  assert.ok(text.includes('[embedded PDF docio://attachments.pptx/embedded/Signed%20Contract.pdf/versions/1]'), text);
  assert.ok(text.includes('[embedded XLSX docio://attachments.pptx/embedded/Quarterly.xlsx/versions/1'), text);
  assert.ok(text.includes('[embedded XLSX docio://attachments.pptx/embedded/Quarterly-2.xlsx/versions/1'), text);

  const readPdf1 = await service.readResource({
    source, format: 'pdf',
    resourceUri: 'docio://attachments.pptx/embedded/Invoice%20Pack.pdf/versions/1/reading.txt',
  });
  assert.match(readPdf1.lines.map(l => l.text).join('\n'), /Invoice Alpha Total 500/);

  const readPdf2 = await service.readResource({
    source, format: 'pdf',
    resourceUri: 'docio://attachments.pptx/embedded/Signed%20Contract.pdf/versions/1/reading.txt',
  });
  assert.match(readPdf2.lines.map(l => l.text).join('\n'), /Contract Beta Clause 7/);

  const readWb2 = await service.readResource({
    source, format: 'xlsx',
    resourceUri: 'docio://attachments.pptx/embedded/Quarterly-2.xlsx/versions/1/reading.txt',
  });
  assert.match(readWb2.lines.map(l => l.text).join('\n'), /A1="Two" B1=20/);
});

test('Word (DOCX) mounts readable embedded XLSX and PDF objects with source-grouped previews and index', async t => {
  const workspace = await sharedWorkers.workspace('word-embedded');
  const service = await openService(workspace);
  t.after(async () => {
    await service.close();
    await removeTemporaryWorkspace(workspace);
  });

  const embeddedBook = fixtureWorkbook([{ name: 'Budget', rows: [{ cells: ['Rent', 3200] }] }]);
  const embeddedPdf = embeddedStream('CONTENTS', pdfDocumentBytes([['Word Embedded PDF Receipt 888']]));

  const baseDocx = docx(
    `<w:p><w:r><w:t>Before embedded items</w:t></w:r></w:p>`
    + `<w:p><w:r><w:object>`
    + `<v:shape id="_x0000_i1025" style="width:100pt;height:40pt"><v:imagedata r:id="rImg1" o:title=""/></v:shape>`
    + `<o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" ShapeID="_x0000_i1025" r:id="rOle1"/>`
    + `</w:object></w:r></w:p>`
    + `<w:p><w:r><w:object>`
    + `<o:OLEObject Type="Embed" ProgID="AcroExch.Document.DC" r:id="rOle2"/>`
    + `</w:object></w:r></w:p>`,
  );
  const files = unzipSync(baseDocx);
  files['word/document.xml'] = strToU8(
    Buffer.from(files['word/document.xml']).toString('utf8').replace(
      '<w:document ',
      `<w:document xmlns:v="${V}" xmlns:o="${O}" `,
    ),
  );
  files['word/_rels/document.xml.rels'] = strToU8(
    `<Relationships xmlns="${PKG}">
      <Relationship Id="rImg1" Type="${R}/image" Target="media/preview1.png"/>
      <Relationship Id="rOle1" Type="${R}/oleObject" Target="embeddings/sheet1.xlsx"/>
      <Relationship Id="rOle2" Type="${R}/oleObject" Target="embeddings/doc2.bin"/>
    </Relationships>`,
  );
  files['word/media/preview1.png'] = PNG_1X1;
  files['word/embeddings/sheet1.xlsx'] = embeddedBook;
  files['word/embeddings/doc2.bin'] = embeddedPdf;

  const source = memorySource('memo.docx', Buffer.from(zipSync(files)));
  const reading = await service.readResource({ source, format: 'docx', limit: 100 });
  const body = reading.lines.map(l => l.text).join('\n');

  assert.match(body, /\[embedded XLSX docio:\/\/memo\.docx\/embedded\/Budget\.xlsx\/versions\/1; sheets: "Budget"; preview figures\/1\]/u);
  const pdfFp = createHash('sha256').update(pdfDocumentBytes([['Word Embedded PDF Receipt 888']])).digest('hex').slice(0, 6);
  assert.match(body, new RegExp(`\\[embedded PDF docio://memo\\.docx/embedded/${pdfFp}\\.pdf/versions/1\\]`));

  const childBook = await service.readResource({
    source, format: 'xlsx',
    resourceUri: 'docio://memo.docx/embedded/Budget.xlsx/versions/1/reading.txt',
  });
  assert.match(childBook.lines.map(l => l.text).join('\n'), /A1="Rent" B1=3200/);

  const childPdf = await service.readResource({
    source, format: 'pdf',
    resourceUri: `docio://memo.docx/embedded/${pdfFp}.pdf/versions/1/reading.txt`,
  });
  assert.match(childPdf.lines.map(l => l.text).join('\n'), /Word Embedded PDF Receipt 888/);

  const idx = await service.readResource({
    source, format: 'docx',
    resourceUri: `${reading.root}/embedded/index.txt`,
  });
  assert.equal(idx.lines.length, 2);
  assert.match(idx.lines[0].text, /Budget\.xlsx.*preview figures\/1/);
});

test('Excel (XLSX) mounts readable embedded PDF and DOCX oleObjects and clears uninterpreted oleObject diagnostics', async t => {
  const workspace = await sharedWorkers.workspace('xlsx-embedded');
  const service = await openService(workspace);
  t.after(async () => {
    await service.close();
    await removeTemporaryWorkspace(workspace);
  });

  const embeddedDoc = withCoreTitle(docx('<w:p><w:r><w:t>Audit Footnote Details</w:t></w:r></w:p>'), 'Audit Notes');
  const embeddedPdf = pdfDocumentBytes([['Signed Voucher #42']]);

  const baseBook = fixtureWorkbook([
    { name: 'Summary', rows: [{ cells: ['Total', 5000] }] },
  ]);
  const files = unzipSync(baseBook);
  const sheetKey = Object.keys(files).find(k => /^xl\/worksheets\/sheet\d+\.xml$/i.test(k));
  assert.ok(sheetKey);
  const sheetXml = Buffer.from(files[sheetKey]).toString('utf8');
  files[sheetKey] = strToU8(
    sheetXml.replace(
      '</worksheet>',
      `<oleObjects><oleObject progId="Word.Document.12" name="Audit Notes" r:id="rOle1"/><oleObject progId="AcroExch.Document.DC" name="Voucher 42" r:id="rOle2"/></oleObjects></worksheet>`,
    ).replace(
      '<worksheet ',
      `<worksheet xmlns:r="${R}" `,
    ),
  );
  const relKey = sheetKey.replace('xl/worksheets/', 'xl/worksheets/_rels/') + '.rels';
  files[relKey] = strToU8(
    `<Relationships xmlns="${PKG}">
      <Relationship Id="rOle1" Type="${R}/oleObject" Target="../embeddings/notes.docx"/>
      <Relationship Id="rOle2" Type="${R}/oleObject" Target="../embeddings/voucher.pdf"/>
    </Relationships>`,
  );
  files['xl/embeddings/notes.docx'] = embeddedDoc;
  files['xl/embeddings/voucher.pdf'] = embeddedPdf;

  const source = memorySource('ledger.xlsx', Buffer.from(zipSync(files)));
  const reading = await service.readResource({ source, format: 'xlsx', limit: 100 });
  const body = reading.lines.map(l => l.text).join('\n');

  assert.doesNotMatch(body, /objects not interpreted/u);
  assert.ok(body.includes('[embedded DOCX docio://ledger.xlsx/embedded/Audit%20Notes.docx/versions/1]'), body);
  assert.ok(body.includes('[embedded PDF docio://ledger.xlsx/embedded/Voucher%2042.pdf/versions/1]'), body);

  const readDoc = await service.readResource({
    source, format: 'docx',
    resourceUri: 'docio://ledger.xlsx/embedded/Audit%20Notes.docx/versions/1/reading.txt',
  });
  assert.match(readDoc.lines.map(l => l.text).join('\n'), /Audit Footnote Details/);

  const report = await service.exportResource({
    source, format: 'docx', exportFormat: 'json',
    resourceUri: 'docio://ledger.xlsx/embedded/Audit%20Notes.docx/versions/1/meta/report.json',
  });
  const { provenance } = JSON.parse(report.mainFiles[0].data);
  assert.equal(provenance.embedded.parentAlias, 'ledger.xlsx');
  assert.equal(provenance.embedded.depth, 1);
  assert.equal(provenance.source.origin, 'original');

  const readPdf = await service.readResource({
    source, format: 'pdf',
    resourceUri: 'docio://ledger.xlsx/embedded/Voucher%2042.pdf/versions/1/reading.txt',
  });
  assert.match(readPdf.lines.map(l => l.text).join('\n'), /Signed Voucher #42/);

  const idx = await service.readResource({
    source, format: 'xlsx',
    resourceUri: `${reading.root}/embedded/index.txt`,
  });
  assert.equal(idx.lines.length, 2);
  assert.match(idx.lines[0].text, /Sheet 1 object 1 \(DOCX\)/);
  assert.match(idx.lines[1].text, /Sheet 1 object 2 \(PDF\)/);
});

});
