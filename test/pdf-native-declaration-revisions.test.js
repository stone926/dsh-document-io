import assert from 'node:assert/strict';
import test from 'node:test';
import { openPdfDeclarationSource } from '../dist/pdf/pdf-native-declaration-source.js';
import { openPdfiumDocument } from '../dist/pdf/pdfium-engine.js';
import { pdfDocumentBytes } from './pdf-native-fixture.js';

const startXref = pdf => Number(/startxref\s+(\d+)\s+%%EOF\s*$/.exec(pdf)[1]);
const indirect = (number, value, generation = 0) => `${number} ${generation} obj\n${value}\nendobj\n`;
const stream = (data, attributes = '') => `<< /Length ${data.length}${attributes} >>\nstream\n${data}\nendstream`;

function appendTable(pdf, number, entry, objects = '') {
  const offset = pdf.length + objects.length;
  return `${pdf}${objects}xref\n${number} 1\n${entry}\ntrailer\n<< /Size 20 /Root 1 0 R /Prev ${startXref(pdf)} >>\nstartxref\n${offset}\n%%EOF\n`;
}

const xrefEntry = (offset, generation = 0) => `${String(offset).padStart(10, '0')} ${String(generation).padStart(5, '0')} n `;
const textCommands = label => `/Span << /ActualText (${label}) >> BDC BT /F1 12 Tf 20 60 Td (X) Tj ET EMC`;

test('a free-list head generation outside the object range leaves live PDF references verifiable', async () => {
  const original = pdfDocumentBytes([[{ commands: textCommands('source') }]]).toString('latin1');
  const padded = original.replace('0000000000 65535 f', '0000000000 65536 f');
  assert.notEqual(original, padded);
  const source = await openPdfDeclarationSource(Buffer.from(padded, 'latin1'));
  assert.equal(source.readPage(1).actualText[0].text, 'source');
  for (const invalid of [padded.replace('65536 f', '65536 n'),
    padded.replace('00000 n', '65536 n'), appendTable(original, 5, '0000000000 65536 f ')]) {
    assert.equal(await openPdfDeclarationSource(Buffer.from(invalid, 'latin1')), undefined);
  }
});

test('incremental PDF reading follows the active xref when a contents object is reselected', async () => {
  const original = pdfDocumentBytes([[{ commands: textCommands('first') }]]).toString('latin1');
  const contentId = Number(/\/Contents (\d+) 0 R/.exec(original)[1]);
  const originalOffset = original.indexOf(`\n${contentId} 0 obj\n`) + 1;
  const revised = appendTable(original, contentId, xrefEntry(original.length), indirect(contentId, stream(textCommands('second'))));
  const reselected = appendTable(revised, contentId, xrefEntry(originalOffset));

  for (const [pdf, text] of [[revised, 'second'], [reselected, 'first']]) {
    const bytes = Buffer.from(pdf, 'latin1');
    const source = await openPdfDeclarationSource(bytes);
    assert.deepEqual(source?.readPage(1)?.actualText.map(span => span.text), [text]);
    const document = await openPdfiumDocument(bytes);
    try {
      const page = document.readPage(1);
      assert.equal(page.text, text);
      assert.equal(page.logical?.text, text);
    } finally {
      document.close();
    }
  }

  const freed = appendTable(revised, contentId, '0000000000 00001 f ');
  const source = await openPdfDeclarationSource(Buffer.from(freed, 'latin1'));
  assert.equal(source?.pageCount, 1);
  assert.equal(source.readPage(1), undefined);

  const higherGeneration = appendTable(original, contentId, xrefEntry(original.length, 1), indirect(contentId, stream(textCommands('second')), 1));
  const regressedGeneration = appendTable(higherGeneration, contentId, xrefEntry(originalOffset));
  assert.equal(await openPdfDeclarationSource(Buffer.from(regressedGeneration, 'latin1')), undefined);
});

function appendCompressedRevision(pdf, member, objectStream, xref, text, hybrid = false) {
  const object = text === undefined ? '' : indirect(objectStream, stream(`${member} 0 << /ActualText (${text}) >>`,
    ` /Type /ObjStm /N 1 /First ${String(member).length + 3}`));
  const offset = pdf.length + object.length;
  const width = 6;
  const rows = Buffer.alloc(text === undefined ? width : 2 * width);
  rows[0] = 2;
  rows.writeUInt32BE(objectStream, 1);
  if (object) {
    rows[width] = 1;
    rows.writeUInt32BE(pdf.length, width + 1);
  }
  const index = object ? `${member} 1 ${objectStream} 1` : `${member} 1`;
  const previous = startXref(pdf);
  const xrefStream = indirect(xref, stream(rows.toString('latin1'),
    ` /Type /XRef /Size 20 /W [1 4 1] /Index [${index}] /Root 1 0 R${hybrid ? '' : ` /Prev ${previous}`}`));
  const tail = hybrid
    ? `xref\n0 0\ntrailer\n<< /Size 20 /Root 1 0 R /Prev ${previous} /XRefStm ${offset} >>\nstartxref\n${offset + xrefStream.length}`
    : `startxref\n${offset}`;
  return `${pdf}${object}${xrefStream}${tail}\n%%EOF\n`;
}

test('xref stream revisions select the active compressed object member', async () => {
  const original = pdfDocumentBytes([[{ commands: '/Span /P BDC BT /F1 12 Tf 20 60 Td (X) Tj ET EMC' }]],
    { markedContentProperties: { P: '<< /ActualText (direct) >>' } }).toString('latin1').replace('%PDF-1.4', '%PDF-1.7');
  const member = Number(/\/P (\d+) 0 R/.exec(original)[1]);
  const first = appendCompressedRevision(original, member, 10, 11, 'compressed first');
  const second = appendCompressedRevision(first, member, 12, 13, 'compressed second');
  const reselected = appendCompressedRevision(second, member, 10, 14);
  const hybrid = appendCompressedRevision(original, member, 10, 11, 'hybrid', true);

  for (const [pdf, text] of [[first, 'compressed first'], [second, 'compressed second'], [reselected, 'compressed first'], [hybrid, 'hybrid']]) {
    const source = await openPdfDeclarationSource(Buffer.from(pdf, 'latin1'));
    assert.deepEqual(source?.readPage(1)?.actualText.map(span => span.text), [text]);
  }
});
