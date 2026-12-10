import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { openPdfiumDocument } from '../dist/pdfium-engine.js';
import { extractNativePdf } from '../dist/pdf-native-extraction.js';
import { pdfiumRuntime } from '../dist/pdfium-engine-runtime.js';
import { pdfDocumentBytes } from './pdf-native-fixture.js';

function textAt(text, x, y, mode = 0) {
  return `BT /F1 16 Tf ${mode} Tr 1 0 0 1 ${x} ${y} Tm <${Buffer.from(text, 'latin1').toString('hex')}> Tj ET`;
}

async function readPage(bytes, password) {
  const document = await openPdfiumDocument(bytes, password);
  try { return document.readPage(1); } finally { document.close(); }
}

async function artifacts(t, bytes) {
  const root = await mkdtemp(join(tmpdir(), 'docio-pdf-bounds-'));
  t.after(() => rm(root, { recursive: true, force: true }));
  const file = join(root, 'source.pdf'), out = join(root, 'output');
  await writeFile(file, bytes);
  await extractNativePdf(file, out);
  const json = async name => JSON.parse(await readFile(join(out, name), 'utf8'));
  return { raw: (await json('raw.json')).pages[0], map: (await json('source-map.json')).lines,
    reading: await readFile(join(out, 'reading.txt'), 'utf8') };
}

test('effective page crop removes off-page text while retaining partially visible glyphs and in-crop OCR', async t => {
  const draw = [
    textAt('outside first', 70, 650), textAt('z~', 80, 350),
    textAt('outside middle', 450, 300), textAt('ocr', 80, 220, 3), textAt('outside last', 70, 40),
  ].join('\n');
  const options = { mediaBox: [0, 0, 600, 800], cropBox: [50, 100, 350, 450], unicode: { '7a': '𠀀', '7e': '\uf0b3' } };
  for (const rotation of [0, 90, 180, 270]) {
    const page = await readPage(pdfDocumentBytes([[{ commands: draw }]], { ...options, rotation }));
    assert.equal(page.text, '𠀀\uf0b3\r\nocr');
    assert.equal(page.characters.map(item => item.text).join(''), page.text);
    assert.deepEqual([page.width, page.height], rotation % 180 ? [350, 300] : [300, 350]);
    assert.equal(page.characters[0].horizontalBaseline, 350);
  }
  const projection = await artifacts(t, pdfDocumentBytes([[{ commands: draw }]], options));
  assert.equal(projection.map[1].unmappedPuaMarkers[0].sourceOffsetUtf16, 2);
  assert.equal(projection.reading, '[page 1]\n𠀀[U+F0B3]\nocr\n');

  const edge = { commands: textAt('ABC', 100, 400) };
  assert.equal((await readPage(pdfDocumentBytes([[edge]], { mediaBox: [0, 0, 105, 792] }))).text, 'A');
  const outside = await artifacts(t, pdfDocumentBytes([[edge]], { mediaBox: [0, 0, 33, 792] }));
  assert.equal(outside.raw.text, '');
  assert.equal(outside.reading, '[page 1]\n[visual-only page; image read required]\n');
});

test('graphics-state clipping follows nested paths and keeps subsequent drawing and OCR', async () => {
  const commands = [
    textAt('first', 50, 400), 'q 0 0 100 100 re W n', textAt('outside', 50, 580),
    'q 10 10 50 50 re W n', textAt('inner', 12, 30), 'Q', textAt('outer', 15, 78),
    'Q', textAt('ocr', 50, 360, 3),
  ].join('\n');
  const page = await readPage(pdfDocumentBytes([[{ commands }]]));
  assert.deepEqual(page.text.split('\r\n'), ['first', 'inner', 'outer', 'ocr']);
});

test('a translated form retains the intersection of its local path and the enclosing page graphics clip', async () => {
  const form = { box: [0, 0, 500, 500], matrix: [2, 0, 0, 2, 5, 5],
    commands: ['q 0 0 80 80 re W n', textAt('inside', 10, 30), textAt('local outside', 10, 150), 'Q',
      textAt('inherited outside', 10, 210)].join('\n') };
  const commands = `q 0 0 600 450 re W n 1 0 0 1 20 100 cm /Fm Do Q\n${textAt('body', 10, 50)}`;
  assert.equal((await readPage(pdfDocumentBytes([[{ commands }]], { form }))).text, 'inside\r\nbody');
});

test('characters omitted by the native range retain source indices and produce visible control escapes', async t => {
  const unicode = { '41': '𠀀', '42': '\u0002', '43': '\u0093', '44': '\u0085', '45': '\uf061', '46': '\u0003' };
  const bytes = pdfDocumentBytes([['ABCDEF']], { unicode, font: 'Symbol' });
  const { raw, reading, map } = await artifacts(t, bytes);
  assert.equal(raw.text, '𠀀\u0002\u0093\u0085\uf061\u0003');
  assert.equal(reading, '[page 1]\n𠀀<span data-pdf-encoding="unverified">\\u0002\\u0093\\u0085</span>Ε<span data-pdf-encoding="unverified">\\u0003</span>\n');
  assert.equal(raw.diagnostics.counts.controlCharacters, 4);
  assert.equal(raw.diagnostics.counts.unicodeMappingErrors, 3);
  const [proof] = map[1].puaMappings;
  assert.equal(proof.sourceOffsetUtf16, 5);
  assert.equal(proof.source.sourceCode, '45');
  assert.equal(proof.conflict, undefined);
  const only = await artifacts(t, pdfDocumentBytes([['B']], { unicode }));
  assert.equal(only.raw.text, '\u0002');
  assert.equal(only.reading, '[page 1]\n<span data-pdf-encoding="unverified">\\u0002</span>\n');
  assert.ok(only.raw.diagnostics.alerts.some(alert => alert.code === 'PDF_FONT_ENCODING_UNVERIFIED'));
  assert.equal(only.raw.diagnostics.semanticQuality, 'known-loss');
});

test('anomalous unused ToUnicode entries leave ordinary text intact and used disagreements stay local', async t => {
  const unused = { '71': '\u0002', '72': '\u0003', '73': '\u0004' };
  const fontEncoding = '/WinAnsiEncoding';
  const ordinary = await artifacts(t, pdfDocumentBytes([['AAA']], { fontEncoding, unicode: { ...unused, '41': 'A' } }));
  assert.equal(ordinary.raw.fontTrustIssues[0].reason, 'corrupt-tounicode');
  assert.equal(ordinary.reading, '[page 1]\nAAA\n');
  assert.ok(!ordinary.raw.diagnostics.alerts.some(alert => alert.code === 'PDF_FONT_ENCODING_UNVERIFIED'));

  const mixed = await artifacts(t, pdfDocumentBytes([['ABA']], { fontEncoding, unicode: { ...unused, '41': 'A', '42': 'C' } }));
  assert.equal(mixed.reading, '[page 1]\nA<span data-pdf-encoding="unverified">C</span>A\n');
  const [proof] = mixed.map[1].glyphReadings;
  assert.deepEqual([proof.sourceOffsetUtf16, proof.source.sourceCode, proof.declaredText, proof.encodingText], [1, '42', 'C', 'B']);
  assert.equal(mixed.raw.diagnostics.alerts.find(alert => alert.code === 'PDF_FONT_ENCODING_UNVERIFIED').count, 1);
});

async function encryptedPdf(userPassword) {
  const runtime = await pdfiumRuntime(), { api } = runtime;
  const bytes = pdfDocumentBytes([['readable']]);
  const input = runtime.alloc(bytes.length), size = runtime.alloc(8);
  let doc = runtime.nullPointer, output = runtime.nullPointer;
  try {
    runtime.mem.writeBytes(input, bytes);
    doc = api.FPDF_LoadMemDocument(input, bytes.length, '');
    assert.ok(doc);
    assert.equal(api.EPDF_SetEncryption(doc, userPassword, 'owner', -4), true);
    output = api.EPDF_SaveDocumentToOwnedBuffer(doc, 2, size);
    assert.ok(output);
    const length = runtime.view(size, 4).getUint32(0, true);
    return Buffer.from(runtime.mem.readBytes(output, length));
  } finally {
    if (output) api.EPDF_FreeBuffer(output);
    if (doc) api.FPDF_CloseDocument(doc);
    runtime.free(size);
    runtime.free(input);
  }
}

test('owner-only encryption opens without an argument while a nonempty user password is required', async () => {
  assert.equal((await readPage(await encryptedPdf(''))).text, 'readable');
  const protectedBytes = await encryptedPdf('open');
  await assert.rejects(readPage(protectedBytes), { code: 'DOCUMENT_ENCRYPTED' });
  await assert.rejects(readPage(protectedBytes, 'wrong'), { code: 'DOCUMENT_ENCRYPTED' });
  assert.equal((await readPage(protectedBytes, 'open')).text, 'readable');
});
