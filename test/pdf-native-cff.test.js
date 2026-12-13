import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { DEFAULT_CONFIG } from '../dist/config.js';
import { readPdfCffFont } from '../dist/pdf-native-cff.js';
import { bindPdfDeclarations } from '../dist/pdf-native-declaration-bind.js';
import { loadPdfDeclarationLibrary } from '../dist/pdf-native-declaration-package.js';
import { PdfDeclarationFonts } from '../dist/pdf-native-declaration-objects.js';
import { validCffGlyphEvidence, validatePdfDeclarations } from '../dist/pdf-declaration-validation.js';
import { pdfInlineStyles, renderPdfInlineStyles } from '../dist/pdf-native-inline-styles.js';
import { decodePdfPua } from '../dist/pdf-native-pua.js';
import { extractNativePdf } from '../dist/pdf-native-extraction.js';
import { validateResult } from '../dist/validate-result.js';
import { openPdfiumDocument } from '../dist/pdfium-engine.js';
import { decodePdfSymbolControlBytes } from '../dist/pdf-native-source.js';
import { pdfDocumentBytes } from './pdf-native-fixture.js';
import { withRecoveryMode } from '../dist/recovery-policy.js';

const { PDFDocument, PDFString } = loadPdfDeclarationLibrary();
const header = [1, 0, 4, 4];
const uint16 = n => [n >> 8, n & 255];
function index(parts) {
  if (!parts.length) return Buffer.from([0, 0]);
  const offsets = [1];
  for (const part of parts) offsets.push(offsets.at(-1) + part.length);
  return Buffer.concat([Buffer.from([...uint16(parts.length), 2, ...offsets.flatMap(uint16)]), ...parts.map(part => Buffer.from(part))]);
}
function cff({ fontName = 'TestCff', charset = [0, 1, 135, 0, 34], charsetId,
  strings = ['alpha'], encoding = [0, 2, 2, 65], encodingId, glyphCount = 3, cid = false } = {}) {
  const name = index([fontName]);
  const customNames = index(strings);
  const topDict = (charsetOffset, encodingOffset, charStringsOffset) => index([[
    28, ...uint16(charsetId ?? charsetOffset), 15,
    28, ...uint16(encodingId ?? encodingOffset), 16,
    28, ...uint16(charStringsOffset), 17, ...(cid ? [139, 139, 139, 12, 30] : []),
  ]]);
  const data = header.length + name.length + topDict(0, 0, 0).length + customNames.length + 2;
  const charsetBytes = Buffer.from(charsetId === undefined ? charset : []);
  const encodingBytes = Buffer.from(encodingId === undefined ? encoding : []);
  const dict = topDict(data, data + charsetBytes.length, data + charsetBytes.length + encodingBytes.length);
  const glyph = [139, 139, 21, 247, 50, 139, 5, 139, 247, 50, 5, 251, 50, 139, 5, 14];
  return Buffer.concat([Buffer.from(header), name, dict, customNames, index([]), charsetBytes, encodingBytes,
    index(Array.from({ length: glyphCount }, () => glyph))]);
}

function openTypeCff(program) {
  const bytes = Buffer.alloc(28 + program.length);
  bytes.write('OTTO', 0);
  bytes.writeUInt16BE(1, 4);
  bytes.write('CFF ', 12);
  bytes.writeUInt32BE(28, 20);
  bytes.writeUInt32BE(program.length, 24);
  program.copy(bytes, 28);
  return bytes;
}

async function declare({ program = cff(), pdfEncoding, format = 'Type1C', charSet, flags = 4, mappings, ordering = 'T1UV' } = {}) {
  const { context } = await PDFDocument.create();
  const dict = { Type: 'FontDescriptor', FontName: 'TestCff', Flags: flags };
  if (program) dict.FontFile3 = context.register(context.flateStream(program, { Subtype: format }));
  if (charSet) dict.CharSet = PDFString.of(charSet);
  const font = { Type: 'Font', Subtype: 'Type1', BaseFont: 'TestCff', FontDescriptor: context.register(context.obj(dict)) };
  if (pdfEncoding) font.Encoding = pdfEncoding;
  if (mappings) font.ToUnicode = context.register(context.flateStream(`begincmap
/CIDSystemInfo << /Registry (Adobe) /Ordering (${ordering}) /Supplement 0 >> def
1 begincodespacerange <00><FF> endcodespacerange
${mappings.length} beginbfchar ${mappings.join(' ')} endbfchar endcmap`));
  return new PdfDeclarationFonts().read(context, context.register(context.obj(font)), 'F1');
}

function readBound(font, code, digest, text = '\ufffd', mapError = true) {
  const character = { text, fontName: 'TestCff', textObjectIndex: 1, bbox: [0, 0, 10, 10], fontSize: 10, unicodeMapError: mapError };
  const show = { font, index: 0, fontName: 'F1', streamId: '1 0 R', invocation: 'page', operator: 'Tj', offset: 5,
    strings: [{ bytes: Uint8Array.of(code), range: { start: 0, end: 4 } }] };
  const objects = { source: { pageId: '5 0 R', shows: [show], actualText: [] },
    shows: [{ path: [1], glyphs: [{ character, index: 0 }] }], embeddedFontSha256: () => digest };
  return { character, logical: bindPdfDeclarations(objects, [character], text, 500).logical };
}
const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');

test('CFF uses bounds-checked indexes, glyph SIDs, predefined tables, ranges, and encoding supplements', () => {
  for (const charset of [[0, 1, 135, 0, 34], [1, 1, 135, 0, 0, 34, 0], [2, 1, 135, 0, 0, 0, 34, 0, 0]]) {
    const program = cff({ charset, encoding: [0x81, 1, 2, 1, 1, 65, 0, 34] });
    const font = readPdfCffFont(program);
    assert.deepEqual(font.glyphNames, ['.notdef', 'alpha', 'A']);
    assert.deepEqual([...font.builtinEncoding], [[2, 1], [3, 2], [65, 2]]);
    for (let length = 0; length < program.length; length++) assert.equal(readPdfCffFont(program.subarray(0, length)), undefined);
  }
  const iso = readPdfCffFont(cff({ charsetId: 0, encodingId: 0 }));
  assert.deepEqual(iso.glyphNames, ['.notdef', 'space', 'exclam']);
  assert.deepEqual([...iso.builtinEncoding], [[32, 1], [33, 2]]);
  for (const charsetId of [1, 2]) {
    const expert = readPdfCffFont(cff({ charsetId, encodingId: 1 }));
    assert.equal(expert.glyphNames[1], 'space');
    assert.equal(expert.builtinEncoding.get(32), 1);
  }
  assert.deepEqual(readPdfCffFont(cff({ cid: true })), { isCidKeyed: true });
  for (const patch of [{ charset: [0, 1, 135, 1, 135] }, { encoding: [0, 2, 2, 2] }, { encoding: [0x80, 0, 1, 2, 4, 0] },
    { charset: [1, 1, 135, 3] }, { encoding: [1, 1, 255, 1] }, { glyphCount: 0 }]) {
    assert.equal(readPdfCffFont(cff(patch)), undefined);
  }
});

test('CFF evidence uses PDF Differences then the PDF base, and verifies the embedded program identity', async () => {
  const cases = [
    { program: cff(), expected: 'α', code: 2, encoding: 'cff-builtin' },
    { program: cff(), expected: 'A', code: 2, encoding: 'differences', pdfEncoding: { Differences: [2, 'A'] } },
    { program: cff({ encoding: [0, 2, 65, 2] }), expected: 'A', code: 65, encoding: 'pdf-base', pdfEncoding: 'WinAnsiEncoding' },
    { program: openTypeCff(cff()), format: 'OpenType', expected: 'α', code: 2, encoding: 'cff-builtin' },
  ];
  for (const fixture of cases) {
    const font = await declare(fixture), digest = sha256(fixture.program);
    const mode = fixture.expected === 'α' ? 'heuristic' : 'strict';
    if (mode === 'heuristic') assert.equal(readBound(font, fixture.code, digest).logical, undefined);
    const reading = withRecoveryMode(mode, () => readBound(font, fixture.code, digest).logical);
    assert.equal(reading.text, fixture.expected);
    assert.deepEqual(reading.characters[0].bbox, [0, 0, 10, 10]);
    const [declaration] = reading.declarations;
    assert.equal(declaration.kind, 'CffEncoding');
    assert.equal(declaration.source.cffEncoding, fixture.encoding);
    assert.equal(declaration.source.embeddedFontSha256, digest);
    validatePdfDeclarations(reading.text, '\ufffd', reading.declarations, undefined, mode);
    assert.equal(readBound(font, fixture.code, '0'.repeat(64)).logical, undefined);
    assert.equal(readBound(font, fixture.code, digest, 'X', false).logical, undefined);
    for (const source of [{ cffGlyphId: 0 }, { embeddedFontSha256: '' }, { glyphName: 'B' }, { cffEncoding: 'guess' }]) {
      assert.throws(() => validatePdfDeclarations(reading.text, '\ufffd',
        [{ ...declaration, source: { ...declaration.source, ...source } }]), { code: 'DOCUMENT_WORKER_PROTOCOL' });
    }
  }
  const program = cff(), digest = sha256(program);
  for (const pdfEncoding of ['MacRomanEncoding', { BaseEncoding: 'Unknown' }, { Differences: [2, '.notdef'] },
    { Differences: [2, 'B'] }]) {
    assert.equal(readBound(await declare({ program, pdfEncoding }), 2, digest).logical, undefined);
  }
  const declared = await declare({ program, mappings: ['<02> <0042>'] });
  assert.equal(readBound(declared, 2, digest).logical.text, 'B');
  const pua = await declare({ program, mappings: ['<02> <E100>'] });
  const result = readBound(pua, 2, digest, '\ue100', false).logical;
  assert.equal(decodePdfPua(result.text, result.characters).text, '[U+E100]');
  const projected = withRecoveryMode('heuristic', () => decodePdfPua(result.text, result.characters));
  assert.equal(projected.text, 'α');
  assert.equal(projected.audit.mappings[0].rule, 'source-glyph-name');
  assert.equal(validCffGlyphEvidence(projected.audit.mappings[0], projected.text), true);
});

test('the font audit detects omitted opaque codes and uses the encoded bytes after PDF overrides', async () => {
  const program = cff({ strings: ['H11005', 'C25'], charset: [1, 1, 135, 1, 0, 34, 0], glyphCount: 4,
    encoding: [0, 3, 53, 54, 65] });
  const pdfEncoding = { Differences: [1, 'H11005', 'C25', 65, 'A'] };
  assert.equal((await declare({ program, pdfEncoding })).unverifiedEncoding, 'symbolic-opaque-glyph-names');
  const partial = await declare({ program, pdfEncoding, mappings: ['<41> <0041>'] });
  assert.equal(partial.unverifiedEncoding, 'partial-symbolic-tounicode');
  assert.equal(partial.cff.codeToName.get(1), 'H11005');
  const explicitBase = { BaseEncoding: 'WinAnsiEncoding', Differences: pdfEncoding.Differences };
  const partialOne = { program, pdfEncoding: explicitBase, mappings: ['<41> <0041>', '<01> <002B>'] };
  assert.equal((await declare(partialOne)).unverifiedEncoding, 'partial-symbolic-tounicode');
  assert.equal((await declare({ ...partialOne, ordering: 'UCS' })).unverifiedEncoding, undefined);
  assert.equal((await declare({ ...partialOne, mappings: [...partialOne.mappings, '<02> <2212>'] })).unverifiedEncoding, undefined);
  assert.equal((await declare({ ...partialOne, flags: 32 })).unverifiedEncoding, undefined);
  assert.equal((await declare({ program: null, charSet: '/uni03B1/C25', pdfEncoding: { Differences: [2, 'uni03B1'] } })).unverifiedEncoding,
    'symbolic-opaque-glyph-names');
  assert.equal((await declare({ program: cff(), charSet: '/A/alpha/summationdisplay' })).unverifiedEncoding, undefined);
});

test('bound explicit Unicode CFF names are conventional and Zapf-only names are scoped', async () => {
  for (const [name, expected] of [['uni03B1', 'α'], ['a1', '[U+E100]']]) {
    const program = cff({ strings: [name] });
    const font = await declare({ program, mappings: ['<02> <E100>'] });
    for (const mode of ['strict', 'heuristic']) {
      const decoded = withRecoveryMode(mode, () => {
        const { logical } = readBound(font, 2, sha256(program), '\ue100', false);
        return decodePdfPua(logical.text, logical.characters);
      });
      assert.equal(decoded.text, expected);
      if (name === 'uni03B1') assert.equal(decoded.audit.mappings[0].recovery.derivation, 'conventional-mapping');
    }
  }
});

test('CFF glyph resolution distinguishes a missing glyph from an unverified font program', async () => {
  const program = cff();
  const { cff: encoding } = await declare({ program, pdfEncoding: { Differences: [2, 'B', '.notdef'] } });
  const digest = sha256(program);
  for (const code of [2, 3, 255]) {
    assert.deepEqual(encoding.resolveGlyph(code, digest), { kind: 'notdef' });
    assert.deepEqual(encoding.resolveGlyph(code, '0'.repeat(64)), { kind: 'unverified' });
  }
  const { cff: unavailable } = await declare({ program: program.subarray(0, 8) });
  assert.deepEqual(unavailable.resolveGlyph(2, digest), { kind: 'unverified' });
});

test('unverified font spans retain isolated replacement and control glyphs through inline styling', () => {
  const text = 'R\u0001H\ufffd';
  const glyphs = [...text].map((character, index) => ({ text: character, fontSize: 12, unverifiedFontId: index % 2 ? '1 0 R' : undefined }));
  assert.equal(renderPdfInlineStyles(text, pdfInlineStyles(text, glyphs, [], 100)).text,
    'R<span data-pdf-encoding="unverified">\u0001</span>H<span data-pdf-encoding="unverified">\ufffd</span>');
});

test('PDFium and the artifact validator bind a CFF private-use mapping to the PDF operand and font stream', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'docio-cff-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const source = join(directory, 'font.pdf');
  const program = cff();
  await writeFile(source, pdfDocumentBytes([['a']], {
    unicode: { 61: '\ue100' }, font: 'TestCff', embeddedFont: { data: program, format: 'cff' },
  }));
  const strictOutput = join(directory, 'strict');
  const strictMetadata = await extractNativePdf(source, strictOutput, DEFAULT_CONFIG, 1);
  assert.equal(await readFile(join(strictOutput, strictMetadata.artifacts.view), 'utf8'), '[page 1]\n[U+E100]\n');
  const config = { ...DEFAULT_CONFIG, recoveryMode: 'heuristic' };
  const metadata = await withRecoveryMode('heuristic', () => extractNativePdf(source, join(directory, 'reading'), config, 1));
  const artifacts = Object.fromEntries(await Promise.all(Object.values(metadata.artifacts).map(async name =>
    [name, await readFile(join(directory, 'reading', name))])));
  validateResult('pdf_text_page', metadata, artifacts, config, 'pdf', 1);
  assert.throws(() => validateResult('pdf_text_page', metadata, artifacts, DEFAULT_CONFIG, 'pdf', 1), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  assert.equal(artifacts['reading.txt'].toString(), '[page 1]\nα\n');
  const { lines } = JSON.parse(artifacts['source-map.json']);
  const [mapping] = lines[1].puaMappings;
  assert.equal(mapping.cffEncoding, 'differences');
  assert.equal(mapping.cffGlyphId, 1);
  assert.equal(mapping.source.sourceCode, '61');
  assert.equal(mapping.embeddedFontSha256, sha256(program));
  const { pages } = JSON.parse(artifacts['diagnostics.json']);
  assert.ok(!pages[0].alerts.some(alert => alert.code === 'SYMBOL_PUA_DECODED'));
});

test('a same-named Symbol CFF missing its Differences glyph leaves the private-use character unresolved', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'docio-cff-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const source = join(directory, 'font.pdf');
  const program = cff({ fontName: 'Symbol', charset: [0, 0, 34, 0, 35], strings: [] });
  assert.deepEqual(readPdfCffFont(program).glyphNames, ['.notdef', 'A', 'B']);
  const bytes = pdfDocumentBytes([['a']], {
    unicode: { 61: '\ue100' }, font: 'Symbol', embeddedFont: { data: program, format: 'cff' },
  });
  await writeFile(source, bytes);
  const output = join(directory, 'reading');
  const metadata = await extractNativePdf(source, output, DEFAULT_CONFIG, 1);
  const artifacts = Object.fromEntries(await Promise.all(Object.values(metadata.artifacts).map(async name =>
    [name, await readFile(join(output, name))])));
  validateResult('pdf_text_page', metadata, artifacts, DEFAULT_CONFIG, 'pdf', 1);
  assert.equal(artifacts['reading.txt'].toString(), '[page 1]\n[U+E100]\n');
  const { lines } = JSON.parse(artifacts['source-map.json']);
  assert.equal(lines[1].puaMappings, undefined);
  assert.equal(lines[1].unmappedPuaMarkers[0].reason, 'embedded-font-notdef');
});

test('embedded CFF symbol labels and control bytes require a bound source glyph', async () => {
  for (const [font, point] of [['Symbol', '\uf061'], ['Wingdings', '\u009f']]) {
    const bytes = pdfDocumentBytes([['a']], {
      unicode: { 61: point }, font, embeddedFont: { data: cff({ fontName: font }), format: 'cff' },
    });
    const doc = await openPdfiumDocument(bytes, undefined, null);
    try {
      const page = doc.readPage(1);
      assert.equal(page.text, point);
      if (font === 'Symbol') {
        assert.equal(page.characters[0].font.embeddedFontFormat, 'cff');
        const { text, audit } = decodePdfPua(page.text, page.characters);
        assert.equal(text, '[U+F061]');
        assert.equal(audit.unmapped[0].reason, 'unverified-embedded-font-glyph');
      } else {
        assert.equal(page.characters[0].cffGlyphCheck, true);
        assert.equal(decodePdfSymbolControlBytes(page.text, page.characters).replacements.size, 0);
      }
    } finally {
      doc.close();
    }
  }
});
