import assert from 'node:assert/strict';
import test from 'node:test';
import { loadPdfDeclarationLibrary } from '../dist/pdf/pdf-native-declaration-package.js';
import { PdfDeclarationFonts } from '../dist/pdf/pdf-native-declaration-objects.js';
import { bindPdfDeclarations } from '../dist/pdf/pdf-native-declaration-bind.js';
import { validatePdfDeclarations } from '../dist/pdf/pdf-declaration-validation.js';
import { decodePdfPua } from '../dist/pdf/pdf-native-pua.js';
import { withRecoveryMode } from '../dist/recovery-policy.js';

const { PDFDocument, PDFString } = loadPdfDeclarationLibrary();

const assignment = 'dup 88 /summationdisplay put';
const header = `%!PS-AdobeFont-1.0: TestMath
11 dict begin
/FontType 1 def /FontName /TestMath def
/Notice (a literal /Encoding 256 array does not define an encoding) def
% dup 88 /summationtext put
/Encoding 256 array 0 1 255 {1 index exch /.notdef put} for
dup 7 /custom put
${assignment}
readonly def currentdict end currentfile eexec\n`;

async function declaredFont({ program = header, charSet = '/custom/summationdisplay', pdfEncoding, mappings } = {}) {
  const { context } = await PDFDocument.create();
  const stream = context.register(context.flateStream(Buffer.from(program + 'private data'), { Length1: program.length }));
  const descriptor = context.register(context.obj({ Type: 'FontDescriptor', FontName: 'TestMath', Flags: 4, FontFile: stream,
    CharSet: PDFString.of(charSet) }));
  const font = { Type: 'Font', Subtype: 'Type1', BaseFont: 'TestMath', FontDescriptor: descriptor };
  if (pdfEncoding) font.Encoding = pdfEncoding;
  if (mappings) font.ToUnicode = context.register(context.flateStream(`begincmap
1 begincodespacerange <00><ff> endcodespacerange
${mappings.length} beginbfchar ${mappings.join(' ')} endbfchar endcmap`));
  const reference = context.register(context.obj(font));
  return new PdfDeclarationFonts().read(context, reference, 'F1');
}

function boundReading(font, { mapError = true, embedded = true, text = 'X', code = 88, programSha256 } = {}) {
  const character = { text, bbox: [1, 2, 8, 9], fontName: 'TestMath', textObjectIndex: 1, fontSize: 12,
    generated: false, unicodeMapError: mapError };
  const show = { index: 0, font, fontName: 'F1', streamId: '8 0 R', invocation: 'page', offset: 50, operator: 'Tj',
    strings: [{ bytes: Uint8Array.of(code), range: { start: 46, end: 49 } }] };
  const objects = { source: { pageId: '3 0 R', shows: [show], actualText: [] }, usesEmbeddedFont: () => embedded,
    embeddedFontSha256: () => programSha256 ?? font.type1?.program()?.sha256,
    shows: [{ path: [1], glyphs: [{ character, index: 0 }] }] };
  return bindPdfDeclarations(objects, [character], text, 500).logical;
}

test('a Type 1 built-in glyph definition recovers PUA through the matching program and exact operand', async () => {
  const font = await declaredFont({ program: header.replace(assignment, 'dup 88 /alpha put'), charSet: '/alpha', mappings: ['<58><E007>'] });
  const programSha256 = font.type1.program().sha256;
  const reading = boundReading(font, { text: '\ue007', mapError: false, programSha256 });
  assert.equal(reading.text, '\ue007');
  assert.equal(reading.declarations[0].kind, 'ToUnicode');
  assert.equal(decodePdfPua(reading.text, reading.characters).text, '[unknown symbol]');
  const projected = withRecoveryMode('heuristic', () => decodePdfPua(reading.text, reading.characters));
  assert.equal(projected.text, 'α');
  assert.equal(projected.audit.mappings[0].glyphName, 'alpha');
  assert.equal(projected.audit.mappings[0].rule, 'source-glyph-name');
  assert.equal(projected.audit.mappings[0].source.sourceCode, '58');
  const unverified = boundReading(font, { text: '\ue007', mapError: false, programSha256: '0'.repeat(64) });
  assert.equal(decodePdfPua(unverified.text, unverified.characters).text, '[unknown symbol]');
});

test('Type 1 embedded summation requires the program assignment, matching glyph inventory and a native mapping error', async () => {
  for (const mappings of [undefined, ['<41><0041>']]) {
    const font = await declaredFont({ mappings }), reading = boundReading(font);
    assert.equal(reading.text, '∑');
    assert.deepEqual(reading.characters[0].bbox, [1, 2, 8, 9]);
    assert.equal(reading.characters[0].unicodeMapError, false);
    const [record] = reading.declarations;
    assert.equal(record.kind, 'Type1Encoding');
    assert.equal(record.source.fontProgramId, font.type1.programId);
    assert.equal(record.source.programOffset, header.indexOf(assignment));
    assert.equal(record.source.sourceCode, '58');
    assert.equal(record.source.glyphName, 'summationdisplay');
    validatePdfDeclarations(reading.text, 'X', reading.declarations);
    assert.equal(boundReading(font, { mapError: false }), undefined);
    assert.equal(boundReading(font, { embedded: false }), undefined);
    assert.equal(boundReading(font, { code: 7 }), undefined);
  }
});

test('explicit and ambiguous Unicode declarations and PDF encoding overrides take precedence over the built-in font encoding', async () => {
  const mapped = boundReading(await declaredFont({ mappings: ['<58><0041>'] }));
  assert.equal(mapped.text, 'A');
  assert.equal(mapped.declarations[0].kind, 'ToUnicode');
  assert.equal(boundReading(await declaredFont({ mappings: ['<58><0041>', '<58><0042>'] })), undefined);
  assert.equal(boundReading(await declaredFont({ pdfEncoding: { Differences: [88, 'X'] } })), undefined);
});

test('Type 1 named parentheses recover native replacements and control characters at their original positions', async () => {
  const font = await declaredFont({ charSet: '/parenleftbig/parenrightbig',
    program: header.replace(assignment, 'dup 0 /parenleftbig put\ndup 1 /parenrightbig put') });
  for (const [code, text, expected] of [[0, '\uFFFD', '('], [1, '\u0001', ')']]) {
    const reading = boundReading(font, { code, text });
    assert.equal(reading.text, expected);
    assert.equal(reading.declarations[0].source.sourceCode, code.toString(16).padStart(2, '0'));
    validatePdfDeclarations(expected, text, reading.declarations);
  }
});

test('contradictory font declarations, inactive assignments and dynamic PostScript leave unknown codes intact', async () => {
  for (const patch of [
    { charSet: '/custom' },
    { program: header.replace('/FontName /TestMath def', '/FontName /OtherMath def') },
    { program: header.replace(assignment, '% ' + assignment) },
    { program: header.replace(assignment, '{ ' + assignment + ' } if') },
    { program: header.replace(assignment, assignment + '\ndup 88 /custom put') },
    { program: header.replace('readonly def currentdict', 'readonly def /Encoding StandardEncoding def currentdict') },
  ]) assert.equal(boundReading(await declaredFont(patch)), undefined);
});

test('Type 1 built-in TeX/AMS math glyph names recover C0 control bytes even without unicodeMapError', async () => {
  const program = header.replace(assignment, 'dup 2 /approxorequal put\ndup 15 /arrowhookleft put');
  const font = await declaredFont({ program, charSet: '/approxorequal/arrowhookleft' });
  const r1 = boundReading(font, { code: 2, text: '\u0002', mapError: false });
  assert.equal(r1.text, '≊');
  assert.equal(r1.declarations[0].kind, 'Type1Encoding');
  assert.equal(r1.declarations[0].source.glyphName, 'approxorequal');
  const r2 = boundReading(font, { code: 15, text: '\u000f', mapError: false });
  assert.equal(r2.text, '↪');
  assert.equal(r2.declarations[0].source.glyphName, 'arrowhookleft');
});

test('Type0 Identity-H CIDFontType0 and CIDFontType2 without ToUnicode or Unicode cmap are flagged unverified', async () => {
  const { context } = await PDFDocument.create();
  const makeType0 = (descendantSubtype, ordering, toUnicode) => {
    const descriptor = context.register(context.obj({ Type: 'FontDescriptor', FontName: 'SubsetFont', Flags: 4 }));
    const descendant = context.register(context.obj({
      Type: 'Font', Subtype: descendantSubtype, BaseFont: 'AAAAAA+SubsetFont',
      CIDSystemInfo: { Registry: PDFString.of('Adobe'), Ordering: PDFString.of(ordering), Supplement: 0 },
      FontDescriptor: descriptor,
    }));
    const dict = { Type: 'Font', Subtype: 'Type0', BaseFont: 'AAAAAA+SubsetFont', Encoding: 'Identity-H', DescendantFonts: [descendant] };
    if (toUnicode) dict.ToUnicode = context.register(context.flateStream(toUnicode));
    return new PdfDeclarationFonts().read(context, context.register(context.obj(dict)), 'C1');
  };
  assert.equal(makeType0('CIDFontType0', 'Identity').unverifiedEncoding, 'cid-identity-unmapped');
  assert.equal(makeType0('CIDFontType0', 'Identity', 'begincmap endcmap').unverifiedEncoding, 'cid-identity-unmapped');
  assert.equal(makeType0('CIDFontType2', 'Identity').unverifiedEncoding, 'cid-identity-unmapped');
  assert.equal(makeType0('CIDFontType0', 'GB1').unverifiedEncoding, undefined);
  assert.equal(makeType0('CIDFontType0', 'Identity', 'begincmap\n1 begincodespacerange <0000><ffff> endcodespacerange\n1 beginbfchar <0001><4E00> endbfchar\nendcmap').unverifiedEncoding, undefined);
});

