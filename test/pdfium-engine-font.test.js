import assert from 'node:assert/strict';
import { withRecoveryMode } from '../dist/recovery-policy.js';
import { createHash } from 'node:crypto';
import test from 'node:test';
import { createPdfRuntime, NULL_PTR } from '@embedpdf/engine-runtime';
import { openPdfiumDocument } from '../dist/pdf/pdfium-engine.js';
import { PdfiumRuntime, pdfiumRuntime } from '../dist/pdf/pdfium-engine-runtime.js';
import { pdfiumBaseFont, pdfiumFontEvidence } from '../dist/pdf/pdfium-engine-font.js';
import { decodePdfPua } from '../dist/pdf/pdf-native-pua.js';
import { pdfDocumentBytes } from './pdf-native-fixture.js';

const cffPrograms = {
  'Symbol-Regular': 'AQAEAQABAQEPU3ltYm9sLVJlZ3VsYXIAAQEBGfgcAvgdA/gYBLOL+Jz5HgXhD4v3FRLmEQADAQEGFBphbHBoYVN5bWJvbCBSZWd1bGFyU3ltYm9sAAAAACIBhwADAQEEEiD47A747LMW94T5HveE/R4FDvjssxb3hPke94T9HgUO',
  Spoofed: 'AQAEAQABAQEIU3Bvb2ZlZAABAQEZ+BwC+B0D+BgEs4v4nPkeBdoPi/cOEt8RAAMBAQYUGmFscGhhU3ltYm9sIFJlZ3VsYXJTeW1ib2wAAAAAIgGHAAMBAQQSIPjsDvjssxb3hPke94T9HgUO+OyzFveE+R73hP0eBQ4=',
};

const privateProgram = Buffer.from([
  'bab431ea06bb0a1031e1aa11919e714ac69ac9aaf07fbf43d361eb446c2f92b2531374618457b9dd37fc3064904cc8dcee3c4d86d2a073fb1d08c29f38b2308fd39',
  '5a3e8969e702a48ca6035f511bb425d157f69752b49ce44a556d7985285566b5149bd288954fdc86f617565ff338fec59a936a91dcdc4df3b5d3647c9c40347f6d1',
  '40183f6096793ea58d4f0cd6c1f07532751172401e5a0557007fd1176f57238827429dd866c8652e97d366925f96b99730bab0479705dedfeb84a15a254bff081ed87',
  '17238451fb5c3847e3537e05cff7d982bceb8f2c953e73715544ba22f013eac8c33c66afa75242cf1114f4b605f21c4155d650011287479114c7a38e158cfd48e32f',
  '5cc6b280f56261407f3ec898db9d5610923faa217b7f760a580e558e74cdafd8b3090b418df71b27e726675381a8e7069',
].join(''), 'hex');

function type1Font(format, postScriptName) {
  const publicProgram = Buffer.from(`%!FontType1-1.1: ${postScriptName}
% FontName /Symbol-Regular is available in this comment and notice as a decoy.
13 dict dup begin
/FontName /${postScriptName} def
/PaintType 0 def
/FontType 1 def
/FontMatrix [0.001 0 0 0.001 0 0] def
/FontBBox [0 -200 600 800] def
/Encoding 256 array
0 1 255 {1 index exch /.notdef put} for
dup 65 /A put
dup 97 /alpha put
def
/FontInfo 7 dict dup begin
/Notice (/FontName /Symbol-Regular def) def
/FullName (Symbol Regular) def
/FamilyName (Symbol) def
/Weight (Regular) def
end def
end
currentfile eexec\n`, 'ascii');
  const tail = Buffer.from(`\n${'0'.repeat(64).concat('\n').repeat(8)}cleartomark\n%%EOF\n`, 'ascii');
  if (format === 'pfa') {
    const encoded = Buffer.from(privateProgram.toString('hex'), 'ascii');
    return { format, data: Buffer.concat([publicProgram, encoded, tail]), lengths: [publicProgram.length, encoded.length, tail.length] };
  }
  const segment = (kind, data) => {
    const header = Buffer.from([0x80, kind, 0, 0, 0, 0]);
    header.writeUInt32LE(data.length, 2);
    return Buffer.concat([header, data]);
  };
  const segments = [segment(1, publicProgram), segment(2, privateProgram), segment(1, tail)];
  return { format, data: Buffer.concat([...segments, Buffer.from([0x80, 3])]), lengths: segments.map(value => value.length) };
}

const source = '\uf061';
function fixture(options) {
  return pdfDocumentBytes([['a']], { font: 'ABCDEF+SymbolMT', unicode: { 61: source }, ...options });
}

async function readGlyph(bytes) {
  const document = await openPdfiumDocument(bytes);
  try {
    const page = document.readPage(1);
    assert.equal(page.text, source);
    assert(page.characters[0].bbox);
    return { glyph: page.characters[0], ...decodePdfPua(page.text, page.characters) };
  } finally {
    document.close();
  }
}

test('bound CFF glyph names can provide a heuristic read without relying on the PDF font label', async () => {
  for (const postScriptName of ['Symbol-Regular', 'Spoofed']) {
    const data = Buffer.from(cffPrograms[postScriptName], 'base64');
    const bytes = fixture({ embeddedFont: { format: 'cff', data } });
    assert.equal((await readGlyph(bytes)).text, '[unknown symbol]');
    const result = await withRecoveryMode('heuristic', () => readGlyph(bytes));
    assert.equal(result.text, 'α');
    assert.equal(result.glyph.font?.embeddedFontName, postScriptName === 'Spoofed' ? undefined : 'Symbol-Regular');
    const [proof] = result.audit.mappings;
    assert.equal(proof.rule, 'source-glyph-name');
    assert.equal(proof.cffEncoding, 'differences');
    assert.equal(proof.glyphName, 'alpha');
    assert.equal(proof.source.sourceCode, '61');
    assert.equal(proof.embeddedFontSha256, createHash('sha256').update(data).digest('hex'));
  }
});

for (const format of ['pfa', 'pfb']) {
  test(`embedded ${format} retains font identity and leaves an unbound Symbol slot unresolved`, async () => {
    const createFont = name => type1Font(format, name);
    const postScriptName = 'SymbolMT';
    const matchingFont = createFont(postScriptName);
    const admitted = await readGlyph(fixture({ embeddedFont: matchingFont }));
    assert.equal(admitted.text, '[unknown symbol]');
    assert.equal(admitted.glyph.font.embeddedFontName, postScriptName);
    assert.equal(admitted.glyph.font.embeddedFontSha256, createHash('sha256').update(matchingFont.data).digest('hex'));
    assert.equal(admitted.audit.unresolvedPrivateUseCharacters, 1);

    const spoofed = await readGlyph(fixture({ embeddedFont: createFont('Spoofed') }));
    assert.equal(spoofed.text, '[unknown symbol]');
    assert.equal(spoofed.glyph.font, undefined);
    assert.equal(spoofed.audit.unresolvedPrivateUseCharacters, 1);
  });
}

test('a Type 3 glyph program named Symbol cannot attest to an embedded encoding', async () => {
  const result = await readGlyph(fixture({ type3: true }));
  assert.equal(result.glyph.fontName, 'ABCDEF+SymbolMT');
  assert.equal(result.glyph.font, undefined);
  assert.equal(result.text, '[unknown symbol]');
});

for (const prefer of ['auto', 'wasm']) {
  test(`font name and embedded bytes use the ${prefer} runtime ABI`, async () => {
    const isolatedWasm = prefer === 'wasm';
    const module = isolatedWasm ? await createPdfRuntime({ prefer: 'wasm' }) : undefined;
    if (module) assert.equal(module.kind, 'wasm');
    const runtime = isolatedWasm ? new PdfiumRuntime(module, NULL_PTR, {}, {}) : await pdfiumRuntime();
    const { api, mem } = runtime;
    const data = Buffer.from(cffPrograms['Symbol-Regular'], 'base64');
    const bytes = fixture({ embeddedFont: { format: 'cff', data } });
    if (isolatedWasm) api.FPDF_InitLibrary();
    let input = NULL_PTR, document = NULL_PTR, page = NULL_PTR, textPage = NULL_PTR;
    try {
      input = runtime.alloc(bytes.length);
      mem.writeBytes(input, bytes);
      document = api.FPDF_LoadMemDocument(input, bytes.length, '');
      assert(document);
      page = api.FPDF_LoadPage(document, 0);
      assert(page);
      textPage = api.FPDFText_LoadPage(page);
      assert(textPage);
      const font = api.FPDFTextObj_GetFont(api.FPDFPage_GetObject(page, 0));
      assert(font);
      const name = pdfiumBaseFont(runtime, font);
      assert.equal(name, 'SymbolMT');
      assert.deepEqual(pdfiumFontEvidence(runtime, textPage, 0, font, name), {
        sourceFont: name, baseFont: name, embedded: true, embeddedFontName: 'Symbol-Regular',
        embeddedFontFormat: 'cff',
        embeddedFontSha256: createHash('sha256').update(data).digest('hex'),
      });
    } finally {
      if (textPage) api.FPDFText_ClosePage(textPage);
      if (page) api.FPDF_ClosePage(page);
      if (document) api.FPDF_CloseDocument(document);
      if (input) runtime.free(input);
      if (isolatedWasm) {
        api.FPDF_DestroyLibrary();
        await module.destroy();
      }
    }
  });
}
