import assert from 'node:assert/strict';
import test from 'node:test';
import { createHash } from 'node:crypto';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DEFAULT_CONFIG } from '../dist/config.js';
import { extractNativePdf } from '../dist/pdf/pdf-native-extraction.js';
import { validateResult } from '../dist/validate-result.js';
import { sfntTableBuffers } from '../dist/font/font-sfnt.js';
import { loadPdfDeclarationLibrary } from '../dist/pdf/pdf-native-declaration-package.js';
import { openPdfiumDocument } from '../dist/pdf/pdfium-engine.js';
import { PdfDeclarationFonts } from '../dist/pdf/pdf-native-declaration-objects.js';
import { validatePdfDeclarations } from '../dist/pdf/pdf-declaration-validation.js';
import { fontCodeRepairs } from '../dist/pdf/pdf-native-declaration-reading.js';
import { misplacedByteTargets } from '../dist/pdf/pdf-native-tounicode.js';
import { winAnsiCharacter } from '../dist/pdf/pdf-native-truetype.js';
import { withRecoveryMode } from '../dist/recovery-policy.js';
import { puaFont } from './pdf-native-fixture.js';

const { PDFDocument, PDFName } = loadPdfDeclarationLibrary();
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const cmap = (pairs, space = '<0000><FFFF>') => [
  'begincmap', '1 begincodespacerange ' + space + ' endcodespacerange',
  pairs.length + ' beginbfchar ' + pairs.join(' ') + ' endbfchar', 'endcmap',
].join('\n');

async function sample({ encoding = 'WinAnsiEncoding', flags = 32, program = puaFont, width = 600,
  mappings = ['<41><0041>', '<42><0042>'], space, bytes = 'AAA', subtype = 'TrueType', first = 65 } = {}) {
  const pdf = await PDFDocument.create({ updateMetadata: false });
  const { context } = pdf;
  const page = pdf.addPage([200, 200]);
  const descriptor = context.register(context.obj({
    Type: 'FontDescriptor', FontName: 'ProofGlyphs', Flags: flags, FontBBox: [0, -200, 600, 850],
    ItalicAngle: 0, Ascent: 800, Descent: -200, CapHeight: 700, StemV: 80,
    ...(program && { FontFile2: context.register(context.flateStream(program, { Length1: program.length })) }),
  }));
  const font = context.register(context.obj({
    Type: 'Font', Subtype: subtype, BaseFont: 'ProofGlyphs', FirstChar: first, LastChar: 66,
    Widths: [width, ...Array(66 - first).fill(600)], FontDescriptor: descriptor, ...(encoding && { Encoding: encoding }),
    ToUnicode: context.register(context.flateStream(cmap(mappings, space))),
  }));
  page.node.Resources().set(PDFName.of('Font'), context.obj({ R: font }));
  const commands = bytes.split('\n').map((line, i) => 'BT /R 14 Tf 10 ' + (80 - 30 * i) + ' Td (' + line + ') Tj ET');
  page.node.set(PDFName.of('Contents'), context.register(context.flateStream(commands.join('\n'))));
  const declaration = new PdfDeclarationFonts().read(context, font, 'R');
  const data = await pdf.save({ useObjectStreams: false });
  return {
    data, font: declaration,
    async read(mode) {
      const doc = await openPdfiumDocument(data);
      try { return withRecoveryMode(mode, () => doc.readPage(1)); }
      finally { doc.close(); }
    },
  };
}

test('a simple-font width mismatch needs explicit matching WinAnsi, original glyph and metrics', async () => {
  const doc = await sample();
  for (const mode of ['strict', 'heuristic']) {
    const page = await doc.read(mode);
    const { declarations, text, characters } = page.logical;
    assert.equal(text, 'AAA');
    assert.equal(characters.some(c => c.glyphFinding), false);
    assert.equal(declarations.length, 1);
    const [entry] = declarations;
    assert.equal(entry.kind, 'TrueTypeEncoding');
    assert.equal(entry.source.sourceCode, '414141');
    assert.deepEqual(entry.source.glyphIds, [2, 2, 2]);
    assert.deepEqual(entry.source.byteRange, [0, 3]);
    assert.equal(entry.source.embeddedFontSha256, hash(puaFont));
    assert.equal(entry.recovery.mode, mode);
    assert.equal(entry.recovery.derivation, 'normative-decoding');
    assert.equal(fontCodeRepairs(declarations)[0].count, 3);
    validatePdfDeclarations(text, page.text, declarations, undefined, mode);
    for (const mutate of [
      e => { e.source.glyphIds[1] = 0; }, e => { e.source.glyphIds.pop(); },
      e => { e.source.sourceCode = '414241'; }, e => { e.source.codespaceBytes = 1; },
      e => { e.recovery.derivation = 'heuristic'; }, e => { e.source.embedded = false; },
    ]) {
      const changes = structuredClone(declarations);
      mutate(changes[0]);
      assert.throws(() => validatePdfDeclarations(text, page.text, changes, undefined, mode), { code: 'DOCUMENT_WORKER_PROTOCOL' });
    }
  }
  const normal = await sample({ space: '<00><FF>' });
  assert.equal((await normal.read('strict')).logical.declarations[0].kind, 'ToUnicode');
});

test('unembedded agreement is available only as an explicit heuristic, with no manufactured glyph evidence', async () => {
  const doc = await sample({ program: null });
  const before = await doc.read('strict');
  assert.equal(before.characters.filter(c => c.glyphFinding?.reason === 'unresolved-font-code').length, 3);
  const { logical, text } = await doc.read('heuristic');
  assert.equal(logical.text, 'AAA');
  const [entry] = logical.declarations;
  assert.equal(entry.recovery.derivation, 'heuristic');
  assert.equal(entry.recovery.evidenceStatus, 'supported');
  assert.equal(entry.source.embedded, false);
  assert.equal(entry.source.glyphIds, undefined);
  validatePdfDeclarations(logical.text, text, logical.declarations, undefined, 'heuristic');
  assert.throws(() => validatePdfDeclarations(logical.text, text, logical.declarations, undefined, 'strict'));
  assert.equal((await doc.read('strict')).logical, undefined);
});

test('both modes decline unreliable font data, other encodings, custom overrides and conflicting or absent evidence', async () => {
  const doc = await sample();
  const probe = (font, code = 65, text = 'A', digest = hash(puaFont)) => font.trueType?.(code, text, true, digest);
  assert.equal(probe(doc.font).glyphIds[0], 2);
  for (const mode of ['strict', 'heuristic']) await withRecoveryMode(mode, async () => {
    assert.equal(probe(doc.font, 66, 'B'), undefined);
    assert.equal(probe(doc.font, 65, 'Æ'), undefined);
    assert.equal(probe(doc.font, 65, 'A', '1'.repeat(64)), undefined);
    assert.equal(doc.font.trueType(65, 'A', false), undefined);
    for (const options of [
      { width: 400 }, { encoding: null }, { flags: 4 }, { flags: 36 }, { subtype: 'Type1' },
      { encoding: 'MacRomanEncoding' }, { encoding: { BaseEncoding: 'WinAnsiEncoding', Differences: [65, 'B'] } },
      { space: '<000000><FFFFFF>' }, { space: '<00><FF>' }, { space: '<0100><FFFF>' },
      { mappings: ['<41><0042>'] }, { mappings: ['<41><0041>', '<0041><0042>'] },
      { mappings: ['<41><0041>', '<41><0041>'] }, { mappings: ['<41><0041>', '<4142><0041>'] },
      { mappings: ['<41><00410042>'] }, { mappings: ['<41><D800>'] }, { mappings: ['<42><0042>'] },
      { program: Buffer.alloc(64) },
    ]) {
      const { font } = await sample(options);
      assert.equal(probe(font, 65, 'A', hash(options.program ?? puaFont)), undefined, JSON.stringify(options));
      assert.equal(font.trueType?.(65, 'A', false), undefined);
    }
  });
});

test('collapsed blanks never hide a font conflict or shift the evidence for neighboring glyphs', async () => {
  const options = { first: 32, program: null, bytes: 'AA   A.A  A', mappings: ['<20><0020>', '<41><0041>', '<2E><0021>'] };
  const input = await sample(options);
  const strict = await input.read('strict');
  assert.equal(strict.text, 'AA A!A A');
  assert.equal(strict.logical, undefined);
  assert.deepEqual(strict.characters.filter(c => c.glyphFinding).map(c => c.glyphFinding.source.byteRange[0]),
    [0, 1, 5, 6, 7, 10]);
  const page = await input.read('heuristic');
  assert.equal(page.declarationIssues.unboundTextShows, 1);
  assert.deepEqual(page.logical.declarations.map(d => d.source.byteRange), [[0, 2], [5, 6], [7, 8], [10, 11]]);
  assert.equal(page.logical.characters[4].glyphFinding.source.sourceCode, '2E');
  assert.equal(page.logical.characters[4].glyphFinding.reason, 'unresolved-font-code');
  validatePdfDeclarations(page.logical.text, page.text, page.logical.declarations, undefined, 'heuristic');
  for (const settings of [
    { mappings: ['<41><0041>', '<2E><0021>'] }, { mappings: ['<20><0020>', '<41><0041>'] },
    { encoding: { BaseEncoding: 'WinAnsiEncoding', Differences: [32, 'bullet'] } },
  ]) {
    const rejected = await (await sample({ ...options, ...settings })).read('heuristic');
    assert.ok(!rejected.logical?.declarations.some(d => d.kind === 'TrueTypeEncoding'));
  }
});

test('a post name disagreement and aliases between two WinAnsi characters block repair', async () => {
  const named = Buffer.concat([puaFont, Buffer.alloc(8)]);
  const entry = named.indexOf('post');
  assert.ok(entry >= 12);
  const start = named.readUInt32BE(entry + 8);
  assert.equal(start + 40, named.length);
  named.writeUInt32BE(40, entry + 12);
  named.writeUInt32BE(0x00020000, start);
  named.writeUInt16BE(3, start + 32);
  named.writeUInt16BE(36, start + 38); // A
  const probe = async program => (await sample({ program })).font.trueType(65, 'A', true, hash(program));
  assert.ok(await probe(named));
  named.writeUInt16BE(37, start + 38); // B
  assert.equal(await probe(named), undefined);

  const alias = Buffer.from(puaFont);
  const table = sfntTableBuffers(alias, 0).get(0x636d6170);
  const map = table.subarray(table.readUInt32BE(8));
  assert.equal(map.readUInt16BE(0), 4);
  const stride = map.readUInt16BE(6);
  // Replace the second segment by B -> gid 2, which is also the gid of A.
  map.writeUInt16BE(66, 16);
  map.writeUInt16BE(66, 18 + stride);
  map.writeInt16BE(2 - 66, 18 + stride * 2);
  assert.equal(await probe(alias), undefined);
});

test('a line-end hyphen sentinel stays verifiable on both sides of the font repair boundary', async t => {
  const dir = await mkdtemp(join(tmpdir(), 'docio-wrap-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const doc = await sample({ first: 45, program: null, bytes: 'AAA-\nAAA', mappings: ['<2D><002D>', '<41><0041>'] });
  const input = join(dir, 'wrap.pdf');
  await writeFile(input, doc.data);
  for (const mode of ['strict', 'heuristic']) {
    const config = { ...DEFAULT_CONFIG, recoveryMode: mode };
    const metadata = await withRecoveryMode(mode, () => extractNativePdf(input, join(dir, mode), config, 1));
    const artifacts = Object.fromEntries(await Promise.all(Object.values(metadata.artifacts).map(async name =>
      [name, await readFile(join(dir, mode, name))])));
    validateResult('pdf_text_page', metadata, artifacts, config, 'pdf', 1);
    const [page] = JSON.parse(artifacts['raw.json']).pages;
    assert.equal(page.nativeText, 'AAA\ufffeAAA');
    assert.equal(page.text, 'AAA-AAA');
    if (mode === 'strict') {
      assert.deepEqual(page.wrapHyphenOffsets, [3]);
      assert.equal(page.diagnostics.glyphReadings[3].backendText, '\ufffe');
      assert.equal(page.diagnostics.glyphReadings[3].source.sourceCode, '2D');
      assert.match(artifacts['reading.txt'].toString(), /\[4 unknown symbols\]/u);
      assert.doesNotMatch(artifacts['reading.txt'].toString(), /2D/u);
    } else {
      const repaired = page.declarations.find(d => d.source.wrapHyphen);
      assert.equal(repaired.source.sourceCode, '2D');
      assert.deepEqual(repaired.nativeRange, [3, 4]);
      assert.equal(artifacts['reading.txt'].toString(), '[page 1]\nAAA-AAA\n');
      delete repaired.source.wrapHyphen;
      assert.throws(() => validatePdfDeclarations(page.text, page.nativeText, page.declarations, undefined, mode),
        { code: 'DOCUMENT_WORKER_PROTOCOL' });
    }
  }
});

test('normal bullet and punctuation are distinct from unassigned WinAnsi fallback slots', () => {
  assert.equal(winAnsiCharacter(0x95), '•');
  assert.equal(winAnsiCharacter(0x2e), '.');
  assert.equal(winAnsiCharacter(0xb7), '·');
  for (const code of [0x7f, 0x81, 0x8d, 0x8f, 0x90, 0x9d]) assert.equal(winAnsiCharacter(code), undefined);
  const target = misplacedByteTargets({ stream: Buffer.from(cmap(['<95><2022>', '<0020><0020>'])) });
  assert.equal(target(0x95), '•');
  assert.equal(target(0x20), undefined);
});
