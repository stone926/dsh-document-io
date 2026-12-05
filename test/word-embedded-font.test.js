import assert from 'node:assert/strict';
import { hash } from 'node:crypto';
import test from 'node:test';
import { zipSync, strToU8 } from 'fflate';
import { WordEmbeddedFonts, decodeWordFontSymbol } from '../dist/word-fonts.js';
import { WordPackage } from '../dist/word-package.js';
import { projectWord } from '../dist/word-projector.js';
import { buildGraph, buildLimits, objectsOf, zip } from './word-docx-fixture.js';
import { BOLD_PART, embeddedWordParts, FONT_TABLE_PART, REGULAR_PART } from './word-embedded-font-fixture.js';

const project = graph => projectWord(graph, { uri: route => `docio://embedded.docx/${route}`, lineWidth: 120 }).lines.join('\n');

test('DOCX reading uses the relationship-bound font face for text, explicit symbols, math and bullets', async () => {
  const parts = embeddedWordParts(), graph = await buildGraph(zip(parts)), text = project(graph);
  assert.match(text, /^Regular α\nBold β\nComplex β\nMissing italic face \[U\+E100\]\nDifferent font slot \[U\+E100\]\nExplicit β\n/m);
  assert.match(text, /α Bullet/);
  assert.match(text, /Ambiguous glyph \[U\+E102\]/);
  const reading = object => graph.representations.find(rep => object.representationIds.includes(rep.id) && rep.role === 'reading' && rep.admission === 'accepted');
  const normal = objectsOf(graph, 'text').filter(object => object.attributes.text === '\ue100');
  const proof = reading(normal[0]).provenance.mappings[0];
  assert.deepEqual([proof.basis, proof.fontTablePart, proof.fontPart, proof.fontFace, proof.fontRelationshipId, proof.glyphId],
    ['reverse-cmap', FONT_TABLE_PART, REGULAR_PART, 'embedRegular', 'reg', 1]);
  assert.equal(proof.embeddedFontSha256, hash('sha256', parts[REGULAR_PART]));
  assert.equal(reading(normal[1]).provenance.mappings[0].fontPart, BOLD_PART);
  assert.equal(reading(normal[3]).provenance.unresolvedCharacters[0].embeddedFontStatus, 'face-undeclared');
  const [symbol] = objectsOf(graph, 'symbol');
  assert.equal(reading(symbol).provenance.fontPart, REGULAR_PART);
  const [equation] = objectsOf(graph, 'equation');
  const math = reading(equation);
  assert.equal(math.text, '\\alpha');
  assert.equal(math.provenance.symbolMappings[0].fontPart, REGULAR_PART);
  assert.equal(equation.attributes.sourceText, '\ue100');
  const list = objectsOf(graph, 'paragraph').find(object => object.attributes.numbering);
  assert.equal(list.attributes.numbering.provenance.symbols[0].fontPart, REGULAR_PART);
});

test('a repeated font face never picks the first declaration or follows an external target', async () => {
  const graph = await buildGraph(zip(embeddedWordParts({ duplicate: true })));
  const text = project(graph);
  assert.match(text, /^Regular \[U\+E100\]\nBold β\nComplex β\n/m);
  assert.match(text, /Explicit \[U\+F034\]/);
});

test('OMML uses inherited Word font and face and preserves a marker when run styles conflict', async () => {
  const parts = embeddedWordParts({ styles: `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:hAnsi="Proof Font"/><w:b/></w:rPr></w:rPrDefault></w:docDefaults>
    <w:style w:type="paragraph" w:styleId="toggleParagraph"><w:rPr><w:b/></w:rPr></w:style>
    <w:style w:type="character" w:styleId="toggleCharacter"><w:rPr><w:b/></w:rPr></w:style>` });
  const math = (properties = '', paraStyle = '') => `<x:p>${paraStyle}<m:oMath><m:r>${properties}<m:t>\ue100</m:t></m:r></m:oMath></x:p>`;
  parts['words/doc.xml'] = parts['words/doc.xml'].replace('</x:body>', [
    math(),
    math('', '<x:pPr><x:pStyle x:val="toggleParagraph"/></x:pPr>'),
    math('<w:rPr><w:rStyle w:val="toggleCharacter"/></w:rPr>'),
    math('<m:rPr><m:nor/></m:rPr><w:rPr><w:b w:val="0"/></w:rPr>'),
    math('<m:rPr><m:sty m:val="b"/></m:rPr>'),
    math('<m:rPr><m:sty m:val="p"/></m:rPr><w:rPr><w:b w:val="0"/></w:rPr>'),
    math('<m:rPr><m:sty m:val="p"/></m:rPr>'),
    math('<m:rPr><m:sty m:val="p"/><m:sty m:val="b"/></m:rPr>'),
    math('<w:rPr><w:b w:val="0"/></w:rPr>'),
    math('<w:rPr><w:rStyle w:val="missing"/></w:rPr>'),
  ].join('') + '</x:body>');
  const graph = await buildGraph(zip(parts));
  const equations = objectsOf(graph, 'equation').map(object => graph.representations.find(rep =>
    object.representationIds.includes(rep.id) && rep.role === 'reading' && rep.admission === 'accepted'));
  assert.deepEqual(equations.slice(0, 7).map(rep => rep.provenance.symbolMappings[0].fontPart),
    [BOLD_PART, BOLD_PART, REGULAR_PART, REGULAR_PART, REGULAR_PART, BOLD_PART, REGULAR_PART]);
  assert.deepEqual(equations.slice(0, 5).map(rep => rep.text), ['\\beta', '\\beta', '\\alpha', '\\alpha', '\\text{α}']);
  assert.match(equations[5].text, /\\mathbf\{\\beta\}/);
  assert.match(equations[6].text, /\\alpha/);
  assert.deepEqual(equations.slice(7).map(rep => rep.provenance.symbolUnmapped[0].fontResolution.reason),
    ['conflicting-math-run-style', 'ambiguous-math-run-style', 'direct-word-math-face-unverified', 'word-run-style-unresolved']);
  for (const rep of equations.slice(7)) assert.match(rep.text, /\[U\+E100\]/);
});

test('an embedded face conflict or ambiguous font table keeps the source marker despite a named table mapping', async () => {
  for (const duplicateTable of [false, true]) {
    const graph = await buildGraph(zip(embeddedWordParts({ fontName: 'Wingdings', duplicateTable })));
    const [symbol] = objectsOf(graph, 'symbol');
    const representation = graph.representations.find(rep => symbol.representationIds.includes(rep.id) && rep.admission === 'accepted');
    assert.equal(representation.text, '[U+F034]');
    assert.equal(representation.sourceCoverage, 'partial');
    if (duplicateTable) {
      assert.equal(representation.provenance.embeddedFontStatus, 'ambiguous-font-table');
      assert.ok(graph.issues.some(issue => issue.code === 'CONTEXT_RELATIONSHIP_AMBIGUOUS'));
    } else {
      assert.equal(representation.provenance.basis, 'conflicting-font-evidence');
      assert.equal(representation.provenance.fontPart, REGULAR_PART);
    }
  }
});

test('font files open on first selected glyph lookup and an obfuscated stored member stays intact', async () => {
  const parts = embeddedWordParts();
  const stored = Buffer.from(zipSync(Object.fromEntries(Object.entries(parts).map(([name, data]) => [name,
    typeof data === 'string' ? strToU8(data) : data])), { level: 0 }));
  const pkg = await WordPackage.open(stored, buildLimits()), bytesSync = pkg.bytesSync.bind(pkg), reads = [];
  pkg.bytesSync = name => { reads.push(name); return bytesSync(name); };
  const fonts = await WordEmbeddedFonts.read(pkg, FONT_TABLE_PART, new Set());
  assert.deepEqual(reads, []);
  assert.equal(decodeWordFontSymbol('Proof Font', 'E100', {}, fonts, 'hAnsi')[0], 'α');
  assert.equal(decodeWordFontSymbol('Proof Font', 'F034', {}, fonts, 'hAnsi')[0], 'β');
  assert.deepEqual(reads, [REGULAR_PART]);
  assert.deepEqual(bytesSync(REGULAR_PART), parts[REGULAR_PART]);
});
