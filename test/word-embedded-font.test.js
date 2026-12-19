import { wordEvidencePath } from '../dist/word/word-routes.js';
import assert from 'node:assert/strict';
import { hash } from 'node:crypto';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { zipSync, strToU8 } from 'fflate';
import { assertDocioRead } from '../dist/contracts.js';
import { DocumentService } from '../dist/document-service.js';
import { renderText } from '../dist/presentation/text.js';
import { planWindow } from '../dist/presentation/window.js';
import { withRecoveryMode } from '../dist/recovery-policy.js';
import { WordEmbeddedFonts, decodeWordFontSymbol } from '../dist/word/word-fonts.js';
import { WordPackage } from '../dist/word/word-package.js';
import { projectWord } from '../dist/word/word-projector.js';
import { buildGraph, buildLimits, objectsOf, zip } from './word-docx-fixture.js';
import { BOLD_PART, embeddedWordParts, fontWithCmap, FONT_TABLE_PART, rankedSymbolWordParts, REGULAR_PART } from './word-embedded-font-fixture.js';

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
  const alias = reading(objectsOf(graph, 'text').find(object => object.attributes.text === '\ue102')).provenance.unresolvedCharacters[0];
  assert.equal(alias.recovery.evidenceStatus, 'ambiguous');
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

test('Word binds explicit symbols to the selected embedded face and preserves ordinary Unicode', async () => {
  const parts = embeddedWordParts({ fontName: 'Wingdings',
    regular: fontWithCmap([[0x34, 1], [0xf034, 1], [0xe100, 2]], ['.notdef', 'four', 'alpha']) });
  parts['words/doc.xml'] = parts['words/doc.xml'].replace('</x:body>', `
    <x:p><x:r><x:rPr><x:rFonts x:ascii="Wingdings" x:hAnsi="Wingdings"/></x:rPr><x:t>4</x:t>
      <x:sym x:font="Wingdings" x:char="0034"/></x:r></x:p>
    <x:p><m:oMath><m:r><w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/></w:rPr><m:t>4</m:t></m:r></m:oMath></x:p>
    </x:body>`);
  const input = zip(parts);
  const [strict, heuristic] = await Promise.all(['strict', 'heuristic'].map(mode => withRecoveryMode(mode, () => buildGraph(input))));
  for (const graph of [strict, heuristic]) {
    const projection = project(graph);
    assert.match(projection, /Explicit 4/);
    assert.match(projection, /^44$/m);
    assert.match(projection, /^\$4\$$/m);
    const source = objectsOf(graph, 'symbol').find(item => item.attributes.char === '0034');
    const reading = graph.representations.find(item => source.representationIds.includes(item.id) && item.role === 'reading');
    assert.equal(reading.provenance.symbolTable.contradicted, true);
  }
  assert.match(project(strict), /Regular \[U\+E100\]/);
  assert.match(project(heuristic), /Regular α/);
  const accepted = objectsOf(heuristic, 'text').find(item => item.attributes.text === '\ue100' &&
    heuristic.representations.some(rep => item.representationIds.includes(rep.id) && rep.text === 'α'));
  assert.ok(!heuristic.issues.some(issue => issue.sourceId === accepted.sourceId && issue.code === 'SYMBOL_PUA_DECODED'));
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

test('an ambiguous font table keeps the source symbol marker and its provenance', async () => {
  const graph = await buildGraph(zip(embeddedWordParts({ fontName: 'Wingdings', duplicateTable: true })));
  const [symbol] = objectsOf(graph, 'symbol');
  const representation = graph.representations.find(rep => symbol.representationIds.includes(rep.id) && rep.admission === 'accepted');
  assert.equal(representation.text, '[U+F034]');
  assert.equal(representation.sourceCoverage, 'partial');
  assert.equal(representation.provenance.embeddedFontStatus, 'ambiguous-font-table');
  assert.equal(representation.provenance.rule, undefined);
  assert.equal(representation.provenance.mappedByte, 0x34);
  assert.ok(graph.issues.some(issue => issue.code === 'CONTEXT_RELATIONSHIP_AMBIGUOUS'));
});

test('Word reads the selected font mapping and reports competing evidence for all four symbol sources', async t => {
  const bytes = zip(rankedSymbolWordParts(2)), graph = await buildGraph(bytes);
  const [symbol] = objectsOf(graph, 'symbol');
  const [equation] = objectsOf(graph, 'equation');
  const text = objectsOf(graph, 'text').find(object => object.attributes.text === '\uf034\uf034');
  const list = objectsOf(graph, 'paragraph').find(object => object.attributes.numbering);
  const reading = object => graph.representations.find(rep => object.representationIds.includes(rep.id) && rep.role === 'reading' && rep.admission === 'accepted');
  const representations = [reading(text), reading(symbol), reading(equation)];
  assert.deepEqual(representations.map(rep => [rep.text, rep.sourceCoverage]),
    [['ββ', 'accounted'], ['β', 'accounted'], ['\\beta\\beta', 'accounted']]);
  assert.equal(list.attributes.numbering.resolvedMarker, 'ββ');
  assert.equal(list.attributes.numbering.status, 'resolved');
  const proofs = [representations[0].provenance.mappings[0], representations[1].provenance,
    representations[2].provenance.symbolMappings[0], list.attributes.numbering.provenance.symbols[0]];
  for (const [index, object] of [text, symbol, equation, list].entries()) {
    const proof = proofs[index];
    assert.equal(proof.rule, 'reverse-cmap');
    assert.equal(proof.fontPart, REGULAR_PART);
    assert.match(proof.symbolTable.mapSha256, /^[0-9a-f]{64}$/);
    assert.equal(proof.conflict.selected.text, 'β');
    assert.ok(proof.conflict.alternatives.some(candidate => candidate.rule === 'declared-font-map' && candidate.text === '🗐'));
    const issue = graph.issues.find(issue => issue.sourceId === object.sourceId && issue.code === 'SYMBOL_PUA_CONFLICT');
    assert.deepEqual(issue.details.mappings[0].conflict, proof.conflict);
    assert.deepEqual(issue.details.mappings.map(mapping => mapping.scalarIndex), object === symbol ? [undefined] : [0, 1]);
    assert.equal(issue.knownLoss, false);
  }

  const workspace = await mkdtemp(join(tmpdir(), 'word-ranked-symbols-'));
  const service = new DocumentService({}, { workspace });
  t.after(async () => { await service.close(); await rm(workspace, { recursive: true, force: true }); });
  const source = { identity: 'ranked-symbols', path: 'ranked.docx', version: '1', scope: 'test', world: 'unit',
    stat: async () => ({ kind: 'file', version: '1', size: bytes.length }), open: async function* () { yield bytes; } };
  const args = { source, format: 'docx' }, candidate = await service.readResource(args);
  const conflict = candidate.alerts.find(alert => alert.code === 'SYMBOL_PUA_CONFLICT');
  assert.equal(conflict.impact, 'degraded');
  assert.equal(conflict.count, 7);
  assert.deepEqual(conflict.params, { selected: '"β" (reverse-cmap)', alternatives: '"🗐" (declared-font-map 0x34)' });
  assert.deepEqual(conflict.lines, [{ start: 1, end: 1 }, { start: 6, end: 8 }]);
  const window = assertDocioRead(planWindow(candidate, { targetBytes: 8192, maxBytes: 16384 }));
  const rendered = renderText(window);
  assert.match(rendered, /Regular ββ/);
  assert.match(rendered, /Explicit β/);
  assert.match(rendered, /Math .*\\beta\\beta/);
  assert.match(rendered, /ββ Bullet/);
  assert.match(rendered, /Font mappings disagree for 7 characters.*"β" \(reverse-cmap\).*"🗐" \(declared-font-map 0x34\)/);
  const issues = await service.readResource({ ...args, resourceUri: candidate.root + '/issues.txt', limit: 500 });
  const ledger = issues.lines.map(line => line.text).join('\n');
  assert.match(ledger, /SYMBOL_PUA_CONFLICT ×7 · 4 objects · example meta\/objects\/body\/texts\/2\/record\.json/);
  assert.match(ledger, /2 conflicting source characters. For one occurrence, reading uses "β" \(reverse-cmap\) for U\+F034. Other candidates include "🗐"/);
  const details = await service.readResource({ ...args, resourceUri: `${candidate.root}/${wordEvidencePath(symbol.route)}`, limit: 500 });
  const data = JSON.parse(details.lines.map(line => line.text).join('\n'));
  assert.deepEqual(data.issues.find(issue => issue.code === 'SYMBOL_PUA_CONFLICT').details.mappings[0].conflict, proofs[1].conflict);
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
