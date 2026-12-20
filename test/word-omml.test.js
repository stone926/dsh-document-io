import test from 'node:test';
import assert from 'node:assert/strict';
import { parseOmml } from '../dist/office/office-math-omml.js';
import { applyWordOmml, interpretWordOmml } from '../dist/word/word-omml.js';
import { recursiveWordOmmlText } from '../dist/word/word-omml-text.js';
import { projectWordReading } from '../dist/word/word-projector.js';
import { readXmlTree, XmlBudget } from '../dist/word/word-xml.js';
import { M, R, W, build, objectsOf } from './word-docx-fixture.js';

const run = text => `<m:r><m:t>${text}</m:t></m:r>`;
const WORD_2010 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const fill = value => `<w14:textFill xmlns:w14="${WORD_2010}"><w14:solidFill>${value}</w14:solidFill></w14:textFill>`;
const styled = (text, appearance) => `<m:r><w:rPr>${appearance}</w:rPr><m:t>${text}</m:t></m:r>`;
const equation = body => `<m:oMath xmlns:m="${M}" xmlns:w="${W}">${body}</m:oMath>`;
const fraction = (num, den) => `<m:f><m:num>${num}</m:num><m:den>${den}</m:den></m:f>`;
const exponent = (base, sup) => `<m:sSup><m:e>${base}</m:e><m:sup>${sup}</m:sup></m:sSup>`;
const func = (name, argument) => `<m:func><m:fName>${name}</m:fName><m:e>${argument}</m:e></m:func>`;
const ledger = () => ({ issues: [], representations: [] });
const owner = (sourceId = 'eq', attributes = {}) => ({ sourceId, kind: 'equation', route: 'body/equations/1',
  locator: { kind: 'ooxml', origin: 'original', part: 'word/document.xml', nodePath: [0, 1, 2] },
  attributes, issueIds: [], representationIds: [] });
const textByRole = (object, role) => object.representationIds.find(rep => rep.role === role);

function readWordMathXml(xml) {
  const failures = { corrupt(message) { throw Error(message); }, tooLarge(message) { throw Error(message); } };
  async function* bytes() { yield Buffer.from(xml); }
  return readXmlTree(bytes(), new XmlBudget(failures, 10_000, 512, 2_000_000));
}

async function materialize(body, object = owner(), output = ledger()) {
  const root = await readWordMathXml(equation(body));
  applyWordOmml({ object, omml: interpretWordOmml(root) }, output);
  return { object, output };
}

test('Word OMML keeps distinct source and admitted LaTeX representations', async () => {
  const { object, output } = await materialize(run('x'));
  assert.equal(object.attributes.disposition, 'represented');
  assert.deepEqual(output.issues, []);
  const latex = textByRole(object, 'reading'), source = textByRole(object, 'source-text');
  assert.deepEqual([latex.kind, latex.text, latex.admission, latex.sourceCoverage, latex.correctness],
    ['latex', 'x', 'accepted', 'accounted', 'not-independently-verified']);
  assert.deepEqual([source.kind, source.text, source.sourceCoverage, source.provenance.backend],
    ['text', 'x', 'accounted', 'omml-recursive-text']);
  assert.deepEqual(object.attributes.mathProfile, { diagnostics: [], layoutNotes: [] });
});

test('Word OMML reads the source text and keeps a rejected candidate for a known error', async () => {
  const object = owner('eq', { knownError: true, excludedFromDefault: true });
  const prior = { id: 'prior', code: 'STYLE_UNKNOWN' };
  object.issueIds.push(prior);
  const { output } = await materialize(run('x'), object);
  assert.equal(object.attributes.disposition, 'excluded');
  const reading = textByRole(object, 'reading'), candidate = textByRole(object, 'candidate');
  assert.deepEqual([reading.kind, reading.text, reading.admission, reading.sourceCoverage, reading.provenance.reason],
    ['text', 'x', 'accepted', 'partial', 'MATH_KNOWN_ERROR']);
  assert.deepEqual([candidate.kind, candidate.text, candidate.admission, candidate.correctness, candidate.sourceId],
    ['latex', 'x', 'rejected', 'known-error', object.sourceId]);
  const [issue] = output.issues;
  assert.deepEqual([issue.code, issue.knownLoss, issue.source], ['MATH_KNOWN_ERROR', true, object.locator]);
  assert.equal(reading.issueIds[0], prior);
  assert.equal(reading.issueIds[1], issue);
  const visible = await materialize(run('x'), owner('visible', { knownError: true }));
  assert.equal(visible.object.attributes.disposition, 'unresolved');
});

test('identical Word OMML readings bind to separate object identities', async () => {
  const output = ledger();
  const body = fraction(run('a'), run('b'));
  for (const id of ['first', 'second']) await materialize(body, owner(id), output);
  assert.deepEqual(output.representations.filter(rep => rep.role === 'reading').map(rep => [rep.id, rep.sourceId, rep.text]), [
    ['first:representation:reading', 'first', '\\frac{a}{b}'], ['second:representation:reading', 'second', '\\frac{a}{b}'],
  ]);
});

test('Word OMML preserves nested mathematical structure and honors hidden root degree', async () => {
  const radical = `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg>${run('3')}</m:deg><m:e>${run('y')}</m:e></m:rad>`;
  const { object, output } = await materialize(fraction(exponent(run('x'), run('2')), radical));
  assert.equal(textByRole(object, 'reading').text, '\\frac{x^2}{\\sqrt{y}}');
  assert.equal(textByRole(object, 'reading').provenance.backend, 'omml-latex');
  assert.equal(textByRole(object, 'source-text').text, '((x)^{2})/(sqrt(y))');
  assert.deepEqual(output.issues, []);
});

test('math comments are bound beside the equation while Word layout markers stay out of its text', async () => {
  const math = '<w:commentRangeStart w:id="7"/><m:r><w:lastRenderedPageBreak/><m:t>2+3</m:t></m:r>'
    + '<w:commentRangeEnd w:id="7"/><m:r><m:rPr><m:sty m:val="p"/></m:rPr><w:rPr><w:rStyle w:val="comment"/></w:rPr>'
    + '<w:commentReference w:id="7"/></m:r>';
  const graph = await build(`<w:p>${equation(math)}<w:r><w:t> after</w:t></w:r></w:p>`, {
    rels: [['comments', R + 'comments', 'comments.xml']],
    contentTypes: { 'word/comments.xml': 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml' },
    extra: { 'word/comments.xml': `<w:comments xmlns:w="${W}"><w:comment w:id="7"><w:p><w:r><w:t>verify</w:t></w:r></w:p></w:comment></w:comments>` },
  });

  const [formula] = objectsOf(graph, 'equation');
  const [note] = objectsOf(graph, 'note');
  const reps = graph.representations.filter(rep => rep.sourceId === formula.sourceId);
  for (const role of ['reading', 'source-text']) {
    const rep = reps.find(candidate => candidate.role === role);
    assert.deepEqual([rep.text, rep.sourceCoverage], ['2+3', 'accounted']);
  }
  assert.equal(formula.attributes.disposition, 'represented');
  assert.deepEqual(formula.attributes.mathProfile.diagnostics, []);
  assert.deepEqual(formula.attributes.mathProfile.layoutNotes, ['Word math metadata: lastRenderedPageBreak',
    'Word math metadata: rStyle', 'Word run property: rPr']);
  assert.equal(note.parentId, formula.parentId);
  assert.deepEqual(note.locator.nodePath, [...formula.locator.nodePath, 3, 2]);
  const reading = projectWordReading(graph, { uri: route => `docio://fixture/${route}`, lineWidth: 160 });
  assert.deepEqual(reading.lines, ['$2+3$[comment 1: verify] after']);
  assert.ok(reading.references.some(ref => ref.uri === 'docio://fixture/stories/comments/1/reading.txt'));
});

test('malformed Word math metadata still exposes the source limitation', async () => {
  const { object, output } = await materialize('<m:r><w:lastRenderedPageBreak><m:t>unexpected</m:t></w:lastRenderedPageBreak>'
    + '<w:commentReference id="7"/><m:t>2+3</m:t></m:r>');
  const reading = textByRole(object, 'reading');
  const source = textByRole(object, 'source-text');
  assert.equal(reading.sourceCoverage, 'partial');
  assert.equal(source.sourceCoverage, 'partial');
  assert.match(reading.text, /unreadable part.*unexpected.*unreadable part/s);
  assert.match(reading.diagnostics.map(d => d.message).join(' '), /uninterpreted lastRenderedPageBreak.*uninterpreted commentReference/s);
  assert.match(source.text, /lastRenderedPageBreak: unexpected/);
  assert.equal(output.issues[0].code, 'MATH_SOURCE_UNSUPPORTED');
});

test('an explicit terminal text break separates consecutive display equations', async () => {
  const first = run('x') + '<m:r><m:rPr><m:sty m:val="p"/></m:rPr><w:br/></m:r>';
  const graph = await build(`<w:p><m:oMathPara>${equation(first)}${equation(run('y'))}</m:oMathPara></w:p>`);
  const reading = projectWordReading(graph, { uri: route => `docio://fixture/${route}`, lineWidth: 160 });
  assert.deepEqual(reading.lines, ['$$x$$', '$$y$$']);
  assert.deepEqual(graph.issues, []);
  const [formula] = objectsOf(graph, 'equation');
  assert.equal(graph.representations.find(rep => rep.sourceId === formula.sourceId && rep.role === 'source-text').text, 'x');
  const unknownBreak = await materialize(run('x') + '<m:r><w:br w:type="page"/></m:r>');
  assert.match(textByRole(unknownBreak.object, 'reading').text, /unreadable part/);
  assert.ok(textByRole(unknownBreak.object, 'reading').diagnostics.some(d => d.message === 'uninterpreted br'));
});

test('unknown OMML structures keep text, source locations and grouped diagnostics', async () => {
  const { object, output } = await materialize(`<m:future foo="1">${run('before')}${exponent(run('x'), run('2'))}</m:future><m:later>${run('after')}</m:later>`);
  const reading = textByRole(object, 'reading'), source = textByRole(object, 'source-text');
  assert.match(reading.text, /\\text\{\[unreadable part\]\}beforex\^2/);
  assert.equal(reading.sourceCoverage, 'partial');
  assert.equal(source.text, '[OMML future foo=1: before(x)^{2}][OMML later: after]');
  assert.equal(source.sourceCoverage, 'partial');
  assert.equal(object.attributes.disposition, 'unresolved');
  assert.equal(output.issues.length, 1);
  const [issue] = output.issues, { diagnostics } = issue.details;
  assert.equal(issue.code, 'MATH_SOURCE_UNSUPPORTED');
  assert.equal(issue.sourceId, object.sourceId);
  assert.deepEqual(issue.source, object.locator);
  assert.deepEqual(issue.fallback, { kind: 'source-text', route: object.route, resources: ['reading.txt', 'source.xml', 'layout/index.txt'] });
  assert.deepEqual(diagnostics.map(item => [item.path, item.message]), [
    [[0], 'unsupported attributes on future'], [[0], 'uninterpreted future'], [[1], 'uninterpreted later'],
  ]);
  assert.match(diagnostics[0].sourceXml, /<[^>]*future\b[^>]*\bfoo="1"/);
  assert.equal(reading.diagnostics, object.attributes.mathProfile.diagnostics);
  assert.equal(reading.issueIds[0], issue);
});

test('Word OMML records a locked font mapping and preserves private-use source evidence', async () => {
  const { object, output } = await materialize('<m:r><w:rPr><w:rFonts w:ascii="SymbolMT" w:hAnsi="SymbolMT"/></w:rPr><m:t>\uf0cd</m:t></m:r>');
  const [issue] = output.issues;
  assert.equal(issue.code, 'SYMBOL_PUA_DECODED');
  assert.equal(issue.severity, 'info');
  assert.equal(issue.details.mappings[0].decoded, '⊆');
  assert.match(issue.details.mappings[0].mapSha256, /^[a-f\d]{64}$/);
  assert.equal(textByRole(object, 'source-text').text, '[unknown symbol]');
  assert.equal(object.attributes.disposition, 'represented');
});

test('validated Word text fills stay in source evidence and keep linear mathematics legible', async () => {
  const appearance = fill('<w14:schemeClr w14:val="tx1"/>');
  const { object, output } = await materialize(fraction(styled('x', appearance), styled('y', appearance)));
  const reading = textByRole(object, 'reading'), source = textByRole(object, 'source-text');
  assert.equal(reading.text, '\\frac{x}{y}');
  assert.equal(source.text, '(x)/(y)');
  assert.equal(source.sourceCoverage, 'accounted');
  assert.deepEqual(output.issues, []);
  const [evidence] = reading.provenance.wordRunAppearance;
  assert.deepEqual(evidence.paths, [[0, 0, 0, 0, 0], [0, 1, 0, 0, 0]]);
  assert.match(evidence.sourceXml, /w14:schemeClr w14:val="tx1"/);
});

test('Word OMML linear text keeps a literal opening delimiter and groups ordinary function arguments', async () => {
  const appearance = fill('<w14:schemeClr w14:val="tx1"/>');
  const literalArgument = func(styled('exp', appearance), styled('(', appearance)) + run('-ilθ)');
  const normalArgument = func(run('sin'), run('x'));
  const { object } = await materialize(literalArgument + run('+') + normalArgument);
  assert.equal(textByRole(object, 'source-text').text, 'exp(-ilθ)+sin(x)');
});

for (const [label, appearance, evidence] of [
  ['an unrecognized scheme color', fill('<w14:schemeClr w14:val="custom"/>'), /schemeClr val=custom/],
  ['an unsupported child', fill('<w14:gradient>raw</w14:gradient>'), /gradient: raw/],
  ['an unexpected XML tail', fill('<w14:srgbClr w14:val="AA00FF"/>raw'), /OMML XML text: raw/],
  ['a duplicate color choice', fill('<w14:srgbClr w14:val="AA00FF"/><w14:schemeClr w14:val="tx1"/>'), /schemeClr val=tx1/],
]) test(`Word OMML source text preserves ${label}`, async () => {
  const { object, output } = await materialize(styled('x', appearance));
  const source = textByRole(object, 'source-text');
  assert.match(source.text, evidence);
  assert.ok(source.text.endsWith('x'));
  assert.equal(source.sourceCoverage, 'partial');
  assert.equal(output.issues[0].code, 'MATH_SOURCE_UNSUPPORTED');
});

test('Word OMML exceeds the conversion nesting budget with bounded source text', async () => {
  const { object, output } = await materialize('<m:e>'.repeat(130) + run('x+1') + '</m:e>'.repeat(130));
  const reading = textByRole(object, 'reading');
  assert.deepEqual([reading.kind, reading.text, reading.sourceCoverage, reading.provenance.reason],
    ['text', '[unknown layout] x+1', 'partial', 'MATH_CONVERSION_FAILED']);
  assert.equal(object.attributes.disposition, 'unresolved');
  assert.equal(output.issues[0].message, 'OMML nesting exceeds the conversion budget');
});

test('Word OMML over the UTF-8 fragment budget has a blocked reading', async () => {
  const { object, output } = await materialize(run('文'.repeat(333334)));
  const reading = textByRole(object, 'reading');
  assert.deepEqual([reading.status, reading.execution, reading.admission, reading.sourceCoverage, reading.text],
    ['blocked', 'blocked', 'rejected', 'unknown', undefined]);
  assert.equal(textByRole(object, 'source-text'), undefined);
  assert.equal(output.issues[0].code, 'MATH_SOURCE_INVALID');
  assert.equal(object.attributes.disposition, 'unresolved');
});

test('matrix row and tail literals remain visible in both Word OMML representations', async () => {
  const { object, output } = await materialize(`<m:m><m:mr>ROW_LITERAL<m:e>${run('a')}</m:e></m:mr>ROW_TAIL</m:m>`);
  const reading = textByRole(object, 'reading'), source = textByRole(object, 'source-text');
  assert.match(reading.text, /\\begin\{matrix\}/);
  assert.match(reading.text, /ROW\\_LITERAL.*ROW\\_TAIL/);
  assert.equal(source.text, 'matrix[[OMML XML text: ROW_LITERAL]a[OMML XML text: ROW_TAIL]]');
  assert.equal(reading.sourceCoverage, 'partial');
  assert.equal(source.sourceCoverage, 'partial');
  assert.deepEqual(reading.provenance.limitations, ['unexpected XML tail text', 'unexpected XML text']);
  assert.equal(output.issues[0].code, 'MATH_SOURCE_UNSUPPORTED');
  assert.equal(object.attributes.disposition, 'unresolved');
});

for (const [description, body, expected] of [
  ['a stacked fraction', `<m:f><m:fPr><m:type m:val="noBar"/></m:fPr><m:num>${run('n')}</m:num><m:den>${run('k')}</m:den></m:f>`, 'stack(n; k)'],
  ['hidden n-ary limits', `<m:nary><m:naryPr><m:chr m:val="∑"/><m:subHide m:val="1"/><m:supHide m:val="1"/></m:naryPr><m:sub>${run('i=1')}</m:sub><m:sup>${run('n')}</m:sup><m:e>${run('x')}</m:e></m:nary>`, '∑(x)'],
  ['a missing fraction slot', `<m:f><m:num>${run('x')}</m:num></m:f>`, '(x)/([OMML missing den])'],
  ['private-use characters', run('x\uf779y'), 'x[unknown symbol]y'],
  ['a character delimiter', `<m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/><m:sepChr m:val=";"/></m:dPr><m:e>${run('a')}</m:e><m:e>${run('b')}</m:e></m:d>`, '[a;b]'],
  ['matrix cells and rows', `<m:m><m:mr><m:e>${run('a')}</m:e><m:e>${run('b')}</m:e></m:mr><m:mr><m:e>${run('c')}</m:e></m:mr></m:m>`, 'matrix[a, b; c]'],
  ['an unknown node inside text', '<m:r><m:t>a<m:future><m:t>b</m:t></m:future>c</m:t></m:r>', 'a[OMML future: b][OMML XML text: c]'],
]) test(`Word OMML source text represents ${description}`, async () => {
  const result = recursiveWordOmmlText(await parseOmml(equation(body)));
  assert.equal(result.text, expected);
  if (description === 'an unknown node inside text') {
    assert.deepEqual(result.limitations, ['t: unexpected XML tail text', 'uninterpreted structure future']);
  }
});

for (const [body, expected] of [
  [run('ℱ'), '\\mathcal{F}'],
  [func(run('exp'), run('(')) + run('ilθ)'), '\\exp(il\\theta)'],
  [func(run('exp'), run('(')) + run('-ilθ)'), '\\exp(-il\\theta)'],
]) test(`Word OMML faithfully reads ${expected}`, async () => {
  const { object } = await materialize(body);
  const reading = textByRole(object, 'reading');
  assert.deepEqual([reading.text, reading.admission, reading.sourceCoverage, reading.correctness],
    [expected, 'accepted', 'accounted', 'not-independently-verified']);
});

test('Word graph materializes OMML representations and diagnostics without a mathematics worker', async () => {
  const graph = await build(`<x:p>${equation(run('a'))}outside${equation(`<m:future>${run('b')}</m:future>`)}</x:p>`, {
  });
  const [complete, partial] = objectsOf(graph, 'equation');
  assert.equal(complete.attributes.disposition, 'represented');
  assert.equal(graph.representations.find(rep => rep.id === `${complete.sourceId}:representation:reading`).text, 'a');
  assert.equal(partial.attributes.disposition, 'unresolved');
  const reading = graph.representations.find(rep => rep.id === `${partial.sourceId}:representation:reading`);
  const issue = graph.issues.find(issue => issue.id === `${partial.sourceId}:issue:math_source_unsupported`);
  assert.deepEqual(reading.issueIds, [issue.id]);
  assert.deepEqual(issue.source.nodePath, partial.locator.nodePath);
  assert.match(reading.text, /unreadable part/);
  assert.ok(reading.diagnostics.some(d => d.message === 'uninterpreted future'));
});

test('Word OMML ignores Word bookmark and proofing metadata markers without downgrading coverage', async () => {
  const { object, output } = await materialize(`<w:bookmarkStart w:id="1" w:name="eq1"/>${run('a+b')}<w:proofErr w:type="spellStart"/><w:bookmarkEnd w:id="1"/>`);
  const reading = textByRole(object, 'reading');
  assert.equal(reading.text, 'a+b');
  assert.equal(reading.sourceCoverage, 'accounted');
  assert.equal(object.attributes.disposition, 'represented');
  assert.deepEqual(output.issues, []);
});
