import assert from 'node:assert/strict';
import test from 'node:test';
import { compileQuery, describeBranch, formatBranch } from '../dist/query/compile.js';
import { parseQuery } from '../dist/query/parser.js';
import { formatQuery } from '../dist/query/format.js';
import { resolveAdapterCaps } from '../dist/config.js';

const caps = resolveAdapterCaps({ readLimit: 20, readMaxBytes: 4096, documentReadBytes: 1024 });

function compile(query, tool = 'read', format) {
  return compileQuery(query, { tool, caps, ...(format ? { format } : {}) });
}

function stages(query) {
  return compile(query).branches.map(branch => describeBranch(branch).stages);
}

test('grouping on the right of a page selection applies per page', () => {
  const q = compile('a.pdf | pages 1-2 | (rg x; rg y)');
  assert.deepEqual(q.branches.map(b => [b.pages?.map(i => [i.start, i.end]), b.search?.pattern]),
    [[[[1, 1]], 'x'], [[[1, 1]], 'y'], [[[2, 2]], 'x'], [[[2, 2]], 'y']]);
});

test('grouping before a page selection keeps arm-major order', () => {
  const q = compile('a.pdf | (pages 1-2 | rg x; pages 1-2 | rg y)');
  assert.deepEqual(q.branches.map(b => [b.pages?.map(i => [i.start, i.end]), b.search?.pattern]),
    [[[[1, 2]], 'x'], [[[1, 2]], 'y']]);
});

test('two files with two pages and two rules expand in page-major order', () => {
  const q = compile('a.pdf b.pdf | pages 1-2 | (rg x; rg y)');
  assert.deepEqual(q.branches.map(b => [b.path.raw, b.pages?.[0]?.start, b.search?.pattern]),
    [['a.pdf', 1, 'x'], ['a.pdf', 1, 'y'], ['a.pdf', 2, 'x'], ['a.pdf', 2, 'y'],
      ['b.pdf', 1, 'x'], ['b.pdf', 1, 'y'], ['b.pdf', 2, 'x'], ['b.pdf', 2, 'y']]);
});

test('multiple-rule range selections split into leaf-major tasks', () => {
  const q = compile("book.xlsx | range 'Q 1'!A1:F20 Sales!B2:D30 | (rg --field formula SUM; rg --field value total)");
  assert.deepEqual(q.branches.map(b => [b.rangeReferences?.[0]?.sheet, b.search?.field]),
    [['Q 1', 'formula'], ['Q 1', 'value'], ['Sales', 'formula'], ['Sales', 'value']]);
});

test('shared suffix distributes over heterogeneous branches', () => {
  const q = compile("(a.docx | outline; b.docx | all) | rg -Fi '风险'");
  assert.equal(q.branches.length, 2);
  assert.deepEqual(q.branches.map(b => [b.path.raw, b.outline, b.content, b.search?.literal, b.search?.ignoreCase]),
    [['a.docx', true, undefined, true, true], ['b.docx', false, 'all', true, true]]);
});

test('canonical range areas normalize absolute markers and duplicates', () => {
  const q = compile("book.xlsx | range $A$1:B2 Sales!1:2 A1:B2 | rg x");
  assert.equal(q.query, "book.xlsx | range A1:B2 Sales!1:2 | rg x");
  assert.equal(q.branches[0].rangeReferences?.length, 2);
});

test('stage order is validated with the offending stage', () => {
  assert.throws(() => compile('a.pdf | pages 2 | all'), /must come before 'pages'/);
  assert.throws(() => compile('a.pdf | rg x | pages 2'), /must come before 'rg'/);
  assert.throws(() => compile('a.pdf | outline | outline'), /cannot be combined/);
  assert.throws(() => compile('a.pdf | lines 1 | lines 2'), /cannot be combined/);
  assert.throws(() => compile('a.pdf | visible | hidden'), /cannot be combined/);
});

test('tool capabilities reject unsupported stages statically', () => {
  for (const query of ['a.pdf | outline', 'a.pdf | lines 1', 'a.pdf | rg x', 'a.pdf | all', 'a.pdf | recalc']) {
    assert.throws(() => compile(query, 'read_image'), /read_image does not support|read_image does not support/, query);
  }
  assert.throws(() => compile('a.pdf | lines 1', 'export', 'text'), /export does not support lines/);
  assert.throws(() => compile('a.pdf | rg x', 'export', 'text'), /export does not support rg/);
  assert.throws(() => compile('a.pdf | outline', 'export', 'csv'), /outline export applies only/);
  assert.throws(() => compile('a.pdf | recalc', 'export', 'png'), /recalc cannot be combined with png/);
});

test('outline search and field conflicts are rejected statically', () => {
  assert.throws(() => compile("a.pdf | outline | rg --field comment x"), /outline and --field are mutually exclusive/);
  assert.equal(compile("a.pdf | outline | rg risk").branches[0].outline, true);
});

test("rg flags canonicalize and validate", () => {
  assert.equal(compile("a.pdf | rg -iF --raw -C 1 'Q[1]'").query, "a.pdf | rg -Fi --raw -C 1 Q[1]");
  assert.throws(() => compile('a.pdf | rg -A 1 -C 2 x'), /-/);
  assert.throws(() => compile('a.pdf | rg -A 99 x'), /context must be at most 20/);
  assert.throws(() => compile('a.pdf | rg -A -1 x'), /-/);
  assert.throws(() => compile('a.pdf | rg ("x")'), /quote/i);
  assert.throws(() => compile("a.pdf | rg 'unclosed"), /quote|unterminated|unclosed/i);
  assert.throws(() => compile("a.pdf | rg ''"), /1 to 200|empty|pattern/i);
  assert.throws(() => compile("a.pdf | rg 'x' hidden"), /operand|extra|unexpected/i);
  assert.throws(() => compile("a.pdf | rg '(?P<x'"), /Invalid RE2 regex/);
});

test('format/parse round trip preserves grouping, quoting and flags', () => {
  const text = "(a.docx | all; b.docx | hidden) | rg -Fi -A 2 --field comment 'a''b'";
  const ast = parseQuery(text);
  const formatted = formatQuery(ast);
  assert.deepEqual(formatQuery(parseQuery(formatted)), formatted);
  assert.equal(compile(text).query, compile(formatted).query);
  const wildcard = "reports/{foo,bar}.docx 'literal*' | hidden";
  assert.equal(formatQuery(parseQuery(wildcard)), wildcard);
});

test('branch descriptions keep only stages', () => {
  // outline before pages is invalid; test a valid branch instead
  assert.throws(() => compile('a.docx | pages 1 | outline'));
  const valid = compile('a.docx | all | outline | lines 2-4');
  assert.equal(describeBranch(valid.branches[0]).stages, 'all | outline | lines 2-4');
  assert.match(formatBranch(valid.branches[0]), /^a\.docx \| all \| outline \| lines 2-4$/);
});

test('exclusion path words are collected per source list and never become branches', () => {
  const inline = compile('a.pdf !b.pdf');
  assert.equal(inline.branches.length, 1);
  assert.equal(inline.pathWords.length, 1);
  assert.equal(inline.pathWords[0].text, 'a.pdf');
  assert.equal(inline.sourceLists.length, 1);
  assert.deepEqual(inline.sourceLists[0].positive.map(word => word.text), ['a.pdf']);
  assert.deepEqual(inline.sourceLists[0].exclusions.map(word => word.text), ['!b.pdf']);
  assert.equal(inline.query, 'a.pdf !b.pdf');

  const grouped = compile('(reports/*.pdf !reports/draft-*.pdf; notes/*.pdf) | outline');
  assert.equal(grouped.branches.length, 2);
  assert.deepEqual(grouped.pathWords.map(word => word.text), ['reports/*.pdf', 'notes/*.pdf']);
  assert.equal(grouped.sourceLists.length, 2);
  assert.deepEqual(grouped.sourceLists[0].exclusions.map(word => word.text), ['!reports/draft-*.pdf']);
  assert.equal(grouped.sourceLists[1].exclusions.length, 0);
  assert.equal(grouped.branches[0].sourceList, 0);
  assert.equal(grouped.branches[1].sourceList, 1);

  const syntaxMix = compile('a{1..2}.pdf !b[0-9].pdf');
  assert.equal(syntaxMix.branches.length, 1);
  assert.deepEqual(syntaxMix.sourceLists[0].exclusions.map(word => word.text), ['!b[0-9].pdf']);
  assert.equal(compile('a.pdf !!b.pdf').sourceLists[0].exclusions[0].text, '!!b.pdf');
  assert.equal(compile('a.pdf {b,c}.pdf').sourceLists[0].exclusions.length, 0);
  assert.equal(compile("'{!a,b}.pdf'").sourceLists[0].exclusions.length, 0);
});

test('quoted leading ! is a positive path while invalid exclusions fail statically', () => {
  const quotedLiteral = compile("'!a.pdf'");
  assert.equal(quotedLiteral.pathWords.length, 1);
  assert.equal(quotedLiteral.sourceLists[0].exclusions.length, 0);
  assert.equal(quotedLiteral.branches[0].path.text, '!a.pdf');

  const quotedBangPattern = compile("'!'a*.pdf");
  assert.equal(quotedBangPattern.pathWords.length, 1);
  assert.equal(quotedBangPattern.sourceLists[0].exclusions.length, 0);

  for (const query of ['!a.pdf', '!*.pdf', '!a.pdf !b.pdf']) {
    assert.throws(() => compile(query), /exclusion needs at least one positive path expression/i, query);
  }
  assert.throws(() => compile('(!a.pdf; b.pdf)'), /exclusion needs at least one positive path expression/i);
  assert.throws(() => compile('a.pdf !'), /Exclusion path must not be empty/i);
  assert.throws(() => compile("a.pdf !''"), /Exclusion path must not be empty/i);
});

test('format/parse round trip preserves bracket classes, sequences and exclusion words', () => {
  const text = 'a[!0-9].pdf b{01..03}.pdf !c*.pdf';
  const ast = parseQuery(text);
  const formatted = formatQuery(ast);
  assert.equal(formatted, text);
  assert.equal(formatQuery(parseQuery(formatted)), formatted);
  assert.equal(compile(formatted).query, text);
  assert.deepEqual(compile(formatted).sourceLists[0].exclusions.map(word => word.text), ['!c*.pdf']);
});

test('double-quoted fragments and quoted operators follow the same path/exclusion rules as single quotes', () => {
  const doubleQuoted = compile('"reports/[a-z]"*.pdf !"draft-*.pdf"');
  assert.equal(doubleQuoted.pathWords.length, 1);
  assert.equal(doubleQuoted.pathWords[0].text, 'reports/[a-z]*.pdf');
  assert.deepEqual(doubleQuoted.sourceLists[0].exclusions.map(word => word.text), ['!draft-*.pdf']);
  // In the exclusion body, the star is quoted literal text; the word is still
  // an exclusion because its first unquoted fragment starts with `!`.
  assert.equal(doubleQuoted.sourceLists[0].exclusions[0].fragments.some(fragment => fragment.quoted && fragment.text.includes('*')), true);

  const operators = compile('"a;b.pdf" "c|d.pdf"');
  assert.equal(operators.branches.length, 2);
  assert.deepEqual(operators.pathWords.map(word => word.text), ['a;b.pdf', 'c|d.pdf']);
  const quotedBang = compile('"!"c*.pdf');
  assert.equal(quotedBang.sourceLists[0].exclusions.length, 0);
  assert.equal(quotedBang.branches.length, 1);
});

test('exclusion count and word length limits fail statically with the offending range', () => {
  const sixtyFour = Array.from({ length: 64 }, (_, index) => `!b${index}.pdf`).join(' ');
  const allowed = compile(`a.pdf ${sixtyFour}`);
  assert.equal(allowed.sourceLists[0].exclusions.length, 64);
  assert.throws(() => compile(`a.pdf ${sixtyFour} !b64.pdf`), /at most 64 exclusion path words/i);

  const longest = `a.pdf !${'x'.repeat(4095)}`;
  assert.equal(compile(longest).sourceLists[0].exclusions[0].text.length, 4096);
  assert.throws(() => compile(`a.pdf !${'x'.repeat(4096)}`), /at most 4096 characters/i);
});
