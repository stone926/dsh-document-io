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
