import assert from 'node:assert/strict';
import test from 'node:test';
import { tokenizeQuery } from '../dist/query/lexer.js';
import { parseQuery } from '../dist/query/parser.js';
import { formatQuery, formatWord, formatSearchPattern } from '../dist/query/format.js';
import { QuerySyntaxError } from '../dist/query/syntax-types.js';

const canonical = source => formatQuery(parseQuery(source));

// Range-insensitive view of an AST (used to prove canonical formatting preserves
// structure, ordering, decoded spellings and search options).
function semantic(node) {
  if (Array.isArray(node)) return node.map(semantic);
  if (node && typeof node === 'object') {
    const out = {};
    for (const [key, value] of Object.entries(node)) {
      if (key === 'range' || key === 'raw' || key === 'spelling') continue;
      out[key] = semantic(value);
    }
    if (node.kind === 'pages' || node.kind === 'lines') delete out.word;
    return out;
  }
  return node;
}

function assertRoundTrip(source, expected = canonical(source)) {
  const ast = parseQuery(source);
  assert.equal(formatQuery(ast), expected, 'canonical spelling for ' + JSON.stringify(source));
  const reparsed = parseQuery(expected);
  assert.equal(formatQuery(reparsed), expected, 'formatting must be idempotent');
  assert.deepEqual(semantic(reparsed), semantic(ast), 'round trip must preserve semantics');
  return expected;
}

function syntaxError(source) {
  let error;
  try {
    parseQuery(source);
  } catch (caught) {
    error = caught;
  }
  assert.ok(error, 'expected a syntax error for ' + JSON.stringify(source));
  assert.ok(error instanceof QuerySyntaxError, 'expected QuerySyntaxError, got ' + error?.name + ': ' + error?.message);
  assert.equal(error.name, 'QuerySyntaxError');
  assert.equal(typeof error.message, 'string');
  assert.ok(error.message.length > 0);
  assert.ok(Number.isInteger(error.range.start) && Number.isInteger(error.range.end), 'range must be integer offsets');
  assert.ok(error.range.start >= 0 && error.range.start <= error.range.end && error.range.end <= source.length,
    'range must stay inside the source: ' + JSON.stringify(error.range));
  return error;
}

function assertSyntaxError(source, pattern) {
  const error = syntaxError(source);
  if (pattern) assert.match(error.message, pattern, 'message for ' + JSON.stringify(source));
  return error;
}

function stepOf(source, index = 0) {
  return parseQuery(source).roots[0].steps[index];
}

function specOf(source) {
  return stepOf(source).spec;
}

function searchError(source, pattern) {
  const error = assertSyntaxError(source, pattern);
  const word = source.slice(error.range.start, error.range.end);
  return { error, word };
}

test('lexer keeps quoted/unquoted fragments, raw spelling, operators and literal backslashes', () => {
  const source = "'Annual Reports'/*.pdf";
  const tokens = tokenizeQuery(source);
  assert.equal(tokens.length, 1);
  const [token] = tokens;
  assert.equal(token.kind, 'word');
  assert.equal(token.word.text, 'Annual Reports/*.pdf');
  assert.equal(token.word.raw, source);
  assert.deepEqual(token.word.range, { start: 0, end: 22 });
  assert.deepEqual(token.word.fragments, [
    { text: 'Annual Reports', quoted: true, raw: "'Annual Reports'", range: { start: 0, end: 16 } },
    { text: '/*.pdf', quoted: false, raw: '/*.pdf', range: { start: 16, end: 22 } },
  ]);

  // Both quote styles quote; a doubled same quote is one literal quote.
  const quoted = parseQuery(`"a ""quote"" b" 'O''Brien' 'a''b'`).roots[0].origin.paths;
  assert.deepEqual(quoted.map(word => word.text), ['a "quote" b', "O'Brien", "a'b"]);
  assert.ok(quoted.every(word => word.fragments.length === 1 && word.fragments[0].quoted));
  assert.equal(quoted[0].raw, '"a ""quote"" b"');
  assert.equal(quoted[0].fragments[0].raw, '"a ""quote"" b"');
  assert.deepEqual(quoted[0].fragments[0].range, { start: 0, end: 15 });

  // `| ; ( )` are operators only outside quotes; commas stay inside words.
  const mixed = "a.pdf|pages 1,3-5;(b.pdf | rg 'a|b'; c.pdf)|all";
  const mixedTokens = tokenizeQuery(mixed);
  assert.deepEqual(
    mixedTokens.map(item => item.kind === 'operator' ? item.operator : item.word.text),
    ['a.pdf', '|', 'pages', '1,3-5', ';', '(', 'b.pdf', '|', 'rg', 'a|b', ';', 'c.pdf', ')', '|', 'all'],
  );
  assert.equal(mixedTokens[3].word.fragments.length, 1, 'comma stays inside the spans word');
  assert.equal(mixedTokens[3].word.text, '1,3-5');
  assert.equal(mixedTokens[9].word.text, 'a|b', 'quoted pipe stays inside the pattern word');
  for (const item of mixedTokens) {
    assert.equal(mixed.slice(item.range.start, item.range.end), item.kind === 'word' ? item.word.raw : item.operator);
  }

  // Whitespace and newlines separate words; operators need no surrounding spaces.
  const multiline = tokenizeQuery('a.pdf\n|\r\nall ;\tb.pdf');
  assert.deepEqual(
    multiline.map(item => item.kind === 'operator' ? item.operator : item.word.text),
    ['a.pdf', '|', 'all', ';', 'b.pdf'],
  );

  // Backslash is literal: it never escapes a quote or a space.
  const windows = String.raw`'E:\Annual Reports\Q 1.pdf' | rg -i '\bchapter\s+\d+\b'`;
  const [pathWord, pipe, rgWord, iWord, patternWord] = tokenizeQuery(windows);
  assert.equal(pipe.operator, '|');
  assert.equal(pathWord.word.text, String.raw`E:\Annual Reports\Q 1.pdf`);
  assert.equal(rgWord.word.text, 'rg');
  assert.equal(iWord.word.text, '-i');
  assert.equal(patternWord.word.text, String.raw`\bchapter\s+\d+\b`);
  assert.equal(patternWord.word.raw, patternWord.word.fragments[0].raw);
  assert.ok(patternWord.word.fragments[0].quoted);

  // Doubled quotes and empty quoted fragments.
  const empty = parseQuery("''").roots[0].origin.paths[0];
  assert.equal(empty.text, '');
  assert.equal(empty.raw, "''");
  assert.equal(empty.fragments[0].quoted, true);
});

test('unterminated quotes report the offending quote range', () => {
  const single = "a.pdf | rg 'oops";
  const singleError = syntaxError(single);
  assert.match(singleError.message, /unterminated quote/i);
  assert.match(singleError.message, /'/);
  assert.deepEqual(singleError.range, { start: single.indexOf("'"), end: single.length });

  const double = 'a.pdf | rg "oops';
  const doubleError = syntaxError(double);
  assert.match(doubleError.message, /unterminated quote/i);
  assert.deepEqual(doubleError.range, { start: double.indexOf('"'), end: double.length });

  const midWord = "a.pdf | rg foo'bar";
  const midError = syntaxError(midWord);
  assert.deepEqual(midError.range, { start: midWord.indexOf("'"), end: midWord.length });

  // A backslash does not escape the closing quote.
  assert.equal(canonical(String.raw`a\b`), String.raw`a\b`);
  syntaxError(String.raw`'it\'s'`);
});

test('design-section examples parse and canonicalize as specified', () => {
  // Queries whose spelling is already canonical.
  for (const source of [
    'a.docx | outline; b.docx | all',
    'a.docx b.docx | hidden',
    'a.docx b.docx | (outline; all)',
    'a.pdf | pages 1-3; b.pdf | pages 5',
    'reports/{foo,bar,baz}.docx | hidden | rg -Fi confidential',
    'reports/**/*.pdf | pages 1-3 | lines 1-40 | rg -i revenue',
    String.raw`*.xlsx | recalc | range Sales!A1:F20 Cost!B2:D30 | rg --field formula 'SUM\('`,
    'report.pdf | (pages 1-5 | rg revenue; pages 6-10 | rg expense)',
    '*.pdf | pages 1-3 | (lines 1-5 | rg title; lines 6- | rg -C 1 risk)',
    'book.xlsx | (range Sales | rg --field value total; range Cost | rg --field formula SUM)',
    '*.xlsx | (visible; recalc) | range Sales!B2:B20',
    'book.xlsx | (all; recalc | all) | range Sales!C2:C10',
    'a.docx b.docx | (visible; hidden) | rg -Fi contract',
    '(a.docx | outline; b.docx | all) | lines 1-100',
    'a.docx b.docx | all | outline',
    'report.pdf | outline | rg risk',
    "book.xlsx | range 'O''Brien'!B:D 'A!B'!2:8 | rg -F C++",
    "'O''Brien (final).docx' | rg -F 'A | B; C'",
    'a.pdf | range Sales!A1:F20',
    'a.pdf | range *',
    'a.pdf | rg --field formula total',
    'a.pdf | rg --raw --field comment risk',
    'report.pdf | lines 20',
    'report.pdf | pages 2 | lines 20',
    'report.pdf | pages 1-5 | lines 1-3',
    'report.pdf | outline | lines 20-60',
    'report.pdf | outline | pages 2-4',
    'docio://deck.pptx/versions/2/slides/34/tables/1',
    'docio://course.pdf/versions/2 | pages 3-5 | lines 1-40 | rg -F -C 1 C++',
    'file:///E:/reports/2025.pdf',
    'docio://deck.pptx/versions/2/slides/3/media/1.mp4',
    'book.xlsx | recalc | range Sales!A1:F20',
    'a.pdf b.pdf | pages 1-3',
    '*.xlsx | recalc | range Sales!A1:F20',
  ]) {
    assertRoundTrip(source, source);
  }

  // Quotes that are not needed for a decoded pattern are dropped canonically;
  // path quotes and regex-significant quoting are kept.
  for (const [source, expected] of [
    ["(a.docx | outline; b.docx | all) | rg -Fi '风险'", '(a.docx | outline; b.docx | all) | rg -Fi 风险'],
    ["(a.pdf | pages 1-3; b.pdf | pages 5) | rg -Fi -C 1 '净利润'", '(a.pdf | pages 1-3; b.pdf | pages 5) | rg -Fi -C 1 净利润'],
    ["(budget.xlsx | recalc | range Sales!B2:B50; report.pdf | all | pages 3-8) | rg -F '净利润'", '(budget.xlsx | recalc | range Sales!B2:B50; report.pdf | all | pages 3-8) | rg -F 净利润'],
    ["book.xlsx | range 'O''Brien'!B:D 'A!B'!2:8 | rg -F 'C++'", "book.xlsx | range 'O''Brien'!B:D 'A!B'!2:8 | rg -F C++"],
    [String.raw`'E:\Annual Reports\Q 1.pdf' | rg -i '\bchapter\s+\d+\b'`, String.raw`'E:\Annual Reports\Q 1.pdf' | rg -i \bchapter\s+\d+\b`],
    ["a.pdf | rg -iF -A 2 -B 1 --raw --field comment 'x y'", "a.pdf | rg -Fi --raw -A 2 -B 1 --field comment 'x y'"],
    ['a.pdf | rg -F -- -draft', "a.pdf | rg -F '-draft'"],
    ['a.pdf | rg -- --', "a.pdf | rg '--'"],
    ['a.pdf   b.pdf |   all', 'a.pdf b.pdf | all'],
    ['a.pdf|all;b.pdf', 'a.pdf | all; b.pdf'],
    ['( a.pdf | outline ; b.pdf | all ) | rg x', '(a.pdf | outline; b.pdf | all) | rg x'],
    ['a.pdf | rg -F -i foo', 'a.pdf | rg -Fi foo'],
    ['a.pdf | rg -i -F foo', 'a.pdf | rg -Fi foo'],
    ['a.pdf | rg -iF foo', 'a.pdf | rg -Fi foo'],
    ['a.pdf | rg -A 1 -B 1 foo', 'a.pdf | rg -C 1 foo'],
    ['a.pdf | rg -A 2 -B 2 foo', 'a.pdf | rg -C 2 foo'],
    ['a.pdf | rg -A 2 -B 1 foo', 'a.pdf | rg -A 2 -B 1 foo'],
    ['a.pdf | rg -B 1 -A 2 foo', 'a.pdf | rg -A 2 -B 1 foo'],
    ['a.pdf | rg -B 1 foo', 'a.pdf | rg -B 1 foo'],
    ['a.pdf | rg --raw -i --field value foo', 'a.pdf | rg -i --raw --field value foo'],
    ['a.pdf | rg -C 0 foo', 'a.pdf | rg foo'],
    ['a.pdf | rg -A 0 foo', 'a.pdf | rg foo'],
    ['a.pdf | rg -A 0 -B 0 foo', 'a.pdf | rg foo'],
    ["a.pdf | rg 'x'", 'a.pdf | rg x'],
    ['"double quote"', "'double quote'"],
    ['a.pdf\n|\nall;\nb.pdf', 'a.pdf | all; b.pdf'],
    ['a.pdf | pages 3,1-2,3', 'a.pdf | pages 1-3'],
    ['a.pdf | pages 1-3,3-5', 'a.pdf | pages 1-5'],
    ['a.pdf | lines -3,5,8-', 'a.pdf | lines 1-3,5,8-'],
    ["a.pdf | rg --field 'formula' foo", 'a.pdf | rg --field formula foo'],
    ["a.pdf | rg -A '2' foo", 'a.pdf | rg -A 2 foo'],
  ]) {
    assertRoundTrip(source, expected);
  }
});

test('pipes bind tighter than semicolons and parentheses limit scope', () => {
  const twoRoots = parseQuery('a.pdf | all; b.pdf | hidden');
  assert.equal(twoRoots.roots.length, 2);
  assert.deepEqual(twoRoots.roots[0].steps.map(step => step.kind), ['all']);
  assert.deepEqual(twoRoots.roots[1].steps.map(step => step.kind), ['hidden']);
  assert.equal(twoRoots.roots[0].origin.kind, 'paths');
  assert.equal(twoRoots.roots[1].origin.kind, 'paths');

  const firstBare = parseQuery('a.pdf; b.pdf | all');
  assert.deepEqual(firstBare.roots.map(root => root.steps.map(step => step.kind)), [[], ['all']]);

  // Shared suffix: `(A; B) | S` applies S to both origins.
  const shared = parseQuery('(a.pdf | outline; b.pdf | all) | rg -Fi x');
  assert.equal(shared.roots.length, 1);
  assert.equal(shared.roots[0].origin.kind, 'group');
  assert.deepEqual(shared.roots[0].origin.query.roots.map(root => root.steps.map(step => step.kind)), [['outline'], ['all']]);
  assert.deepEqual(shared.roots[0].steps.map(step => step.kind), ['search']);
  assert.equal(shared.roots[0].steps[0].spec.ignoreCase, true);
  assert.equal(shared.roots[0].steps[0].spec.literal, true);

  // `X | (S; T)`: grouped arms in step position.
  const arms = parseQuery('a.pdf | (outline; all)');
  assert.equal(arms.roots.length, 1);
  assert.deepEqual(arms.roots[0].steps.map(step => step.kind), ['group']);
  const groupStep = arms.roots[0].steps[0];
  assert.deepEqual(groupStep.arms.map(arm => arm.steps.map(step => step.kind)), [['outline'], ['all']]);

  // Ordering per §2.1: `X | pages | (rg x; rg y)` vs `X | (pages | rg x; pages | rg y)`.
  const suffixGroup = parseQuery('a.pdf | pages 1-2 | (rg x; rg y)');
  assert.deepEqual(suffixGroup.roots[0].steps.map(step => step.kind), ['pages', 'group']);
  assert.deepEqual(suffixGroup.roots[0].steps[1].arms.map(arm => arm.steps.map(step => step.kind)), [['search'], ['search']]);

  const beforeGroup = parseQuery('a.pdf | (pages 1-2 | rg x; pages 1-2 | rg y)');
  assert.deepEqual(beforeGroup.roots[0].steps.map(step => step.kind), ['group']);
  assert.deepEqual(beforeGroup.roots[0].steps[0].arms.map(arm => arm.steps.map(step => step.kind)), [['pages', 'search'], ['pages', 'search']]);

  // Nested groups: a grouped stage may be an arm step, and an origin may be a group.
  const nested = parseQuery('a.pdf | ((outline; all); hidden)');
  const outer = nested.roots[0].steps[0];
  assert.equal(outer.kind, 'group');
  assert.deepEqual(outer.arms.map(arm => arm.steps.map(step => step.kind)), [['group'], ['hidden']]);
  assert.deepEqual(outer.arms[0].steps[0].arms.map(arm => arm.steps.map(step => step.kind)), [['outline'], ['all']]);

  const nestedOrigin = parseQuery('((a.pdf; b.pdf) | all; c.pdf) | hidden');
  const root = nestedOrigin.roots[0];
  assert.equal(root.origin.kind, 'group');
  assert.equal(root.origin.query.roots.length, 2);
  assert.equal(root.origin.query.roots[0].origin.kind, 'group');
  assert.equal(root.origin.query.roots[0].origin.query.roots.length, 2);
  assert.deepEqual(root.origin.query.roots[0].steps.map(step => step.kind), ['all']);
  assert.deepEqual(root.origin.query.roots[1].steps.map(step => step.kind), []);
  assert.deepEqual(root.steps.map(step => step.kind), ['hidden']);

  // Whitespace or its absence around operators does not matter.
  assert.equal(
    formatQuery(parseQuery('(a.pdf|outline;b.pdf|all)|rg x')),
    '(a.pdf | outline; b.pdf | all) | rg x',
  );
  assert.equal(
    formatQuery(parseQuery('a.pdf|pages 1|(rg x;rg y);b.pdf|hidden')),
    'a.pdf | pages 1 | (rg x; rg y); b.pdf | hidden',
  );

  // Arm steps keep their written order, including several stages per arm.
  const multiStepArms = parseQuery('book.xlsx | (range Sales | rg --field value total; range Cost | rg --field formula SUM)');
  assert.deepEqual(
    multiStepArms.roots[0].steps[0].arms.map(arm => arm.steps.map(step => step.kind)),
    [['range', 'search'], ['range', 'search']],
  );
  assert.deepEqual(multiStepArms.roots[0].steps[0].arms.map(arm => arm.steps[1].spec.field), ['value', 'formula']);
});

test('stage order and rg-as-terminal rules are compile-level, not parser errors', () => {
  for (const source of [
    'a.pdf | rg x | all',
    'a.pdf | rg x | rg y',
    'a.pdf | pages 1 | pages 2',
    'a.pdf | all | all',
    'a.pdf | outline | all',
    'a.pdf | lines 1 | pages 2',
    'a.pdf | range Sales | lines 1 | rg x | hidden',
    'a.pdf | recalc | recalc',
    'a.pdf | pages 1 | all',
    'a.pdf | pages 2 | all',
    '(a.pdf | pages 1; b.pdf) | pages 2',
    'a.pdf | (rg x; rg y) | hidden',
  ]) {
    const ast = parseQuery(source);
    assert.equal(ast.roots.length, 1, 'parser accepts ' + JSON.stringify(source));
    assertRoundTrip(source, source);
  }
  assert.deepEqual(parseQuery('a.pdf | rg x | all').roots[0].steps.map(step => step.kind), ['search', 'all']);
  assert.deepEqual(parseQuery('a.pdf | pages 1 | pages 2').roots[0].steps.map(step => step.kind), ['pages', 'pages']);
  assert.deepEqual(
    parseQuery('a.pdf | (rg x; rg y) | hidden').roots[0].steps.map(step => step.kind),
    ['group', 'hidden'],
  );
});

test('rg defaults, boolean flags and canonical flag spelling', () => {
  assert.deepEqual(specOf('a.pdf | rg foo'), {
    pattern: 'foo', literal: false, ignoreCase: false, raw: false, before: 0, after: 0,
  });
  assert.equal('field' in specOf('a.pdf | rg foo'), false);
  assert.deepEqual(specOf('a.pdf | rg -F foo'), {
    pattern: 'foo', literal: true, ignoreCase: false, raw: false, before: 0, after: 0,
  });
  assert.deepEqual(specOf('a.pdf | rg -i foo'), {
    pattern: 'foo', literal: false, ignoreCase: true, raw: false, before: 0, after: 0,
  });
  for (const flags of ['-Fi', '-iF', '-F -i', '-i -F']) {
    assert.deepEqual(specOf(`a.pdf | rg ${flags} foo`), {
      pattern: 'foo', literal: true, ignoreCase: true, raw: false, before: 0, after: 0,
    }, flags);
    assert.equal(canonical(`a.pdf | rg ${flags} foo`), 'a.pdf | rg -Fi foo', flags);
  }
  assert.equal(specOf('a.pdf | rg --raw foo').raw, true);
  assert.equal(specOf('a.pdf | rg --raw foo').literal, false);
  assert.equal(specOf('a.pdf | rg --raw foo').ignoreCase, false);
  assert.deepEqual(specOf('a.pdf | rg -Fi --raw foo'), {
    pattern: 'foo', literal: true, ignoreCase: true, raw: true, before: 0, after: 0,
  });
  assert.equal(canonical('a.pdf | rg --raw -Fi foo'), 'a.pdf | rg -Fi --raw foo');
  assert.equal(canonical('a.pdf | rg --raw foo'), 'a.pdf | rg --raw foo');
  assert.equal(canonical('a.pdf | rg -F --raw C++'), 'a.pdf | rg -F --raw C++');
});

test('rg context flags map to before/after and format as -C or -A/-B', () => {
  assert.deepEqual([specOf('a.pdf | rg -A 2 foo').before, specOf('a.pdf | rg -A 2 foo').after], [0, 2]);
  assert.deepEqual([specOf('a.pdf | rg -B 3 foo').before, specOf('a.pdf | rg -B 3 foo').after], [3, 0]);
  assert.deepEqual([specOf('a.pdf | rg -A 2 -B 1 foo').before, specOf('a.pdf | rg -A 2 -B 1 foo').after], [1, 2]);
  assert.deepEqual([specOf('a.pdf | rg -B 1 -A 2 foo').before, specOf('a.pdf | rg -B 1 -A 2 foo').after], [1, 2]);
  assert.deepEqual([specOf('a.pdf | rg -C 4 foo').before, specOf('a.pdf | rg -C 4 foo').after], [4, 4]);
  assert.deepEqual([specOf('a.pdf | rg -A 2 -B 2 foo').before, specOf('a.pdf | rg -A 2 -B 2 foo').after], [2, 2]);
  assert.deepEqual([specOf('a.pdf | rg -A 0 foo').before, specOf('a.pdf | rg -A 0 foo').after], [0, 0]);
  assert.deepEqual([specOf('a.pdf | rg -C 0 foo').before, specOf('a.pdf | rg -C 0 foo').after], [0, 0]);
  // No context is written when both sides are zero.
  assert.equal(canonical('a.pdf | rg -A 0 -B 0 foo'), 'a.pdf | rg foo');
  assert.equal(canonical('a.pdf | rg -C 0 foo'), 'a.pdf | rg foo');
  // Equal positive sides collapse to -C; asymmetric sides keep -A then -B.
  assert.equal(canonical('a.pdf | rg -A 2 -B 2 foo'), 'a.pdf | rg -C 2 foo');
  assert.equal(canonical('a.pdf | rg -A 2 -B 1 foo'), 'a.pdf | rg -A 2 -B 1 foo');
  assert.equal(canonical('a.pdf | rg -B 1 foo'), 'a.pdf | rg -B 1 foo');
  assert.equal(canonical('a.pdf | rg -A 2 foo'), 'a.pdf | rg -A 2 foo');
  // The parser accepts any non-negative safe integer; readLimit is a compile check.
  assert.deepEqual([specOf('a.pdf | rg -A 12345 foo').before, specOf('a.pdf | rg -A 12345 foo').after], [0, 12345]);
  assert.equal(canonical('a.pdf | rg -A 12345 foo'), 'a.pdf | rg -A 12345 foo');
  assert.deepEqual([specOf('a.pdf | rg -C 9007199254740991 foo').before, specOf('a.pdf | rg -C 9007199254740991 foo').after], [9007199254740991, 9007199254740991]);
});

test('rg --field values parse and format in canonical position', () => {
  for (const field of ['value', 'formula', 'comment', 'link']) {
    const source = `a.pdf | rg --field ${field} foo`;
    assert.equal(specOf(source).field, field);
    assert.equal(canonical(source), source);
  }
  const all = specOf('a.pdf | rg --field formula --raw -Fi -C 2 x');
  assert.equal(all.field, 'formula');
  assert.equal(all.raw, true);
  assert.equal(all.literal, true);
  assert.equal(all.ignoreCase, true);
  assert.equal(all.before, 2);
  assert.equal(all.after, 2);
  assert.equal(canonical('a.pdf | rg --field formula --raw -Fi -C 2 x'), 'a.pdf | rg -Fi --raw -C 2 --field formula x');
  assert.equal(canonical('a.pdf | rg -F --raw -C 1 --field comment x'), 'a.pdf | rg -F --raw -C 1 --field comment x');
});

test('rg -- terminator allows leading-dash patterns and canonical quoting', () => {
  assert.equal(specOf('a.pdf | rg -F -- -draft').pattern, '-draft');
  assert.equal(specOf('a.pdf | rg -F -- -draft').literal, true);
  assert.equal(specOf('a.pdf | rg -- --raw').pattern, '--raw');
  assert.equal(specOf('a.pdf | rg -- --raw').raw, false);
  assert.equal(specOf('a.pdf | rg --raw -- -F').pattern, '-F');
  assert.equal(specOf('a.pdf | rg --raw -- -F').raw, true);
  assert.equal(specOf('a.pdf | rg -- -').pattern, '-');
  assert.equal(specOf('a.pdf | rg -- --').pattern, '--');
  assert.equal(specOf("a.pdf | rg '-F'").pattern, '-F');
  assert.equal(specOf("a.pdf | rg '-F'").literal, false);
  assert.equal(specOf("a.pdf | rg '--raw'").raw, false);
  assert.equal(specOf("a.pdf | rg '--raw'").pattern, '--raw');
  assert.equal(specOf("a.pdf | rg -- '-draft'").pattern, '-draft');
  // A quoted pattern never reads as a flag, so canonical output drops `--`.
  assert.equal(canonical('a.pdf | rg -F -- -draft'), "a.pdf | rg -F '-draft'");
  assert.equal(canonical('a.pdf | rg -- -draft'), "a.pdf | rg '-draft'");
  assert.equal(canonical('a.pdf | rg -- --'), "a.pdf | rg '--'");
  assert.equal(canonical('a.pdf | rg --raw -- -F'), "a.pdf | rg --raw '-F'");
  for (const source of [
    'a.pdf | rg -F -- -draft',
    'a.pdf | rg -- --raw',
    'a.pdf | rg --raw -- -F',
    'a.pdf | rg -- -',
    'a.pdf | rg -- --',
    "a.pdf | rg '-F'",
    "a.pdf | rg -- '-draft'",
  ]) {
    assertRoundTrip(source, canonical(source));
  }
});

test('rg patterns decode quotes, preserve spaces and validate 1..200 code points', () => {
  assert.equal(specOf("a.pdf | rg 'a|b'").pattern, 'a|b');
  assert.equal(specOf('a.pdf | rg "a b"').pattern, 'a b');
  assert.equal(specOf("a.pdf | rg ' x '").pattern, ' x ');
  assert.equal(specOf('a.pdf | rg "don\'t"').pattern, "don't");
  assert.equal(specOf(String.raw`a.pdf | rg '\bchapter\s+\d+\b'`).pattern, String.raw`\bchapter\s+\d+\b`);
  assert.equal(specOf("a.pdf | rg 'a''b'").pattern, "a'b");
  assert.equal(specOf("a.pdf | rg 'a b'c").pattern, 'a bc');
  assert.equal(specOf('a.pdf | rg a\\b').pattern, String.raw`a\b`);
  assert.equal(specOf(`a.pdf | rg "a"'b'`).pattern, 'ab');
  assert.equal(specOf('a.pdf | rg sum').pattern, 'sum');

  assert.equal(canonical("a.pdf | rg 'a|b'"), "a.pdf | rg 'a|b'");
  assert.equal(canonical('a.pdf | rg "a b"'), "a.pdf | rg 'a b'");
  assert.equal(canonical("a.pdf | rg ' x '"), "a.pdf | rg ' x '");
  assert.equal(canonical(`a.pdf | rg "don't"`), "a.pdf | rg 'don''t'");
  assert.equal(canonical(`a.pdf | rg 'a"b'`), `a.pdf | rg 'a"b'`);
  assert.equal(canonical("a.pdf | rg 'a;b'"), "a.pdf | rg 'a;b'");
  assert.equal(canonical("a.pdf | rg '(a|b)'"), "a.pdf | rg '(a|b)'");
  assert.equal(canonical("a.pdf | rg 'risk'"), 'a.pdf | rg risk');
  assert.equal(canonical('a.pdf | rg Q[1-4]'), 'a.pdf | rg Q[1-4]');

  const ascii200 = 'a'.repeat(200);
  assert.equal(specOf(`a.pdf | rg ${ascii200}`).pattern, ascii200);
  assert.equal(canonical(`a.pdf | rg ${ascii200}`), `a.pdf | rg ${ascii200}`);
  const emoji200 = '😀'.repeat(200);
  assert.equal(specOf(`a.pdf | rg ${emoji200}`).pattern, emoji200);
  assert.equal(canonical(`a.pdf | rg ${emoji200}`), `a.pdf | rg ${emoji200}`);

  assertSyntaxError(`a.pdf | rg ${'a'.repeat(201)}`, /1 to 200 Unicode code points/);
  assertSyntaxError(`a.pdf | rg ${'😀'.repeat(201)}`, /1 to 200 Unicode code points/);
  assertSyntaxError("a.pdf | rg ''", /1 to 200 Unicode code points/);
  assertSyntaxError('a.pdf | rg ""', /1 to 200 Unicode code points/);

  // Round-trip decoded text including leading/trailing spaces and embedded quotes.
  for (const source of [
    "a.pdf | rg 'a|b'",
    'a.pdf | rg "a b"',
    "a.pdf | rg ' x '",
    `a.pdf | rg "don't"`,
    `a.pdf | rg 'a"b'`,
    "a.pdf | rg 'a''b'",
    String.raw`a.pdf | rg '\bchapter\s+\d+\b'`,
  ]) {
    assertRoundTrip(source, canonical(source));
  }
});

test('formatSearchPattern quotes minimally and round-trips through parseQuery', () => {
  assert.equal(formatSearchPattern('risk'), 'risk');
  assert.equal(formatSearchPattern('C++'), 'C++');
  assert.equal(formatSearchPattern('Q[1-4]'), 'Q[1-4]');
  assert.equal(formatSearchPattern('a*b'), 'a*b');
  assert.equal(formatSearchPattern('a,b'), 'a,b');
  assert.equal(formatSearchPattern(String.raw`a\b`), String.raw`a\b`);
  assert.equal(formatSearchPattern(String.raw`SUM\(`), String.raw`'SUM\('`);
  assert.equal(formatSearchPattern('a|b'), "'a|b'");
  assert.equal(formatSearchPattern('a b'), "'a b'");
  assert.equal(formatSearchPattern(' x '), "' x '");
  assert.equal(formatSearchPattern(''), "''");
  assert.equal(formatSearchPattern("don't"), "'don''t'");
  assert.equal(formatSearchPattern('a"b'), "'a\"b'");
  assert.equal(formatSearchPattern('-draft'), "'-draft'");
  assert.equal(formatSearchPattern('-'), "'-'");
  assert.equal(formatSearchPattern('--'), "'--'");
  assert.equal(formatSearchPattern('a;b'), "'a;b'");
  assert.equal(formatSearchPattern('(a)'), "'(a)'");

  for (const pattern of [
    'risk', 'C++', 'Q[1-4]', 'a*b', 'a,b', String.raw`a\b`, String.raw`SUM\(`,
    'a|b', 'a b', ' x ', "don't", 'a"b', "'abc", "abc'", '-draft', '-', '--', 'a;b', '(a)', 'a\nb',
  ]) {
    const formatted = formatSearchPattern(pattern);
    const parsed = parseQuery('a.pdf | rg ' + formatted).roots[0].steps[0].spec;
    assert.equal(parsed.pattern, pattern, 'pattern ' + JSON.stringify(pattern));
    assert.equal(parsed.literal, false);
    assert.equal(parsed.ignoreCase, false);
    assert.equal(parsed.raw, false);
  }
});

test('formatWord preserves quoted vs unquoted fragments and wildcard/literal intent', () => {
  const wordsOf = source => parseQuery(source).roots[0].origin.paths;

  const bare = wordsOf('a*b.pdf')[0];
  const quoted = wordsOf("'a*b.pdf'")[0];
  assert.equal(bare.text, 'a*b.pdf');
  assert.equal(quoted.text, 'a*b.pdf');
  assert.equal(bare.fragments[0].quoted, false);
  assert.equal(quoted.fragments[0].quoted, true);
  assert.equal(formatWord(bare), 'a*b.pdf');
  assert.equal(formatWord(quoted), "'a*b.pdf'");
  assert.equal(canonical('a*b.pdf'), 'a*b.pdf');
  assert.equal(canonical("'a*b.pdf'"), "'a*b.pdf'");

  const adjacent = wordsOf("'Annual Reports'/*.pdf")[0];
  assert.equal(adjacent.text, 'Annual Reports/*.pdf');
  assert.deepEqual(adjacent.fragments.map(fragment => [fragment.text, fragment.quoted]),
    [['Annual Reports', true], ['/*.pdf', false]]);
  assert.equal(formatWord(adjacent), "'Annual Reports'/*.pdf");
  assert.equal(canonical("'Annual Reports'/*.pdf"), "'Annual Reports'/*.pdf");

  // Canonical single-quote style with doubled embedded quotes.
  assert.equal(formatWord(wordsOf('"double quoted"')[0]), "'double quoted'");
  assert.equal(formatWord(wordsOf('"a""b"')[0]), "'a\"b'");
  assert.equal(formatWord(wordsOf("'a''b'")[0]), "'a''b'");
  assert.equal(formatWord(wordsOf("'O''Brien (final).docx'")[0]), "'O''Brien (final).docx'");
  assert.equal(formatWord(wordsOf("'a'\"b\"c")[0]), "'a''b'c");
  assert.equal(canonical('"double quoted"'), "'double quoted'");

  // Quoting may start or end mid-word; quoted fragments stay quoted.
  const mixed = wordsOf("ab'cd ef'gh")[0];
  assert.equal(mixed.text, 'abcd efgh');
  assert.deepEqual(mixed.fragments.map(fragment => [fragment.text, fragment.quoted]),
    [['ab', false], ['cd ef', true], ['gh', false]]);
  assert.equal(formatWord(mixed), "ab'cd ef'gh");
  assert.deepEqual(mixed.fragments.map(fragment => [fragment.raw, fragment.range]),
    [["ab", { start: 0, end: 2 }], ["'cd ef'", { start: 2, end: 9 }], ["gh", { start: 9, end: 11 }]]);
  assert.equal(mixed.raw, "ab'cd ef'gh");

  // Backslashes stay literal, including before a quote.
  const windows = wordsOf(String.raw`'E:\Annual Reports\Q 1.pdf'`)[0];
  assert.equal(windows.text, String.raw`E:\Annual Reports\Q 1.pdf`);
  assert.equal(formatWord(windows), String.raw`'E:\Annual Reports\Q 1.pdf'`);
  assert.equal(formatWord(wordsOf(String.raw`a\b`)[0]), String.raw`a\b`);
  assert.equal(formatWord(wordsOf('a\\')[0]), 'a\\');

  // Operators and spaces inside quotes remain one word; commas/braces stay literal.
  for (const text of ['a;b.pdf', 'a|b.pdf', 'a(b).pdf', 'a; b.pdf', 'a) b']) {
    const word = wordsOf(`'${text}'`)[0];
    assert.equal(word.text, text);
    assert.equal(formatWord(word), `'${text}'`);
    assert.equal(parseQuery(formatWord(word)).roots[0].origin.paths[0].text, text);
  }
  const braces = wordsOf('reports/{foo,bar,baz}.docx')[0];
  assert.equal(braces.text, 'reports/{foo,bar,baz}.docx');
  assert.equal(formatWord(braces), 'reports/{foo,bar,baz}.docx');
  assert.ok(braces.fragments.every(fragment => !fragment.quoted));

  // Empty quoted word keeps its quotes.
  const empty = wordsOf("''")[0];
  assert.equal(empty.text, '');
  assert.equal(formatWord(empty), "''");
  assert.equal(canonical("''"), "''");

  // Defensive quoting for unquoted fragments that would tokenize differently.
  const synthetic = (text, quoted = false) => ({
    text,
    raw: quoted ? `'${text.replaceAll("'", "''")}'` : text,
    fragments: [{ text, quoted, raw: quoted ? `'${text.replaceAll("'", "''")}'` : text, range: { start: 0, end: text.length } }],
    range: { start: 0, end: text.length },
  });
  for (const text of ['a b', 'a|b', 'a;b', 'a(b)', "a'b", 'a"b', 'a\nb']) {
    const formatted = formatWord(synthetic(text));
    assert.equal(parseQuery(formatted).roots[0].origin.paths[0].text, text, 'defensive quoting for ' + JSON.stringify(text));
  }
  assert.equal(formatWord(synthetic('a,b')), 'a,b');
  assert.equal(formatWord(synthetic('a*b')), 'a*b');
  assert.equal(formatWord(synthetic(String.raw`a\b`)), String.raw`a\b`);
  assert.equal(formatWord(synthetic('plain', true)), "'plain'", 'quoted fragments stay quoted even when unnecessary');
  assert.equal(formatWord(synthetic('', false)), "''");
  assert.equal(formatWord({ text: 'empty', raw: '', fragments: [], range: { start: 0, end: 0 } }), 'empty');

  for (const source of [
    'a*b.pdf',
    "'a*b.pdf'",
    "'Annual Reports'/*.pdf",
    'reports/{foo,bar,baz}.docx',
    "'a;b.pdf'",
    "'a|b.pdf'",
    "'a(b).pdf'",
    "'a b'.pdf",
    "ab'cd ef'gh",
    String.raw`'E:\Annual Reports\Q 1.pdf'`,
    "'O''Brien (final).docx'",
  ]) {
    const before = parseQuery(source).roots[0].origin.paths[0];
    const after = parseQuery(formatWord(before)).roots[0].origin.paths[0];
    assert.equal(after.text, before.text);
    assert.deepEqual(after.fragments.map(fragment => [fragment.text, fragment.quoted]),
      before.fragments.map(fragment => [fragment.text, fragment.quoted]));
    assert.equal(canonical(formatWord(before)), formatWord(before));
  }
});

test('range consumes area words, including quoted sheet names and quoted wildcards', () => {
  const source = "book.xlsx | range 'O''Brien'!B:D 'A!B'!2:8 | rg -F 'C++'";
  const root = parseQuery(source).roots[0];
  assert.deepEqual(root.steps.map(step => step.kind), ['range', 'search']);
  const rangeStep = root.steps[0];
  assert.equal(rangeStep.areas.length, 2);
  assert.deepEqual(rangeStep.areas.map(area => area.text), ["O'Brien!B:D", 'A!B!2:8']);
  assert.deepEqual(rangeStep.areas[0].fragments.map(fragment => [fragment.text, fragment.quoted]),
    [["O'Brien", true], ['!B:D', false]]);
  assert.deepEqual(rangeStep.areas[1].fragments.map(fragment => [fragment.text, fragment.quoted]),
    [['A!B', true], ['!2:8', false]]);
  assert.equal(rangeStep.areas[0].raw, "'O''Brien'!B:D");
  assert.equal(rangeStep.areas[1].raw, "'A!B'!2:8");
  assert.equal(canonical(source), "book.xlsx | range 'O''Brien'!B:D 'A!B'!2:8 | rg -F C++");
  assertRoundTrip(source, "book.xlsx | range 'O''Brien'!B:D 'A!B'!2:8 | rg -F C++");

  const star = parseQuery('a.xlsx | range *');
  assert.deepEqual(star.roots[0].steps[0].areas.map(area => area.text), ['*']);
  assert.ok(star.roots[0].steps[0].areas[0].fragments.every(fragment => !fragment.quoted));
  assert.equal(canonical('a.xlsx | range *'), 'a.xlsx | range *');

  const quotedStar = parseQuery("a.xlsx | range '*'").roots[0].steps[0].areas[0];
  assert.equal(quotedStar.text, '*');
  assert.equal(quotedStar.fragments[0].quoted, true, 'quoted * must stay distinguishable for the compiler');
  assert.equal(canonical("a.xlsx | range '*'"), "a.xlsx | range '*'");

  for (const query of [
    '*.xlsx | recalc | range Sales!A1:F20 Cost!B2:D30 | rg --field formula SUM',
    "a.xlsx | range 'Q 1'!A1:F20",
    "a.xlsx | range 'Q 1'!2:8",
    'a.xlsx | range Sales',
    'a.xlsx | range Sales!B:D',
    "a.xlsx | range 'P3' '1'!A1",
    'a.xlsx | range A1',
  ]) {
    assertRoundTrip(query, query);
  }

  const multi = parseQuery('a.xlsx | range Sales!A1:F20 Cost!B2:D30');
  assert.deepEqual(multi.roots[0].steps[0].areas.map(area => area.text), ['Sales!A1:F20', 'Cost!B2:D30']);

  // range is greedy until an operator or EOF; area semantics are validated later by the compiler.
  const greedy = parseQuery('a.xlsx | range Sales!A1:B2 C1:D4 tail');
  assert.deepEqual(greedy.roots[0].steps[0].areas.map(area => area.text), ['Sales!A1:B2', 'C1:D4', 'tail']);
  assert.equal(canonical('a.xlsx | range Sales!A1:B2 C1:D4 tail'), 'a.xlsx | range Sales!A1:B2 C1:D4 tail');
  const stopped = parseQuery('a.xlsx | range Sales!A1:B2 | rg x');
  assert.equal(stopped.roots[0].steps[0].areas.length, 1);
  assert.deepEqual(stopped.roots[0].steps.map(step => step.kind), ['range', 'search']);
  assert.equal(canonical('a.xlsx | range Sales!A1:B2 | rg x'), 'a.xlsx | range Sales!A1:B2 | rg x');
});

test('pages and lines parse, sort and merge spans and format with formatIntervals', () => {
  const merged = stepOf('a.pdf | pages 3,1-2,3');
  assert.equal(merged.kind, 'pages');
  assert.deepEqual(merged.intervals, [{ start: 1, end: 3 }]);
  assert.equal(merged.spelling, '1-3', 'spelling is canonical for dedupe and descriptions');
  assert.equal(merged.word.text, '3,1-2,3');
  assert.equal(merged.word.raw, '3,1-2,3');
  assert.equal(formatQuery(parseQuery('a.pdf | pages 3,1-2,3')), 'a.pdf | pages 1-3');

  const open = stepOf('a.pdf | pages 2,4-6,8-');
  assert.deepEqual(open.intervals.slice(0, 2), [{ start: 2, end: 2 }, { start: 4, end: 6 }]);
  assert.equal(open.intervals[2].start, 8);
  assert.equal(open.intervals[2].end, Infinity);
  assert.equal(open.spelling, '2,4-6,8-');
  assert.equal(canonical('a.pdf | pages 2,4-6,8-'), 'a.pdf | pages 2,4-6,8-');

  assert.deepEqual(stepOf('a.pdf | lines -3,5,8-').intervals, [
    { start: 1, end: 3 }, { start: 5, end: 5 }, { start: 8, end: Infinity },
  ]);
  assert.equal(stepOf('a.pdf | lines -3,5,8-').spelling, '1-3,5,8-');
  assert.equal(stepOf('a.pdf | lines -3,5,8-').word.text, '-3,5,8-');
  assert.equal(canonical('a.pdf | lines -3,5,8-'), 'a.pdf | lines 1-3,5,8-');

  assert.deepEqual(stepOf('a.pdf | pages 1-').intervals, [{ start: 1, end: Infinity }]);
  assert.deepEqual(stepOf('a.pdf | lines 5').intervals, [{ start: 5, end: 5 }]);
  assert.deepEqual(stepOf('a.pdf | pages -3').intervals, [{ start: 1, end: 3 }]);
  assert.deepEqual(stepOf('a.pdf | pages 1-3,3-5').intervals, [{ start: 1, end: 5 }]);
  assert.equal(canonical('a.pdf | pages 1-3,3-5'), 'a.pdf | pages 1-5');
  // Quoted spans are decoded before parsing; canonical output is unquoted and merged.
  assert.deepEqual(stepOf("a.pdf | pages '1, 3-5'").intervals, [{ start: 1, end: 1 }, { start: 3, end: 5 }]);
  assert.equal(stepOf("a.pdf | pages '1, 3-5'").spelling, '1,3-5');
  assert.equal(stepOf("a.pdf | pages '1, 3-5'").word.text, '1, 3-5');
  assert.equal(canonical("a.pdf | pages '1, 3-5'"), 'a.pdf | pages 1,3-5');
  // Spelling is semantic: different interval texts that select the same spans agree.
  assert.equal(stepOf('a.pdf | pages 5,1,3').spelling, stepOf('a.pdf | pages 1,3,5').spelling);
  assert.equal(stepOf('a.pdf | pages 1-3,3-5').spelling, stepOf('a.pdf | pages 1-5').spelling);

  // lines may follow pages; both canonicalize independently.
  assert.equal(canonical('a.pdf | pages 1-5 | lines 2,1'), 'a.pdf | pages 1-5 | lines 1-2');
  assert.deepEqual(parseQuery('a.pdf | pages 1-5 | lines 2,1').roots[0].steps.map(step => step.kind), ['pages', 'lines']);

  // Step and span-word ranges.
  const source = 'a.pdf | pages  1-3  | lines 2';
  const ast = parseQuery(source);
  const pages = ast.roots[0].steps[0];
  assert.equal(source.slice(pages.range.start, pages.range.end), 'pages  1-3');
  assert.equal(source.slice(pages.word.range.start, pages.word.range.end), '1-3');
  const lines = ast.roots[0].steps[1];
  assert.equal(source.slice(lines.range.start, lines.range.end), 'lines 2');
  assert.equal(source.slice(lines.word.range.start, lines.word.range.end), '2');
});

test('raw spellings and original source ranges cover words, steps and groups', () => {
  const source = " (a.pdf b.pdf | pages  1-3 | (outline; all)) | rg -Fi -C 1 'x y' ; c.pdf | lines 2,5- ";
  const ast = parseQuery(source);
  assert.equal(ast.range.start, source.indexOf('('));
  assert.equal(ast.range.end, source.lastIndexOf('-') + 1);
  assert.equal(source.slice(ast.range.start, ast.range.end),
    "(a.pdf b.pdf | pages  1-3 | (outline; all)) | rg -Fi -C 1 'x y' ; c.pdf | lines 2,5-");

  const root0 = ast.roots[0];
  assert.equal(source.slice(root0.range.start, root0.range.end),
    "(a.pdf b.pdf | pages  1-3 | (outline; all)) | rg -Fi -C 1 'x y'");
  assert.equal(root0.origin.kind, 'group');
  assert.equal(source.slice(root0.origin.range.start, root0.origin.range.end),
    '(a.pdf b.pdf | pages  1-3 | (outline; all))');

  const inner = root0.origin.query;
  assert.equal(source.slice(inner.range.start, inner.range.end), 'a.pdf b.pdf | pages  1-3 | (outline; all)');
  const innerRoot = inner.roots[0];
  assert.equal(source.slice(innerRoot.range.start, innerRoot.range.end), 'a.pdf b.pdf | pages  1-3 | (outline; all)');
  assert.deepEqual(innerRoot.origin.paths.map(word => source.slice(word.range.start, word.range.end)), ['a.pdf', 'b.pdf']);
  assert.deepEqual(innerRoot.origin.paths.map(word => word.raw), ['a.pdf', 'b.pdf']);
  assert.deepEqual(innerRoot.origin.paths.map(word => word.range.start), [source.indexOf('a.pdf'), source.indexOf('b.pdf')]);

  const pages = innerRoot.steps[0];
  assert.equal(pages.kind, 'pages');
  assert.equal(source.slice(pages.range.start, pages.range.end), 'pages  1-3');
  assert.equal(source.slice(pages.word.range.start, pages.word.range.end), '1-3');
  assert.equal(pages.word.raw, '1-3');

  const grouped = innerRoot.steps[1];
  assert.equal(grouped.kind, 'group');
  assert.equal(source.slice(grouped.range.start, grouped.range.end), '(outline; all)');
  assert.deepEqual(grouped.arms.map(arm => source.slice(arm.range.start, arm.range.end)), ['outline', 'all']);
  assert.deepEqual(grouped.arms.map(arm => arm.steps.map(step => source.slice(step.range.start, step.range.end))), [['outline'], ['all']]);
  assert.deepEqual(grouped.arms.map(arm => arm.steps.map(step => step.word.raw)), [['outline'], ['all']]);
  assert.deepEqual(grouped.arms.map(arm => arm.steps.map(step => step.word.range.start)),
    [[source.indexOf('outline')], [source.indexOf('all')]]);

  const search = root0.steps[0];
  assert.equal(search.kind, 'search');
  assert.equal(source.slice(search.range.start, search.range.end), "rg -Fi -C 1 'x y'");
  assert.equal(search.spec.pattern, 'x y');
  assert.equal(search.spec.before, 1);
  assert.equal(search.spec.after, 1);

  const root1 = ast.roots[1];
  assert.equal(source.slice(root1.range.start, root1.range.end), 'c.pdf | lines 2,5-');
  assert.equal(source.slice(root1.origin.paths[0].range.start, root1.origin.paths[0].range.end), 'c.pdf');
  assert.equal(root1.steps[0].kind, 'lines');
  assert.equal(root1.steps[0].spelling, '2,5-');
  assert.deepEqual(root1.steps[0].intervals.slice(0, 1), [{ start: 2, end: 2 }]);
  assert.equal(root1.steps[0].intervals[1].start, 5);
  assert.equal(root1.steps[0].intervals[1].end, Infinity);

  // Every word token's range slices back to its exact raw spelling.
  for (const token of tokenizeQuery(source)) {
    if (token.kind === 'word') {
      assert.equal(source.slice(token.range.start, token.range.end), token.word.raw);
      for (const fragment of token.word.fragments) {
        assert.equal(source.slice(fragment.range.start, fragment.range.end), fragment.raw);
      }
    }
  }
});

test('empty queries, empty branches, empty groups and unclosed groups are specific syntax errors', () => {
  for (const source of ['', '   ', ' \n\t ']) {
    const error = assertSyntaxError(source, /empty/i);
    assert.deepEqual(error.range, { start: 0, end: source.length });
  }

  const leading = assertSyntaxError('; a.pdf', /empty branch/i);
  assert.deepEqual(leading.range, { start: 0, end: 1 });
  const trailing = assertSyntaxError('a.pdf;', /empty branch/i);
  assert.equal('a.pdf;'.slice(trailing.range.start, trailing.range.end), ';');
  assert.match(trailing.message, /trailing|add another query/i);
  assertSyntaxError('a.pdf;; b.pdf', /empty branch/i);
  assertSyntaxError('a.pdf | (; all)', /empty branch/i);
  assertSyntaxError('a.pdf | (all;)', /empty branch/i);
  assertSyntaxError('a.pdf | (all;; hidden)', /empty branch/i);
  assertSyntaxError('(; a.pdf)', /empty branch/i);
  assertSyntaxError('(a.pdf; )', /empty branch/i);

  const emptyGroup = assertSyntaxError('()', /empty group/i);
  assert.deepEqual(emptyGroup.range, { start: 0, end: 2 });
  const spacedGroup = assertSyntaxError('( )', /empty group/i);
  assert.deepEqual(spacedGroup.range, { start: 0, end: 3 });
  const stepGroup = assertSyntaxError('a.pdf | ()', /empty group/i);
  assert.equal('a.pdf | ()'.slice(stepGroup.range.start, stepGroup.range.end), '()');

  // A grouped stage needs at least two `;`-separated alternatives.
  assertSyntaxError('a.pdf | (all)', /two alternatives/i);
  assertSyntaxError('a.pdf | ((outline; all))', /two alternatives/i);
  assertSyntaxError('a.pdf | (all | rg x)', /two alternatives/i);

  const unclosed = assertSyntaxError('(a.pdf | all', /unclosed group/i);
  assert.match(unclosed.message, /\)/);
  assert.deepEqual(unclosed.range, { start: 0, end: '(a.pdf | all'.length });
  const unclosedStep = assertSyntaxError('a.pdf | (all; hidden', /unclosed group/i);
  assert.equal(unclosedStep.range.start, 'a.pdf | (all; hidden'.indexOf('('));
  assert.equal(unclosedStep.range.end, 'a.pdf | (all; hidden'.length);
  const unclosedOuter = assertSyntaxError('((a.pdf | all)', /unclosed group/i);
  assert.equal(unclosedOuter.range.start, 0);
  assertSyntaxError('a.pdf | (all; hidden;', /unclosed group/i);

  for (const source of ['a.pdf)', 'a.pdf | all )', '(a.pdf))', 'a.pdf | (all; hidden))']) {
    assertSyntaxError(source, /unexpected '\)'/i);
  }
  assertSyntaxError('a.pdf (b.pdf)', /unexpected '\('/i);
  assertSyntaxError('a.pdf | all (x; y)', /unexpected '\('/i);
  assertSyntaxError('a.pdf | (all; hidden) extra', /unexpected/i);
});

test('leading/trailing pipes and missing stages are specific syntax errors', () => {
  const leading = assertSyntaxError('| a.pdf', /origin before '\|'/i);
  assert.deepEqual(leading.range, { start: 0, end: 1 });
  assertSyntaxError('a.pdf |', /missing stage after '\|'/i);
  assertSyntaxError('a.pdf |', /trailing/i);
  const doublePipe = assertSyntaxError('a.pdf || all', /missing stage after '\|'/i);
  assert.equal('a.pdf || all'.slice(doublePipe.range.start, doublePipe.range.end), '|');
  assertSyntaxError('a.pdf | ; b.pdf', /missing stage/i);
  assertSyntaxError('a.pdf | (all |; hidden)', /missing stage after '\|'/i);
  assertSyntaxError('a.pdf | (all | )', /missing stage after '\|'/i);
  assertSyntaxError('a.pdf | (all | | hidden; x)', /missing stage after '\|'/i);
  assertSyntaxError('a.pdf | (all |)', /missing stage after '\|'/i);
  assertSyntaxError('a.pdf | pages 1 |', /missing stage after '\|'/i);
  assertSyntaxError('a.pdf | (all; hidden | )', /missing stage after '\|'/i);
  assertSyntaxError('a.pdf | (all; | hidden)', /missing stage/i);
  assertSyntaxError('|', /origin before '\|'/i);
});

test('unquoted regex alternation or grouping suggests quoting the whole pattern', () => {
  const alternation = 'a.pdf | rg a|b';
  const first = assertSyntaxError(alternation, /quote/i);
  assert.match(first.message, /alternation|pattern/i);
  assert.equal(alternation.slice(first.range.start, first.range.end), 'b');
  assert.match(first.message, /rg 'a\|b'/);

  const longer = 'a.pdf | rg foo|bar';
  const second = assertSyntaxError(longer, /quote/i);
  assert.equal(longer.slice(second.range.start, second.range.end), 'bar');

  const flags = 'a.pdf | rg -Fi foo|bar';
  const third = assertSyntaxError(flags, /quote/i);
  assert.equal(flags.slice(third.range.start, third.range.end), 'bar');

  const inGroup = 'a.pdf | (rg a|b; all)';
  const fourth = assertSyntaxError(inGroup, /quote/i);
  assert.equal(inGroup.slice(fourth.range.start, fourth.range.end), 'b');

  assertSyntaxError('a.pdf | rg (a|b)', /quote/i);
  assertSyntaxError('a.pdf | rg foo(bar)', /quote/i);
  assertSyntaxError('a.pdf | rg -Fi (a|b)', /quote/i);

  // Quoting the whole regex parses as one pattern.
  assert.equal(specOf("a.pdf | rg 'a|b'").pattern, 'a|b');
  assert.equal(specOf("a.pdf | rg 'a|b|c'").pattern, 'a|b|c');
  assert.equal(specOf("a.pdf | rg -Fi 'foo(bar)'").pattern, 'foo(bar)');
});

test('extra operands, quoted keywords and unknown stages are syntax errors', () => {
  const extra = assertSyntaxError('a.pdf | rg foo hidden', /extra operand/i);
  assert.equal('a.pdf | rg foo hidden'.slice(extra.range.start, extra.range.end), 'hidden');
  assert.match(extra.message, /quote/i);
  assert.equal('a.pdf | rg foo bar baz'.slice(syntaxError('a.pdf | rg foo bar baz').range.start, syntaxError('a.pdf | rg foo bar baz').range.end), 'bar');
  assertSyntaxError('a.pdf | rg foo -i', /extra operand/i);
  assertSyntaxError('a.pdf | rg -F foo hidden', /extra operand/i);
  assertSyntaxError('a.pdf | rg -- --raw hidden', /extra operand/i);
  assertSyntaxError('a.pdf | pages 1 2', /extra operand/i);
  assertSyntaxError('a.pdf | lines 1 2', /extra operand/i);
  assertSyntaxError('a.pdf | pages 1 2-3', /extra operand/i);
  assertSyntaxError('a.pdf | all hidden', /extra operand/i);
  assertSyntaxError('a.pdf | outline extra', /extra operand/i);
  assertSyntaxError('a.pdf | recalc recalc', /extra operand/i);
  assertSyntaxError('a.pdf | visible x', /extra operand/i);

  for (const source of [
    'a.pdf | foo',
    'a.pdf | page 1',
    'a.pdf | ALL',
    'a.pdf | range!',
    "a.pdf | 'all'",
    'a.pdf | "outline"',
    "a.pdf | 'foo'",
    'a.pdf | rgx foo',
  ]) {
    assertSyntaxError(source, /unknown step/i);
  }
  const quotedKeyword = syntaxError("a.pdf | 'all'");
  assert.match(quotedKeyword.message, /unquoted/i);
  assert.equal("a.pdf | 'all'".slice(quotedKeyword.range.start, quotedKeyword.range.end), "'all'");

  // A word after a completed group is unexpected; the group never consumes it as an operand.
  assertSyntaxError('a.pdf | (all; hidden) extra', /unexpected/i);
});

test('invalid, duplicate and conflicting rg flags are syntax errors', () => {
  for (const [source, bad] of [
    ['a.pdf | rg -x foo', '-x'],
    ['a.pdf | rg --bogus foo', '--bogus'],
    ['a.pdf | rg -fi foo', '-fi'],
    ['a.pdf | rg -A1 foo', '-A1'],
    ['a.pdf | rg -Bx foo', '-Bx'],
    ['a.pdf | rg --rawx foo', '--rawx'],
    ['a.pdf | rg --field=value foo', '--field=value'],
    ['a.pdf | rg -draft', '-draft'],
    ['a.pdf | rg -5', '-5'],
    ['a.pdf | rg -', '-'],
  ]) {
    const { error, word } = searchError(source, /unknown rg option/i);
    assert.equal(word, bad, source);
    assert.ok(error.message.includes('--'), 'unknown option message must mention --: ' + error.message);
    assert.match(error.message, /--/);
  }
  assert.match(syntaxError('a.pdf | rg -A1 foo').message, /space/i);

  for (const [source, duplicate] of [
    ['a.pdf | rg -F -F foo', '-F'],
    ['a.pdf | rg -i -i foo', '-i'],
    ['a.pdf | rg -Fi -i foo', '-i'],
    ['a.pdf | rg -Fi -F foo', '-F'],
    ['a.pdf | rg -F -Fi foo', '-Fi'],
    ['a.pdf | rg -iF -Fi foo', '-Fi'],
    ['a.pdf | rg --raw --raw foo', '--raw'],
    ['a.pdf | rg -A 1 -A 2 foo', '-A'],
    ['a.pdf | rg -B 1 -B 2 foo', '-B'],
    ['a.pdf | rg -C 1 -C 2 foo', '-C'],
    ['a.pdf | rg --field value --field formula foo', '--field'],
    ['a.pdf | rg --field value --field value foo', '--field'],
  ]) {
    const error = assertSyntaxError(source, /duplicate rg option/i);
    assert.equal(source.slice(error.range.start, error.range.end), duplicate, source);
  }

  for (const [source, conflict] of [
    ['a.pdf | rg -A 1 -C 2 foo', '-C'],
    ['a.pdf | rg -C 2 -A 1 foo', '-A'],
    ['a.pdf | rg -B 1 -C 2 foo', '-C'],
    ['a.pdf | rg -C 2 -B 1 foo', '-B'],
    ['a.pdf | rg -A 1 -B 1 -C 0 foo', '-C'],
  ]) {
    const error = assertSyntaxError(source, /cannot be combined/i);
    assert.equal(source.slice(error.range.start, error.range.end), conflict, source);
    assert.match(error.message, /-C/);
    assert.match(error.message, /-A|-B/);
  }
});

test('missing rg arguments and invalid counts/fields are syntax errors', () => {
  assertSyntaxError('a.pdf | rg', /requires a search pattern/i);
  assertSyntaxError('a.pdf | rg -F', /requires a search pattern/i);
  assertSyntaxError('a.pdf | rg --raw', /requires a search pattern/i);
  assertSyntaxError('a.pdf | rg --field value', /requires a search pattern/i);
  assertSyntaxError('a.pdf | rg --', /search pattern after '--'/i);
  assertSyntaxError('a.pdf | rg -- ', /search pattern after '--'/i);
  assertSyntaxError('a.pdf | rg -A', /requires a non-negative integer count/i);
  assertSyntaxError('a.pdf | rg -B', /requires a non-negative integer count/i);
  assertSyntaxError('a.pdf | rg -C', /requires a non-negative integer count/i);
  assertSyntaxError('a.pdf | rg -A -- foo', /requires a non-negative integer count/i);
  assertSyntaxError('a.pdf | rg --field', /requires one of value, formula, comment or link/i);
  assertSyntaxError('a.pdf | rg --field -- foo', /requires a field name/i);
  assertSyntaxError('a.pdf | rg foo --field', /extra operand/i);

  for (const bad of ['x', '-1', '+1', '1.5', '1e2', '0x10', "''", '9007199254740992', '99999999999999999999']) {
    const source = `a.pdf | rg -A ${bad} foo`;
    const error = assertSyntaxError(source, /count/i);
    assert.match(error.message, /non-negative/i);
    assert.equal(source.slice(error.range.start, error.range.end), bad, source);
  }
  for (const flag of ['-A', '-B', '-C']) {
    for (const bad of ['x', '-1', '1.5', '9007199254740992']) {
      assertSyntaxError(`a.pdf | rg ${flag} ${bad} foo`, /non-negative safe integer count/i);
    }
  }
  assertSyntaxError('a.pdf | rg -A 5 -A 6 foo', /duplicate/i);
  assertSyntaxError('a.pdf | rg --field bogus foo', /unknown --field value/i);
  assertSyntaxError('a.pdf | rg --field Value foo', /unknown --field value/i);
  const badField = syntaxError('a.pdf | rg --field bogus foo');
  assert.equal('a.pdf | rg --field bogus foo'.slice(badField.range.start, badField.range.end), 'bogus');
  assert.match(badField.message, /value, formula, comment or link/i);

  assertSyntaxError('a.pdf | pages', /pages requires a selection/i);
  assertSyntaxError('a.pdf | lines', /lines requires a selection/i);
  assertSyntaxError('a.pdf | pages |', /pages requires a selection/i);
  assertSyntaxError('a.pdf | lines | all', /lines requires a selection/i);
  assertSyntaxError('a.pdf | range', /range requires at least one worksheet area/i);
  assertSyntaxError('a.pdf | range | rg x', /range requires at least one worksheet area/i);
  assertSyntaxError('a.pdf | range (Sales; Cost)', /range requires at least one worksheet area/i);
});

test('invalid spans become QuerySyntaxError with the spans-word range', () => {
  for (const [source, span] of [
    ['a.pdf | pages 0', '0'],
    ['a.pdf | pages 1-0', '1-0'],
    ['a.pdf | pages 3-1', '3-1'],
    ['a.pdf | pages a', 'a'],
    ['a.pdf | pages 1,,2', '1,,2'],
    ['a.pdf | pages 1,', '1,'],
    ['a.pdf | pages 1.5', '1.5'],
    ['a.pdf | pages 1-2-3', '1-2-3'],
    ['a.pdf | pages -', '-'],
    ['a.pdf | pages 1 2', '2'],
    ['a.pdf | lines 0', '0'],
    ['a.pdf | lines 5-2', '5-2'],
    ['a.pdf | lines 99999999999999999999', '99999999999999999999'],
    ['a.pdf | lines -0', '-0'],
    ["a.pdf | pages ''", "''"],
    ['a.pdf | pages 1-2,3-x', '1-2,3-x'],
  ]) {
    const error = syntaxError(source);
    assert.equal(error.name, 'QuerySyntaxError', source);
    assert.match(error.message, /pages|lines/, source);
    assert.equal(source.slice(error.range.start, error.range.end), span, source);
  }
});

test('formatQuery is canonical across whitespace, quote style and flag order', () => {
  assert.equal(canonical('a.pdf\t b.pdf\n|  all'), 'a.pdf b.pdf | all');
  assert.equal(canonical('(  a.pdf  |  outline ;  b.pdf | all  )|rg x'), '(a.pdf | outline; b.pdf | all) | rg x');
  assert.equal(canonical('a.pdf|pages 1-2|(rg x;rg y)'), 'a.pdf | pages 1-2 | (rg x; rg y)');
  assert.equal(canonical('a.pdf | ( all ; hidden )'), 'a.pdf | (all; hidden)');
  assert.equal(canonical('a.pdf | rg  -i  -F  foo'), 'a.pdf | rg -Fi foo');
  assert.equal(canonical('a.pdf|rg foo'), 'a.pdf | rg foo');
  assert.equal(canonical("a.pdf | rg -F -- '-'"), "a.pdf | rg -F '-'");

  // Formatting is pure over the AST and works on hand-built nodes too.
  const manual = {
    kind: 'query',
    roots: [{
      kind: 'root',
      origin: {
        kind: 'paths',
        paths: [{
          text: 'a b.pdf', raw: "'a b.pdf'",
          fragments: [{ text: 'a b.pdf', quoted: true, raw: "'a b.pdf'", range: { start: 0, end: 9 } }],
          range: { start: 0, end: 9 },
        }],
        range: { start: 0, end: 9 },
      },
      steps: [{
        kind: 'search',
        spec: { pattern: 'x y', literal: true, ignoreCase: true, raw: false, before: 2, after: 0, field: 'formula' },
        range: { start: 0, end: 0 },
      }],
      range: { start: 0, end: 0 },
    }],
    range: { start: 0, end: 0 },
  };
  assert.equal(formatQuery(manual), "'a b.pdf' | rg -Fi -B 2 --field formula 'x y'");
});
