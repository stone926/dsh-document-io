import assert from 'node:assert/strict';
import test from 'node:test';
import { resolveConfig } from '../dist/config.js';
import { describeFind, formatFilter, parseFilter } from '../dist/view/find.js';
import { createSearch, searchScopeAlerts } from '../dist/view/search.js';
import { planView } from '../dist/view/plan.js';
import { project } from '../dist/view/project.js';
import { documentResources } from '../dist/view/resources.js';
import { planViewWindow } from '../dist/presentation/view-window.js';

const caps = resolveConfig();
const signal = new AbortController().signal;
const source = { displayPath: '/a.docx', mount: 'a.docx', version: 1, format: 'docx', locationKind: 'structural' };
const routePath = 'docio://a.docx/versions/1/reading.txt';

function reading(lines, extra = {}) {
  return {
    source, resourceUri: routePath, route: 'reading.txt', root: 'docio://a.docx/versions/1',
    totalLines: lines.length, lines, facts: { quality: 'not-verified' }, alerts: [], headingStarts: new Set(), ...extra,
  };
}

function documentLeaf(lines, extra = {}) {
  return {
    kind: 'document', index: 1, hasNext: false, path: routePath, totalLines: lines.length,
    reading: reading(lines, extra), slice: async () => { throw new Error('frozen reading does not slice'); },
  };
}

function fileLeaf(lines, previewLength = 400) {
  return {
    kind: 'file', index: 1, path: '/notes', totalLines: lines.length, previewLength,
    maxSearchBytes: 1 << 20,
    stream: (async function* () { for (let i = 0; i < lines.length; i++) yield { number: i + 1, text: lines[i] }; })(),
    finish: async () => {},
  };
}

function scan(frozen, find, max = caps.readLimit) {
  const filter = parseFilter({ find }, max);
  assert.ok(filter.operation.kind === 'literal' || filter.operation.kind === 'regex');
  return [...createSearch(frozen, filter.operation.pattern, filter)(1)].filter(Boolean);
}

function hits(frozen, find) {
  return scan(frozen, find).map(hit => [hit.number, hit.endNumber ?? hit.number, hit.kind]);
}

function plan(find, options = {}) {
  return planView({ find, ...options }, caps);
}

function outlinePlan(find, options = {}) {
  const view = plan(find, options);
  assert.ok(view.operation.kind === 'literal' || view.operation.kind === 'regex');
  return { ...view, outline: true };
}

async function rowsOf(leaf, view, from = 1) {
  const rows = [];
  for await (const row of project(leaf, view, from, 100, signal)) rows.push(row);
  return rows;
}

function summary(rows) {
  return rows.map(row => [row.number, row.role, row.forHit ?? null]);
}

test('find defaults, explicit flag values and format round trips', () => {
  assert.deepEqual(parseFilter({ find: 'risk' }, 9).operation,
    { kind: 'literal', pattern: 'risk', ignoreCase: true, raw: false });
  assert.deepEqual(parseFilter({ find: { text: '  risk  ' } }, 9).operation,
    { kind: 'literal', pattern: 'risk', ignoreCase: true, raw: false });
  assert.deepEqual(parseFilter({ find: { text: 'Risk', ignoreCase: false, raw: true } }, 9).operation,
    { kind: 'literal', pattern: 'Risk', ignoreCase: false, raw: true });

  const legacyRegex = parseFilter({ find: { regex: 'r.sk' } }, 9).operation;
  assert.equal(legacyRegex.kind, 'regex');
  assert.equal(legacyRegex.raw, true);
  assert.equal(legacyRegex.ignoreCase, false);
  const normalized = parseFilter({ find: { regex: 'r.sk', normalize: true } }, 9).operation;
  assert.equal(normalized.raw, false);
  assert.equal(normalized.ignoreCase, false);
  const flagged = parseFilter({ find: { regex: 'r.sk', normalize: true, ignoreCase: true } }, 9).operation;
  assert.equal(flagged.raw, false);
  assert.equal(flagged.ignoreCase, true);
  const overridden = parseFilter({ find: { regex: 'r.sk', normalize: true, raw: true, ignoreCase: true } }, 9).operation;
  assert.equal(overridden.raw, true);
  assert.equal(overridden.ignoreCase, true);

  assert.deepEqual(describeFind('x'), { mode: 'literal', pattern: 'x', field: undefined,
    normalize: false, ignoreCase: true, raw: false });
  assert.deepEqual(describeFind({ regex: 'x', normalize: true, field: 'value' }),
    { mode: 'regex', pattern: 'x', field: 'value', normalize: true, ignoreCase: false, raw: false });
  assert.deepEqual(describeFind({ regex: 'x', ignoreCase: true }),
    { mode: 'regex', pattern: 'x', field: undefined, normalize: false, ignoreCase: true, raw: true });

  const cases = [
    'x', { text: 'x' }, { text: 'x', ignoreCase: false }, { text: 'x', raw: true },
    { text: 'x', ignoreCase: false, raw: true }, { text: 'x', field: 'value', ignoreCase: false, raw: true },
    { regex: 'x' }, { regex: 'x', normalize: true }, { regex: 'x', ignoreCase: true },
    { regex: 'x', normalize: true, ignoreCase: true }, { regex: 'x', field: 'formula', normalize: true, ignoreCase: true },
    { regex: 'x', raw: true, ignoreCase: true, field: 'link' },
  ];
  for (const find of cases) {
    const formatted = formatFilter(parseFilter({ find }, 9));
    assert.deepEqual(describeFind(formatted.find), describeFind(find), JSON.stringify(find));
  }
  assert.deepEqual(formatFilter(parseFilter({ find: 'x' }, 9)), { find: 'x' });
  assert.deepEqual(formatFilter(parseFilter({ find: 'x', context: 2 }, 9)), { find: 'x', context: 2 });
  assert.deepEqual(formatFilter(parseFilter({ find: { regex: 'x', normalize: true } }, 9)), { find: { regex: 'x', normalize: true } });
  assert.deepEqual(formatFilter(parseFilter({ find: { regex: 'x', normalize: true, ignoreCase: true } }, 9)),
    { find: { regex: 'x', normalize: true, ignoreCase: true } });
  assert.deepEqual(formatFilter(parseFilter({ find: { regex: 'x' } }, 9)), { find: { regex: 'x' } });
  assert.deepEqual(formatFilter(parseFilter({ find: { regex: 'x', ignoreCase: true } }, 9)), { find: { regex: 'x', ignoreCase: true } });
  assert.deepEqual(formatFilter(parseFilter({ find: { text: 'x', ignoreCase: false } }, 9)), { find: { text: 'x', ignoreCase: false } });
  assert.deepEqual(formatFilter(parseFilter({ find: { text: 'x', field: 'value' } }, 9)), { find: { text: 'x', field: 'value' } });

  for (const find of [
    { text: 'x', ignoreCase: 'yes' }, { text: 'x', raw: 1 }, { regex: 'x', ignoreCase: 1 },
    { regex: 'x', raw: 'yes' }, { regex: 'x', normalize: 1 }, { text: 'x', normalize: true },
    { text: 'x', flags: 'i' }, { regex: '(?=a)' }, { regex: '(?=a)', normalize: true },
  ]) {
    assert.throws(() => plan({ find }), { code: 'INVALID_ARGS' }, JSON.stringify(find));
  }
  assert.throws(() => plan({ view: 'outline', find: 'x' }), { code: 'INVALID_ARGS' });
  assert.throws(() => plan({ context: 1 }), { code: 'INVALID_ARGS' });
  assert.throws(() => plan({ find: 'x', context: caps.readLimit + 1 }), { code: 'INVALID_ARGS' });
  assert.equal(parseFilter({ view: 'outline' }, 9).operation.kind, 'outline');
  assert.equal(parseFilter({}, 9).operation.kind, 'text');
});

test('literal flags: case-sensitive enhanced, -i, -F and raw NFKC behavior', () => {
  const frozen = reading(['Alpha', 'alpha', 'Ａlpha', 'alpha beta', 'ALPHA']);

  // Default literal is the legacy enhanced, case-insensitive literal (-Fi).
  assert.deepEqual(hits(frozen, 'alpha').map(([number]) => number), [1, 2, 3, 4, 5]);
  assert.deepEqual(hits(frozen, { text: 'alpha', ignoreCase: true, raw: false }).map(([number]) => number), [1, 2, 3, 4, 5]);

  // -F: NFKC is still applied, but comparison is case-sensitive for pattern and subject.
  assert.deepEqual(hits(frozen, { text: 'alpha', ignoreCase: false }).map(([number]) => number), [2, 4]);
  assert.deepEqual(hits(frozen, { text: 'Ａlpha', ignoreCase: false }).map(([number]) => number), [1, 3]);

  // --raw disables NFKC but keeps the default literal case-insensitive behavior.
  assert.deepEqual(hits(frozen, { text: 'alpha', raw: true }).map(([number]) => number), [1, 2, 4, 5]);
  assert.deepEqual(hits(frozen, { text: 'alpha', ignoreCase: false, raw: true }).map(([number]) => number), [2, 4]);
  assert.deepEqual(hits(frozen, { text: 'Ａlpha', ignoreCase: false, raw: true }).map(([number]) => number), [3]);
});

test('enhanced literal joins soft hyphens and layout breaks; --raw disables all joins', () => {
  const soft = reading(['Machine learn\u00ad', 'ing', 'be\u00adta', 'alpha  ', ' beta', 'alpha beta'],
    { searchContext: { softHyphens: { 1: [13], 3: [2] } } });

  const [joined] = scan(soft, 'machine learning');
  assert.deepEqual([joined.number, joined.endNumber, joined.kind], [1, 2, 'dehyphenated']);
  assert.deepEqual(hits(soft, { text: 'machine learning', raw: true }), []);
  assert.deepEqual(hits(soft, 'alpha beta').map(([number, end]) => [number, end]), [[4, 5], [6, 6]]);
  assert.deepEqual(hits(soft, { text: 'alpha beta', raw: true }).map(([number, end]) => [number, end]), [[6, 6]]);

  // Layout-invisible stripping is an enhancement and disappears with --raw.
  assert.deepEqual(hits(soft, 'beta').map(([number, , kind]) => [number, kind]),
    [[3, 'layout-controls'], [5, 'exact'], [6, 'exact']]);
  assert.deepEqual(hits(soft, { text: 'beta', raw: true }).map(([number]) => number), [5, 6]);

  const lines = reading(['alpha', 'beta']);
  assert.deepEqual(hits(lines, { regex: 'alpha\\nbeta' }), [[1, 2, 'exact']]);
  assert.deepEqual(hits(lines, { text: 'alpha\\nbeta', raw: true }), []);
  assert.deepEqual(hits(reading(['alpha  ', ' beta']), { regex: 'alpha beta', normalize: true }), [[1, 2, 'exact']]);
  assert.deepEqual(hits(reading(['alpha  ', ' beta']), { regex: 'alpha beta' }), []);
});

test('regex flags: compiled case sensitivity, enhanced NFKC and raw exact matching', () => {
  const frozen = reading(['Ａlpha', 'Alpha', 'alpha', 'ALPHA', 'a.*b', 'axb']);

  // Default/raw regex does not normalize the subject or the source pattern.
  assert.deepEqual(hits(frozen, { regex: 'Alpha' }).map(([number]) => number), [2]);
  assert.deepEqual(hits(frozen, { regex: 'Alpha', normalize: true }).map(([number]) => number), [1, 2]);
  assert.deepEqual(hits(frozen, { regex: 'alpha', normalize: true, ignoreCase: true }).map(([number]) => number), [1, 2, 3, 4]);
  assert.deepEqual(hits(frozen, { regex: 'alpha', ignoreCase: true }).map(([number]) => number), [2, 3, 4]);
  assert.deepEqual(hits(frozen, { regex: 'alpha', ignoreCase: true, raw: false }).map(([number]) => number), [1, 2, 3, 4]);
  assert.deepEqual(hits(frozen, { regex: '^alpha$', normalize: true }).map(([number]) => number), [3]);

  // A regex metacharacter is never compatibility-folded into a literal.
  const metachar = reading(['a.*b', 'axb']);
  assert.deepEqual(hits(metachar, { regex: 'a.*b' }).map(([number]) => number), [1, 2]);
  assert.deepEqual(hits(metachar, 'a.*b').map(([number]) => number), [1]);
  // Case-insensitivity is an RE2 compile flag, not a rewrite of the source pattern.
  assert.deepEqual(hits(reading(['abc']), { regex: '[A-Z]', normalize: true, ignoreCase: true }).map(([number]) => number), [1]);
  assert.deepEqual(hits(reading(['abc']), { regex: '[A-Z]', normalize: true }), []);
  // The pattern itself is compiled verbatim; full-width syntax characters do not become operators.
  assert.deepEqual(hits(reading(['a.b']), { regex: 'a．b', normalize: true }), []);
});

test('multi-line literal hits keep source spans and context across window replays', async () => {
  const lines = ['before', 'mid alpha', 'beta end', 'after', 'ignored'];
  const view = plan({ text: 'alpha beta' }, { context: 1, lines: '1-5' });
  assert.equal(view.operation.raw, false);
  const rows = await rowsOf(documentLeaf(lines), view);
  assert.deepEqual(rows.map(row => [row.number, row.role, row.matchStart ?? null, row.matchEnd ?? null, row.forHit ?? null]),
    [[1, 'context', null, null, 2], [2, 'hit', 2, 3, null], [3, 'hit', 2, 3, null], [4, 'context', null, null, 2]]);
  assert.deepEqual(rows.map(row => row.text), lines.slice(0, 4));

  for (const from of [1, 2, 3, 4]) {
    const replay = await rowsOf(documentLeaf(lines), view, from);
    assert.deepEqual(replay.map(row => [row.number, row.role, row.forHit ?? null]),
      rows.filter(row => row.number >= from).map(row => [row.number, row.role, row.forHit ?? null]), 'resume from ' + from);
  }

  // Raw regex may still consume an explicit LF; raw literal may not join at all.
  const rawRegex = plan({ regex: 'alpha\\nbeta' }, { context: 1, lines: '1-5' });
  const rawRows = await rowsOf(documentLeaf(lines), rawRegex);
  assert.deepEqual(rawRows.map(row => [row.number, row.role, row.matchStart ?? null, row.matchEnd ?? null]),
    [[1, 'context', null, null], [2, 'hit', 2, 3], [3, 'hit', 2, 3], [4, 'context', null, null]]);
  assert.deepEqual(await rowsOf(documentLeaf(lines), plan({ text: 'alpha\\nbeta', raw: true }, { lines: '1-5' })), []);
});

test('outline search matches full entries, preserves anchors and expands over adjacent selected entries', async () => {
  const lines = ['# Alpha', 'a', '## Beta', 'b', '### Gamma', 'c', '## Delta', 'd', '## Epsilon'];
  const headings = { headingStarts: new Set([1, 3, 5, 7, 9]) };
  const leaf = () => documentLeaf(lines, headings);

  // Context counts adjacent selected outline entries, never body lines.
  const gamma = outlinePlan({ text: 'gamma', ignoreCase: true }, { context: 1, lines: '1-7' });
  const rows = await rowsOf(leaf(), gamma);
  assert.deepEqual(summary(rows), [[3, 'context', 5], [5, 'hit', null], [7, 'context', 5]]);
  assert.deepEqual(rows.map(row => row.text), ['## Beta', '### Gamma', '## Delta']);
  assert.ok(rows.every(row => row.matchStart === undefined && row.matchEnd === undefined && !('cell' in row)));

  // A one-line interval selects entry anchors 3 and 5 only; context still spans both entries.
  const beta = outlinePlan({ text: 'Beta', ignoreCase: false }, { context: 1, lines: '3-5' });
  assert.deepEqual(summary(await rowsOf(leaf(), beta)), [[3, 'hit', null], [5, 'context', 3]]);

  // The unselected gap between 1-3 and 7-9 breaks context expansion.
  const delta = outlinePlan({ text: 'Delta' }, { context: 1, lines: '1-3,7-9' });
  assert.deepEqual(summary(await rowsOf(leaf(), delta)), [[7, 'hit', null], [9, 'context', 7]]);
  const alpha = outlinePlan({ text: 'Alpha' }, { context: 1, lines: '1-3,7-9' });
  assert.deepEqual(summary(await rowsOf(leaf(), alpha)), [[1, 'hit', null], [3, 'context', 1]]);

  // Matching is per entry: adjacent headings are never concatenated.
  assert.deepEqual(await rowsOf(leaf(), outlinePlan({ text: 'AlphaBeta', ignoreCase: true })), []);
  assert.deepEqual(summary(await rowsOf(leaf(), outlinePlan({ text: 'alpha', ignoreCase: false }))), []);
  assert.deepEqual(summary(await rowsOf(leaf(), outlinePlan({ text: 'alpha', ignoreCase: true }))),
    [[1, 'hit', null]]);

  // Window replay from any emitted anchor reproduces the same suffix.
  for (const from of [3, 5, 7]) {
    assert.deepEqual(summary(await rowsOf(leaf(), gamma, from)),
      summary(rows).filter(([number]) => number >= from), 'outline resume from ' + from);
  }
});

test('outline search matches untruncated entry text and honors literal/regex flags', async () => {
  const long = '## ' + 'x'.repeat(170) + ' Needle';
  const lines = ['# start', 'a', long, 'b', '## Ａlpha'];
  const leaf = () => documentLeaf(lines, { headingStarts: new Set([1, 3, 5]) });

  const needle = outlinePlan({ text: 'needle', ignoreCase: true }, { lines: '3-3' });
  const [hit] = await rowsOf(leaf(), needle);
  assert.equal(hit.number, 3);
  assert.equal(hit.role, 'hit');
  assert.equal(hit.text, long);
  assert.ok(hit.text.length > 160);
  assert.equal(hit.text.includes('line truncated'), false);

  // The plain outline projection still truncates display text; only search uses the full entry.
  const outlineOnly = await rowsOf(leaf(), planView({ view: 'outline', lines: '3-3' }, caps));
  assert.equal(outlineOnly[0].role, 'outline');
  assert.match(outlineOnly[0].text, /\(line truncated/u);
  assert.equal(outlineOnly[0].text.includes('Needle'), false);

  // Enhanced search folds NFKC; --raw searches the actual entry text.
  assert.deepEqual(summary(await rowsOf(leaf(), outlinePlan({ text: 'alpha' }))), [[5, 'hit', null]]);
  assert.deepEqual(await rowsOf(leaf(), outlinePlan({ text: 'alpha', raw: true })), []);
  assert.deepEqual(summary(await rowsOf(leaf(), outlinePlan({ text: 'alpha', ignoreCase: false }))), []);
  assert.deepEqual(summary(await rowsOf(leaf(), outlinePlan({ text: 'Ａlpha', ignoreCase: false, raw: true }))), [[5, 'hit', null]]);
  assert.deepEqual(summary(await rowsOf(leaf(), outlinePlan({ regex: 'Alpha', normalize: true }))), [[5, 'hit', null]]);
  assert.deepEqual(await rowsOf(leaf(), outlinePlan({ regex: 'Alpha' })), []);
  assert.deepEqual(summary(await rowsOf(leaf(), outlinePlan({ regex: 'alpha', ignoreCase: true }))), []);
  assert.deepEqual(summary(await rowsOf(leaf(), outlinePlan({ regex: 'alpha', ignoreCase: true, raw: false }))), [[5, 'hit', null]]);
});

test('outline search preserves unit and label on projected rows', async () => {
  const lines = ['# Alpha', 'a', '## Beta', 'b', '# Gamma', 'c', '## Delta', 'd'];
  const frozen = reading(lines, {
    headingStarts: new Set([1, 3, 5, 7]),
    units: { kind: 'section', total: 2, exact: true, spans: [
      { unit: 1, label: 'Intro', startLine: 1, endLine: 4 },
      { unit: 2, label: 'Body', startLine: 5, endLine: 8 },
    ] },
  });
  const leaf = { kind: 'document', index: 1, hasNext: false, path: routePath, totalLines: lines.length,
    reading: frozen, slice: async () => { throw new Error('frozen'); } };
  const view = outlinePlan({ text: 'gamma', ignoreCase: true }, { context: 1 });
  const rows = await rowsOf(leaf, view);
  assert.deepEqual(summary(rows), [[3, 'context', 5], [5, 'hit', null], [7, 'context', 5]]);
  assert.deepEqual(rows.map(row => row.unit), [
    { kind: 'section', index: 1, label: 'Intro' },
    { kind: 'section', index: 2, label: 'Body' },
    { kind: 'section', index: 2, label: 'Body' },
  ]);
  assert.equal(rows[1].text, '[section 2 "Body"] # Gamma');
});

test('outline search on plain-text files streams headings with adjacent-entry context', async () => {
  const lines = ['# Alpha', 'body', '## Beta', 'more', '## Gamma', 'tail', '## Omega'];
  const view = outlinePlan({ text: 'beta', ignoreCase: true }, { context: 1 });
  const full = summary(await rowsOf(fileLeaf(lines), view));
  assert.deepEqual(full, [[1, 'context', 3], [3, 'hit', null], [5, 'context', 3]]);

  for (const from of [1, 3, 5]) {
    assert.deepEqual(summary(await rowsOf(fileLeaf(lines), view, from)),
      full.filter(([number]) => number >= from), 'file outline resume from ' + from);
  }
  const selected = outlinePlan({ text: 'Beta' }, { context: 1, lines: '3-5' });
  assert.deepEqual(summary(await rowsOf(fileLeaf(lines), selected)), [[3, 'hit', null], [5, 'context', 3]]);

  // Literal NFKC and explicit LF behavior on the plain-text streaming path.
  assert.deepEqual(hits(reading(['Ａlpha', 'alpha']), 'alpha').map(([number]) => number), [1, 2]);
  assert.deepEqual((await rowsOf(fileLeaf(['Ａlpha', 'alpha']), plan({ text: 'alpha' }))).map(row => row.number), [1, 2]);
  assert.deepEqual((await rowsOf(fileLeaf(['Ａlpha', 'alpha']), plan({ text: 'alpha', raw: true }))).map(row => row.number), [2]);
  assert.deepEqual((await rowsOf(fileLeaf(['aa', 'bb']), plan({ regex: 'aa\\nbb' }))).map(row => [row.number, row.role, row.matchStart, row.matchEnd]),
    [[1, 'hit', 1, 2], [2, 'hit', 1, 2]]);
  assert.deepEqual(await rowsOf(fileLeaf(['aa', 'bb']), plan({ text: 'aa\\nbb', raw: true })), []);
});

test('plain-text literal search joins soft hyphens and layout breaks unless --raw', async () => {
  const lines = ['Machine learn\u00ad', 'ing', 'tail'];
  const view = plan({ text: 'machine learning' }, { context: 1 });
  const joined = await rowsOf(fileLeaf(lines), view);
  assert.deepEqual(joined.map(row => [row.number, row.role, row.matchStart ?? null, row.matchEnd ?? null, row.forHit ?? null]),
    [[1, 'hit', 1, 2, null], [2, 'hit', 1, 2, null], [3, 'context', null, null, 1]]);
  assert.deepEqual(joined.map(row => row.text), ['Machine learn\u00ad', 'ing', 'tail']);

  // Case-sensitive enhanced literal joins too; --raw never joins.
  assert.deepEqual(summary(await rowsOf(fileLeaf(lines), plan({ text: 'Machine learning', ignoreCase: false }, { context: 1 }))),
    [[1, 'hit', null], [2, 'hit', null], [3, 'context', 1]]);
  assert.deepEqual(await rowsOf(fileLeaf(lines), plan({ text: 'machine learning', ignoreCase: false })), []);
  assert.deepEqual(await rowsOf(fileLeaf(lines), plan({ text: 'machine learning', raw: true }, { context: 1 })), []);
  assert.deepEqual(await rowsOf(fileLeaf(lines), plan({ text: 'machine learning', ignoreCase: true, raw: true }, { context: 1 })), []);

  // Resuming inside a joined hit replays its remaining hit row and context.
  for (const from of [1, 2, 3]) {
    const replay = await rowsOf(fileLeaf(lines), view, from);
    assert.deepEqual(summary(replay), summary(joined).filter(([number]) => number >= from), 'file literal resume from ' + from);
  }

  // Latin spacing, CJK concatenation, blank-line boundaries, selection bounds and single-line hits.
  assert.deepEqual(summary(await rowsOf(fileLeaf(['alpha  ', ' beta', 'tail']), plan({ text: 'alpha beta' }, { context: 1 }))),
    [[1, 'hit', null], [2, 'hit', null], [3, 'context', 1]]);
  assert.deepEqual(summary(await rowsOf(fileLeaf(['前文 研究', '计划 后文', '结束']), plan({ text: '研究计划' }, { context: 1 }))),
    [[1, 'hit', null], [2, 'hit', null], [3, 'context', 1]]);
  assert.deepEqual(await rowsOf(fileLeaf(['alpha', '', 'beta']), plan({ text: 'alpha beta' })), []);
  assert.deepEqual(summary(await rowsOf(fileLeaf(['alpha beta', 'tail']), plan({ text: 'alpha beta' }))), [[1, 'hit', null]]);
  assert.deepEqual(summary(await rowsOf(fileLeaf(['alpha beta', 'tail']), plan({ text: 'alpha beta', raw: true }))), [[1, 'hit', null]]);
  assert.deepEqual(summary(await rowsOf(fileLeaf(['zero', 'alpha ', 'beta', 'tail']), plan({ text: 'alpha beta' }, { context: 1, lines: '2-4' }))),
    [[2, 'hit', null], [3, 'hit', null], [4, 'context', 2]]);
  assert.deepEqual(await rowsOf(fileLeaf(['alpha ', 'beta']), plan({ text: 'alpha beta' }, { lines: '1-1' })), []);
});

test('worksheet literal search still visits every field under raw mode and reports multi-cell matches', () => {
  const workbook = reading(['A1="Ａlpha" B1="alpha" C1="alpha"', 'A2="beta"'], {
    source: { ...source, format: 'xlsx', locationKind: 'worksheet' },
  });
  const defaultHit = scan(workbook, 'alpha');
  assert.equal(defaultHit.length, 1);
  assert.deepEqual(defaultHit[0].matches.map(({ cell, field }) => [cell, field]),
    [['A1', 'value'], ['B1', 'value'], ['C1', 'value']]);
  const rawHit = scan(workbook, { text: 'alpha', raw: true });
  assert.equal(rawHit.length, 1);
  assert.deepEqual(rawHit[0].matches.map(({ cell, field }) => [cell, field]), [['B1', 'value'], ['C1', 'value']]);
  assert.deepEqual(scan(workbook, { text: 'alpha', ignoreCase: false }).map(hit => hit.matches?.length ?? 1), [2]);
});

test('outline search windows replay the same hit and context across one-line resumes', async () => {
  const lines = ['# Alpha', 'a', '## Beta', 'b', '### Gamma', 'c', '## Delta', 'd', '## Epsilon'];
  const access = {
    source,
    async freeze() { return reading(lines, { headingStarts: new Set([1, 3, 5, 7, 9]) }); },
  };
  const view = outlinePlan({ text: 'gamma', ignoreCase: true }, { context: 1, lines: '1-7' });
  const resources = documentResources(access, view, undefined, caps);
  const full = await planViewWindow(resources, view, { caps, signal, limit: 100 });
  assert.deepEqual(summary(full.lines), [[3, 'context', 5], [5, 'hit', null], [7, 'context', 5]]);

  let resume;
  let windows = 0;
  const replay = [];
  do {
    const value = await planViewWindow(resources, view, { caps, signal, limit: 1, ...(resume && { resume }) });
    replay.push(...summary(value.lines));
    resume = value.window.next?.resume;
    windows += 1;
  } while (resume && windows < 20);
  assert.equal(windows, 3);
  assert.deepEqual(replay, summary(full.lines));
});

test('outline search only matches source wording, not synthetic markers or image guidance', async () => {
  const lines = ['[page 1]', '[visual-only page]', '[page 2]', '# Real heading title'];
  const units = { kind: 'page', total: 2, exact: true, spans: [
    { unit: 1, startLine: 1, endLine: 2 }, { unit: 2, startLine: 3, endLine: 4 },
  ] };
  const leaf = () => documentLeaf(lines, { units });
  for (const pattern of ['read_image', 'visual-only', '^\\[page', '^\\[visual']) {
    const view = outlinePlan({ regex: pattern }, {});
    assert.deepEqual(await rowsOf(leaf(), view), [], pattern);
  }
  const synthetic = outlinePlan({ text: 'read_image', ignoreCase: true }, {});
  assert.deepEqual(await rowsOf(leaf(), synthetic), []);
  const real = outlinePlan({ text: 'real heading', ignoreCase: true }, {});
  const rows = await rowsOf(leaf(), real);
  assert.deepEqual(rows.map(row => [row.number, row.role]), [[3, 'hit']]);
});

test('worksheet scope alerts follow literal case and raw normalization flags', () => {
  const workbook = reading([], {
    source: { ...source, format: 'xlsx', locationKind: 'worksheet' },
    searchContext: { unreadSheets: ['Ａlpha'], scannedSheets: ['Data'], totalSheets: 2 },
  });
  const codes = (pattern, options) => searchScopeAlerts(workbook, pattern, options).map(alert => alert.code);
  assert.deepEqual(codes('alpha'), ['SEARCH_UNREAD_SHEET_MATCH']);
  assert.equal(searchScopeAlerts(workbook, 'alpha')[0].message,
    'Unsearched sheet. Add the stage range "Ａlpha" to the query.');
  assert.deepEqual(codes('alpha', { ignoreCase: false }), ['SEARCH_SCANNED_SHEETS']);
  assert.deepEqual(codes('alpha', { ignoreCase: true, raw: true }), ['SEARCH_SCANNED_SHEETS']);
  assert.deepEqual(codes('Ａlpha', { ignoreCase: false, raw: true }), ['SEARCH_UNREAD_SHEET_MATCH']);
});
