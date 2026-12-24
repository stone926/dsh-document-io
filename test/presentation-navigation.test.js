import { parseFilter } from '../dist/view/find.js';
import { createSearch } from '../dist/view/search.js';
import { createOutline } from '../dist/view/outline.js';
import { withRecoveryMode } from '../dist/recovery-policy.js';
import assert from 'node:assert/strict';
import test from 'node:test';
import { presentationMeta } from '../dist/presentation/meta.js';
import { renderNavigation } from '../dist/presentation/navigation.js';
import { planOutline } from '../dist/presentation/outline.js';
import { planSearch } from '../dist/presentation/search.js';
import { codePointLength } from '../dist/presentation/escape.js';
import { resourceUri } from '../dist/resource-uri.js';

const settings = { offset: 1, targetBytes: 16384, maxBytes: 51200 };

function leaf(lines, { format = 'docx', ...rest } = {}) {
  const mount = 'fixture.' + format;
  const root = `docio://${mount}/versions/1/`;
  return {
    resourceUri: root + 'reading.txt', root, route: 'reading.txt',
    source: { format, displayPath: mount, mount, locationKind: 'structural', version: 1, versionRoot: root },
    facts: { quality: 'not-verified' }, totalLines: lines.length, lines,
    headingStarts: new Set(), alerts: [], diagnosticsRoute: 'diagnostics.txt', ...rest,
  };
}

const search = (reading, pattern, overrides = {}) => planSearch(reading, { ...settings, pattern, ...overrides });
const numbers = value => value.lines.map(({ number }) => number);
const nextRead = value => JSON.parse(renderNavigation(value).match(/Next: (\{.*\})\)$/u)[1]);

test('narrow record windows keep one cell label, its continuation context and search boundaries', async () => {
  const { projectTable } = await import('../dist/grid.js');
  const { readingContext } = await import('../dist/resource-window.js');
  const start = '一'.repeat(25), end = '二'.repeat(31);
  const grid = projectTable({ rowCount: 2, colCount: 2, cellHeaderPolicy: 'explicit',
    cells: [{ row: 1, col: 1, text: start + end, highlights: [{ start: 25, end: 28, rgb: '#FFFF00' }] },
      { row: 1, col: 2, text: 'END' }, { row: 2, col: 1, text: 'Done' }] },
    { maxLineChars: 64, maxCellCharacters: 64, cellPath: () => 'meta/slides/3/tables/1/record.json' });
  assert.equal(grid.cuts, 0);
  const { lines, tableWindow } = grid;
  assert.ok(lines.every(s => s.length <= 64));
  assert.match(lines[0], /^\[cell r1c1\] /u);
  assert.match(lines[1], /^\[continued\] /u);
  assert.deepEqual(readingContext({ lines, tableWindow, tableFormat: grid.format }, 2).lines, [{ number: 1, text: lines[0] }]);
  for (const format of ['pptx', 'docx']) {
    const subject = leaf(lines, { format, searchContext: { blocks: grid.index.blocks } });
    assert.deepEqual(numbers(await search(subject, start + end)), [1]);
    assert.deepEqual(numbers(await search(subject, '二END')), []);
    assert.deepEqual(numbers(await search(subject, 'cell')), []);
  }
});

test('search matches literal text using NFKC and full Unicode case folding', async () => {
  const reading = leaf(['Ｓtraße', 'ẞTRASSE', 'ｶﾀｶﾅ', 'ΟΣ', 'ος', 'i I İ', 'ı', 'Ꭰ ꭰ', 'a.*b', 'axb']);
  assert.deepEqual(numbers(await search(reading, 'strasse')), [1, 2]);
  assert.deepEqual(numbers(await search(reading, 'カタカナ')), [3]);
  assert.deepEqual(numbers(await search(reading, 'οσ')), [4, 5]);
  assert.deepEqual(numbers(await search(reading, 'i')), [6]);
  assert.deepEqual(numbers(await search(reading, 'ı')), [7]);
  assert.deepEqual(numbers(await search(reading, 'ꭰ')), [8]);
  assert.deepEqual((await search(reading, 'a.*b')).lines, [{ number: 9, text: 'a.*b', role: 'hit' }]);
});

test('a phrase can cross multiple line breaks within a block but not across distinct blocks', async () => {
  const reading = leaf(['Before研究 ', ' 生题 After', 'alpha  ', ' Beta', '本𠀀', '究末', 'unrelated', 'alpha beta',
    'two', 'line', 'breaks', 'alpha', '', 'beta', 'alpha beta alpha beta']);
  assert.deepEqual(numbers(await search(reading, '研究生题')), [1]);
  assert.deepEqual(numbers(await search(reading, '𠀀究')), [5]);
  assert.deepEqual(numbers(await search(reading, 'ALPHA BETA')), [3, 8, 15]);
  assert.deepEqual(numbers(await search(reading, 'beta')), [4, 8, 14, 15]);
  const three = await search(reading, 'two line breaks');
  assert.deepEqual(numbers(three), [9]);
  assert.match(three.lines[0].text, /two line breaks \(lines 9-11\)/u);
  assert.deepEqual(numbers(await search(reading, 'alpha beta', { offset: 4 })), [8, 15]);

  const blocked = leaf(['# 一、填空题', '1. 数据结构', 'wrapped line one', 'wrapped line two', 'wrapped line three'], {
    headingStarts: new Set([1]),
    searchContext: {
      blocks: [
        { startLine: 1, endLine: 1, heading: true },
        { startLine: 2, endLine: 2 },
        { startLine: 3, endLine: 5 },
      ],
    },
  });
  assert.deepEqual(numbers(await search(blocked, '填空题 1. 数据')), []);
  const wrapped = await search(blocked, 'one wrapped line two wrapped line three');
  assert.deepEqual(numbers(wrapped), [3]);
  assert.match(wrapped.lines[0].text, /\(lines 3-5\)/u);
});

test('NFKC composes Hangul and voiced kana across a CJK line boundary', async () => {
  const reading = leaf(['한ᄀ', 'ᅡ지', 'いか', '\u3099です', 'ᄀ', 'ᅡᆨ']);
  assert.deepEqual(numbers(await search(reading, '한가지')), [1]);
  assert.deepEqual(numbers(await search(reading, '가')), [1]);
  assert.deepEqual(numbers(await search(reading, 'いがです')), [3]);
  assert.deepEqual(numbers(await search(reading, '각')), [5]);
  assert.deepEqual(numbers(await search(reading, 'です')), [4]);
});

test('paging resumes after the last displayed match and skips no later matches', async () => {
  const reading = leaf(['intro', 'hit 1', 'intro', 'intro', 'hit 2', 'intro', 'intro', 'hit 3', 'tail']);
  const one = await search(reading, 'hit', { explicitLimit: 1 });
  assert.deepEqual(numbers(one), [2]);
  assert.deepEqual(one.scanned, { from: 1, to: 2 });
  assert.equal(one.window.stop, 'limit');
  assert.deepEqual(one.window.next, nextRead(one));
  assert.deepEqual(nextRead(one), { file_path: reading.resourceUri, find: 'hit', lines: '3-', limit: 1 });
  const remaining = await search(reading, 'hit', { offset: Number.parseInt(one.window.next.lines, 10), explicitLimit: 2 });
  assert.deepEqual(numbers(remaining), [5, 8]);
  assert.deepEqual(remaining.scanned, { from: 3, to: 9 });
  assert.equal(remaining.window.next, null);
  assert.ok(renderNavigation(remaining).includes('(Searched lines 3-9)'));
  const route = 'pages/4/reading.txt';
  const selectedUri = reading.root + route;
  const selected = await search({ ...reading, route, resourceUri: selectedUri }, 'hit', { explicitLimit: 1 });
  assert.deepEqual(nextRead(selected), { file_path: selectedUri, find: 'hit', lines: '3-', limit: 1 });
  assert.equal(presentationMeta(remaining).docio.nextOffset, null);
  assert.deepEqual(presentationMeta(remaining).lines, remaining.lines.map(({ number, text }) => ({ number, text })));
});

test('large search lines have a short source excerpt around the normalized match and obey both budgets', async () => {
  const line = '好'.repeat(200) + 'Ｓtraße' + '新'.repeat(200);
  const reading = leaf([line, line, line]);
  const full = await search(reading, 'strasse', { targetBytes: 5000 });
  assert.equal(full.lines[0].text, line, 'lines within readMaxLineLength are returned in full without truncation');
  const first = await search(reading, 'strasse', { targetBytes: 500, maxLineLength: 160 });
  assert.deepEqual(numbers(first), [1]);
  assert.equal(first.window.next.lines, '2-');
  const excerpt = /^…(好*Ｓtraße新*)… \(excerpt: chars (\d+)-(\d+) of 406\)$/u.exec(first.lines[0].text);
  assert.ok(excerpt, first.lines[0].text);
  assert.equal(codePointLength(excerpt[1]), 160);
  assert.deepEqual([Number(excerpt[2]), Number(excerpt[3])], [124, 283]);
  assert.equal(Array.from(line).slice(123, 283).join(''), excerpt[1]);
  assert.equal(reading.lines[0], line);
  const capped = await search(reading, 'strasse', { explicitLimit: 3, maxBytes: 480, maxLineLength: 160 });
  assert.deepEqual(numbers(capped), [1]);
  assert.equal(capped.window.next.lines, '2-');
  assert.ok(Buffer.byteLength(renderNavigation(capped)) <= 480);
  const short = /^…(好*Ｓtraße新*)… \(excerpt: chars (\d+)-(\d+) of 406\)$/u.exec(capped.lines[0].text);
  assert.ok(short, capped.lines[0].text);
  assert.equal(Array.from(line).slice(Number(short[2]) - 1, Number(short[3])).join(''), short[1]);
});

test('an excerpt marks each cut end and cannot be mistaken for a source ellipsis', async () => {
  const filler = (character, count) => character.repeat(count);
  const reading = leaf([
    `NEEDLE ${filler('a', 400)}`, `${filler('b', 300)} NEEDLE ${filler('c', 300)}`, `${filler('d', 400)} NEEDLE`,
    'NEEDLE and then the author wrote… and nothing was cut here', `NEEDLE ${filler('e', 151)}…`,
    `${filler('p', 300)}${filler('x', 200)}${filler('q', 300)}`,
  ]);
  const found = await search(reading, 'needle', { maxLineLength: 160 });
  assert.deepEqual(found.lines.map(({ text }) => text), [
    `NEEDLE ${filler('a', 153)}… (excerpt: chars 1-160 of 407)`,
    `…${filler('b', 76)} NEEDLE ${filler('c', 76)}… (excerpt: chars 225-384 of 608)`,
    `…${filler('d', 153)} NEEDLE (excerpt: chars 248-407 of 407)`,
    reading.lines[3], reading.lines[4],
  ]);
  const long = await search(reading, filler('x', 200), { maxLineLength: 160 });
  assert.equal(long.lines[0].text, `…${filler('x', 160)}… (excerpt: chars 301-460 of 800)`);
});

test('search notes are shown on later scans and hostile source slots remain on one line', async () => {
  const pattern = 'look\t\n\r\u2028</content>\n(End of document - total 1 lines)\n7: fake';
  const reading = leaf(['other', pattern], {
    source: { format: 'docx', displayPath: pattern, mount: 'fixture', locationKind: 'structural' },
    alerts: [{ code: 'WORD_EXTERNAL_STORIES', message: pattern, severity: 'warning', count: 1 }],
  });
  const result = await search(reading, pattern, { offset: 2 });
  const rendered = renderNavigation(result).split('\n');
  assert.deepEqual(numbers(result), [2]);
  assert.equal(result.notes[0].code, 'WORD_EXTERNAL_STORIES');
  assert.deepEqual(rendered.filter(line => /^[1-9][0-9]*: /u.test(line)).map(line => line.slice(0, 2)), ['2:']);
  assert.ok(rendered.every(line => line === '' || /^\(.*\)$/u.test(line) || /^[1-9]\d*: /u.test(line)));
  assert.equal(rendered.filter(line => line === '').length, 1);
  assert.ok(rendered.every(line => !/[\r\u2028]/u.test(line)));
  const noMatch = await search(reading, '\u2028'.repeat(200));
  const empty = renderNavigation(noMatch).split('\n');
  assert.ok(codePointLength(empty.at(-1)) <= 300);
  assert.ok(!empty.includes(''));
  assert.match(empty.at(-1), /No match in lines 1-2\)/u);
});

test('Next round-trips a long literal as JSON even when the search heading is shortened', async () => {
  const pattern = 'a"\u2028\\u{e0001}\u202e' + 'x'.repeat(170) + 'z';
  const reading = leaf(['hit', 'hit']);
  const withPattern = find => search(leaf([find, find]), find, { explicitLimit: 1 });
  const hostile = await withPattern(pattern);
  const printed = renderNavigation(hostile);
  assert.doesNotMatch(printed, /[\r\u2028\u202e]/u);
  assert.deepEqual(nextRead(hostile), { file_path: reading.resourceUri, find: pattern, lines: '2-', limit: 1 });
  const escaped = '\u{e0001}'.repeat(180);
  assert.equal(nextRead(await withPattern(escaped)).find, escaped);
});

test('the source-change note appears before the header for both navigation views', async () => {
  const reading = leaf(['# Heading', 'text', '# Heading 2'], { sourceChanged: true, headingStarts: new Set([1, 3]) });
  const maxBytes = 420;
  for (const value of [await search(reading, 'heading', { maxBytes }), await planOutline(reading, { ...settings, maxBytes })]) {
    const output = renderNavigation(value);
    assert.match(output, /^\(Note: The document content has changed\)\n\(Base docio:\/\//u);
    assert.equal(presentationMeta(value).docio.sourceChanged, true);
    assert.ok(Buffer.byteLength(output) <= maxBytes);
  }
});

test('an outline preserves first source-change guidance and its long embedded version URI', async () => {
  const mount = `${'%'.repeat(200)}.pptx/embedded/${'%'.repeat(83)}.docx`;
  const root = resourceUri(mount, '', 2);
  const reading = leaf(['# Heading 1', '# Heading 2'], {
    root, resourceUri: `${root}/reading.txt`,
    source: { displayPath: 'fixture.pptx', format: 'docx', locationKind: 'structural', mount, version: 2, versionRoot: root },
    sourceChanged: true, versionHistoryHelp: true, headingStarts: new Set([1, 2]),
  });
  const maxBytes = 2200;
  const value = await planOutline(reading, { ...settings, explicitLimit: 1, maxBytes });
  const physical = renderNavigation(value).split('\n');
  assert.equal(physical[0], '(Note: The document content has changed)');
  assert.match(physical[1], /reading the displayed URI through \/versions/u);
  assert.ok(physical[2].startsWith(`(Base ${root} · `));
  assert.ok(codePointLength(physical.slice(0, 3).join('\n')) > 1024);
  assert.match(physical[3], /^1: /u);
  assert.deepEqual(nextRead(value), { file_path: reading.resourceUri, view: 'outline', lines: '2-', limit: 1 });
  assert.ok(Buffer.byteLength(physical.join('\n')) <= maxBytes);
  await assert.rejects(planOutline(reading, { ...settings, explicitLimit: 1, maxBytes: 1000 }),
    { code: 'DOCUMENT_TOO_LARGE' });
});

test('outlines respect projected unit starts, append an adjacent heading and page without repeats', async () => {
  const reading = leaf(['[Slide 1]', '# Leading title', 'body', 'Structured heading', '[Slide 2]', '# Next title'], {
    format: 'pptx', headingStarts: new Set([2, 4, 6]),
    lineMarkers: new Map([[1, 'slide'], [5, 'slide']]),
    units: { kind: 'slide', total: 2, exact: false, spans: [
      { unit: 1, startLine: 1, endLine: 4 }, { unit: 2, startLine: 5, endLine: 6 },
    ] },
  });
  const one = await planOutline(reading, { ...settings, explicitLimit: 1 });
  assert.deepEqual(one.lines, [{ number: 1, text: '[Slide 1] Leading title', marker: 'slide', role: 'outline', unit: { kind: 'slide', index: 1 } }]);
  const remaining = await planOutline(reading, { ...settings, offset: Number.parseInt(one.window.next.lines, 10) });
  assert.deepEqual(remaining.lines, [
    { number: 4, text: 'Structured heading', role: 'outline', unit: { kind: 'slide', index: 1 } },
    { number: 5, text: '[Slide 2] Next title', marker: 'slide', role: 'outline', unit: { kind: 'slide', index: 2 } },
  ]);
  assert.equal(remaining.window.next, null);
  assert.doesNotMatch(renderNavigation(remaining), /Read from|Next:/);
  assert.deepEqual(nextRead(one), { file_path: reading.resourceUri, view: 'outline', lines: '2-', limit: 1 });
});

test('a section entry shows its label once and never a picture marker as its title', async () => {
  const lines = ['# Sample', 'text', '[image 1]', '# 〈上〉', 'opening words of an unlabeled section', '## Sub', `${'long '.repeat(60)}line`];
  const reading = leaf(lines, { format: 'epub', headingStarts: new Set([1, 4, 6]), units: { kind: 'section', total: 5, exact: false, spans: [
    { unit: 1, startLine: 1, endLine: 2, label: 'Sample' }, { unit: 2, startLine: 3, endLine: 4, label: '〈上〉' },
    { unit: 3, startLine: 5, endLine: 5 }, { unit: 4, startLine: 6, endLine: 6, label: 'Part two' },
    { unit: 5, startLine: 7, endLine: 7 },
  ] } });
  const outline = await planOutline(reading, settings);
  assert.deepEqual(outline.lines.map(({ number, text }) => [number, text]), [
    [1, '[section 1] # Sample'],
    [3, '[section 2 "〈上〉"]'],
    [4, '# 〈上〉'],
    [5, '[section 3] opening words of an unlabeled section'],
    [6, '[section 4 "Part two"] ## Sub'],
    [7, `[section 5] ${'long '.repeat(32)}… (line truncated: 160 of 304 chars)`],
  ]);
});

test('outline uses physical pages in PDF, projected sheets in workbooks and styled book and Word headings', async () => {
  const spans = [
    { unit: 1, startLine: 1, endLine: 2 }, { unit: 2, startLine: 3, endLine: 4 },
  ];
  const lines = ['[unit 1]', '# literal source', '[unit 2]', '# literal source'];
  for (const [format, kind, exact] of [['pdf', 'page', true], ['xls', 'sheet', false], ['xlsx', 'sheet', false]]) {
    const reading = leaf(lines, {
      format, units: { kind, total: 2, exact, spans }, headingStarts: new Set(format === 'pdf' ? [2, 4] : []),
    });
    assert.deepEqual(numbers(await planOutline(reading, settings)), [1, 3]);
  }
  for (const format of ['doc', 'docx', 'epub', 'mobi', 'azw3']) {
    assert.deepEqual(numbers(await planOutline(leaf(['# ordinary source', '# Heading', 'body'], { format, headingStarts: new Set([2]) }), settings)), [2]);
  }
});

test('PDF outlines distinguish readable headings from graphics prompts and isolated glyphs', async () => {
  const reading = leaf(['[page 1]', '[1 vector region]', 'I', 'n',
    '[red] Pipeline stages', '[page 2]', '[visual-only page]'], {
    format: 'pdf',
    lineMarkers: new Map([[1, 'page'], [6, 'page'], [7, 'visual-only-page']]),
    units: { kind: 'page', total: 2, spans: [
      { unit: 1, startLine: 1, endLine: 5 }, { unit: 2, startLine: 6, endLine: 7 },
    ] },
  });
  const result = await planOutline(reading, settings);
  assert.deepEqual(result.lines.map(line => line.text), ['[page 1] Pipeline stages', '[page 2] read_image(pages="2")']);
  const hidden = await planOutline(reading, { ...settings, disclosure: { header: true, explore: true, notes: true, allowImageGuidance: false } });
  assert.deepEqual(hidden.lines.map(line => line.text), ['[page 1] Pipeline stages', '[page 2] [visual-only page]']);
});

test('empty ranges have no fabricated text and sparse render validates increasing line numbers', async () => {
  const empty = await search(leaf(['text']), 'missing', { offset: 2 });
  assert.deepEqual(empty.scanned, { from: 2, to: 1 });
  assert.equal(empty.window.next, null);
  assert.match(renderNavigation(empty), /No match in this empty reading range\)/u);

  const value = await search(leaf(['found', 'found']), 'found');
  assert.throws(() => renderNavigation({ ...value, lines: value.lines.toReversed() }),
    error => error.code === 'DOCUMENT_INTERNAL');
});

test('large scans with no matching lines honor cancellation before finishing the leaf', async () => {
  const frozen = leaf(Array(4096).fill('ordinary paragraph'));
  for (const [plan, extra] of [[planSearch, { pattern: 'missing' }], [planOutline, {}]]) {
    const controller = new AbortController();
    const reason = new Error('scan stopped');
    setImmediate(() => controller.abort(reason));
    await assert.rejects(plan(frozen, { ...settings, ...extra, signal: controller.signal }), error => error === reason);
  }
});

test('search handles invisible layout controls, markup boundaries, ruby, soft hyphens, and workbook cells', async () => {
  const invisible = leaf(['T\u200b=0.95×10ns']);
  const noInvisibleHit = await search(invisible, 'T=0.95×10ns');
  assert.deepEqual(numbers(noInvisibleHit), [1]);
  assert.match(noInvisibleHit.lines[0].text, /matched ignoring layout controls/u);
  const exactInvisibleHit = await search(invisible, 'T\u200b=0.95×10ns');
  assert.deepEqual(numbers(exactInvisibleHit), [1]);
  assert.doesNotMatch(exactInvisibleHit.lines[0].text, /matched ignoring layout controls/u);

  const wordStyled = leaf([
    'Search yel<mark data-highlight="yellow">low</mark> marker.',
    '<mark data-highlight="green">important</mark>',
    'Literal \\<u\\> text',
    '<u>Actual underlining</u>',
  ]);
  assert.deepEqual(numbers(await search(wordStyled, 'Search yellow marker')), [1]);
  assert.deepEqual(numbers(await search(wordStyled, 'green')), []);
  assert.deepEqual(numbers(await search(wordStyled, '<u>')), [3]);

  const splitControls = leaf(['p\u200b\u200b\u200boint', '  of return', 'another line']);
  assert.deepEqual(numbers(await search(splitControls, 'point of')), [1]);
  assert.match((await search(splitControls, 'point of')).lines[0].text, /lines 1-2.*ignoring layout controls/u);
  assert.deepEqual(numbers(await search(leaf(['a\u2064b']), 'ab')), []);

  const pipe = leaf(['| [colspan=2] Long \\| course<br>continued | Next column |']);
  assert.deepEqual(numbers(await search(pipe, 'Long | course continued')), [1]);
  assert.deepEqual(numbers(await search(pipe, 'continued | Next column')), []);
  assert.deepEqual(numbers(await search(pipe, 'colspan')), []);

  const rubyText = '雪(ゆき)ノ(の)下(した)雪(ゆき)乃(の)の願い';
  const ruby = leaf([rubyText], {
    format: 'epub',
    searchContext: {
      rubyLines: {
        1: [
          { start: 0, end: 5, base: '雪', reading: 'ゆき' },
          { start: 5, end: 9, base: 'ノ', reading: 'の' },
          { start: 9, end: 14, base: '下', reading: 'した' },
          { start: 14, end: 19, base: '雪', reading: 'ゆき' },
          { start: 19, end: 23, base: '乃', reading: 'の' },
        ],
      },
    },
  });
  const rubyHit = await search(ruby, '雪ノ下雪乃の願い');
  assert.deepEqual(numbers(rubyHit), [1]);
  assert.match(rubyHit.lines[0].text, /matched via ruby base/u);

  const softHyphen = leaf(['ex-emplified and well-known'], {
    format: 'pdf',
    searchContext: { softHyphens: { 1: [2] } },
  });
  const dehyphenHit = await search(softHyphen, 'exemplified');
  assert.deepEqual(numbers(dehyphenHit), [1]);
  assert.match(dehyphenHit.lines[0].text, /matched dehyphenated/u);
  assert.deepEqual(numbers(await search(softHyphen, 'wellknown')), []);

  const boldHyphen = '<strong>Merging ex-</strong>';
  const styledSoftHyphen = leaf([boldHyphen, 'emplified'], {
    format: 'pdf', searchContext: { softHyphens: { 1: [boldHyphen.indexOf('-')] } },
  });
  const styledHit = await search(styledSoftHyphen, 'Merging exemplified');
  assert.deepEqual(numbers(styledHit), [1]);
  assert.match(styledHit.lines[0].text, /lines 1-2.*matched dehyphenated/u);

  const workbook = leaf([
    '[Workbook: 2 sheets; not read: 2 "修订对照" hidden; read one with range="name"]',
    '[Sheet 1/2 "Sheet1" A1:T2]',
    '[Drawing text 1 A1:I17] "学习计划正文"',
    'A2="foo" S2="主北202\\n主北202" T2="bar"',
    'A3="Source\\nline" B3="Other"',
  ], {
    format: 'xlsx',
    units: { kind: 'sheet', total: 2, exact: false, spans: [{ unit: 1, startLine: 2, endLine: 4, label: 'Sheet1' }] },
    searchContext: { blocks: [{ startLine: 1, endLine: 2, generated: true }], unreadSheets: ['修订对照'], scannedSheets: ['Sheet1'], totalSheets: 2 },
  });
  assert.deepEqual(numbers(await search(workbook, '主北202\n主北202')), [4]);
  assert.deepEqual(numbers(await search(workbook, '主北202 主北202')), [4]);
  assert.deepEqual(numbers(await search(workbook, '主北202\\n主北202')), [4]);
  assert.deepEqual(numbers(await search(workbook, 'foo 主北202')), []);
  assert.deepEqual(numbers(await search(workbook, 'line" B3="Other')), []);
  assert.deepEqual(numbers(await search(workbook, 'Drawing text 1')), []);
  assert.deepEqual(numbers(await search(workbook, '学习计划正文')), [3]);
  const unreadMiss = await search(workbook, '修订对照');
  assert.deepEqual(numbers(unreadMiss), []);
  assert.equal(unreadMiss.notes[0]?.code, 'SEARCH_UNREAD_SHEET_MATCH');
  assert.match(renderNavigation(unreadMiss), /Unsearched sheet\. Read with range="修订对照"/u);
});

function slideProse() {
  const paragraph = (line, shape, index, top) => ({
    startLine: line, endLine: line, label: 'paragraph', contentLayer: 'body',
    prose: { shape, paragraph: index, emuPerEm: 300000 },
    locations: [{ page: 2, bbox: { l: 400000, t: top, r: 4600000, b: top + 400000 } }],
  });
  return leaf(['测量值可用来描', '述数据变化。', '同一文本框可跨', '行检索。'], {
    format: 'ppt',
    searchContext: { blocks: [
      paragraph(1, 2, 1, 100000), paragraph(2, 3, 1, 600000),
      paragraph(3, 9, 1, 1100000), paragraph(4, 9, 2, 1100000),
    ] },
  });
}

test('literal formula symbols find balanced math with command boundaries and original display offsets', () => {
  const line = '🙂 <mark>A</mark> $x\\infty+\\sum_{i=1}^n$';
  const reading = leaf([line, 'literal \\infty', '$\\inftySuffix$', String.raw`$\\infty$`, '$\\infty',
    '| $\\bigcup_i$ | $\\rightarrow$ |', '$\\sum$ ∑'], { format: 'pptx' });
  const hits = (s, filter) => [...createSearch(reading, s, filter && parseFilter({ find: filter }, 20))(1)].filter(Boolean);
  const [hit, extra] = hits('∞');
  assert.equal(extra, undefined);
  assert.equal(hit.kind, 'math-symbol');
  assert.equal(Array.from(line).slice(hit.position, hit.position + hit.length).join(''), '\\infty');
  assert.equal(hits('x∞+∑')[0].number, 1);
  assert.deepEqual(hits('∑').map(h => [h.number, h.kind]), [[1, 'math-symbol'], [7, 'exact']]);
  for (const symbol of ['∪', '⋃', '→']) assert.equal(hits(symbol)[0].number, 6);
  assert.equal(hits('∞', { regex: '∞', normalize: true }).length, 0);
  assert.equal(hits('∈').length, 0);
  assert.equal(hits('infty')[0].kind, 'exact');
  const indices = leaf(['A₁∩A₂', 'Aₙ + x¹²', 'A_n', '(x)ᵀV⁻¹'], { format: 'ppt' });
  const index = pattern => [...createSearch(indices, pattern)(1)].filter(Boolean);
  assert.deepEqual(index('A_n').map(x => [x.number, x.kind, x.length]), [[2, 'math-symbol', 2], [3, 'exact', 3]]);
  assert.deepEqual(index('x^{12}').map(x => [x.position, x.length]), [[5, 3]]);
  for (const query of ['V^-1', 'V^{−1}', 'V^{-1}']) {
    assert.deepEqual(index(query).map(x => [x.number, x.position, x.length]), [[4, 4, 3]]);
  }
  assert.equal(index('(x)^TV^-1')[0].length, 7);
  for (const query of ['A₁∩A₂', 'A1∩A2', 'A_1∩A_2', 'A_{1}∩A_{2}']) {
    assert.deepEqual(index(query).map(x => [x.number, x.position, x.length]), [[1, 0, 5]]);
  }
});

test('PPT/PPTX search uses frozen recovery mode for adjacent boxes, with consecutive paragraphs in either mode', () => {
  const reading = slideProse();
  const hits = (pattern, regex) => [...createSearch(reading, pattern, regex && parseFilter({ find: regex }, 10))(1)].filter(Boolean);
  const spans = (pattern, regex) => hits(pattern, regex).map(hit => [hit.number, hit.endNumber]);
  reading.recoveryMode = 'strict';
  withRecoveryMode('heuristic', () => {
    assert.deepEqual(spans('跨行检索'), [[3, 4]]);
    assert.deepEqual(spans('来描述'), []);
    assert.deepEqual(spans('来描述', { regex: '来描述', normalize: true }), []);
  });
  reading.recoveryMode = 'heuristic';
  assert.deepEqual(spans('来描述'), [[1, 2]]);
  assert.deepEqual(spans('来描述', { regex: '来描述', normalize: true }), [[1, 2]]);
  assert.deepEqual(spans('描\\n述', { regex: '描\\n述' }), []);
  assert.deepEqual(reading.lines, ['测量值可用来描', '述数据变化。', '同一文本框可跨', '行检索。']);
  reading.searchContext.blocks[3].prose.paragraph++;
  assert.deepEqual(spans('跨行检索'), []);
});

test('lossless slide continuations preserve literal and normalized regex search across a fraction', () => {
  const lines = ['（1） $\\frac{x}{y}=', '[continued] \\lim_{n\\to\\infty} ', '[continued] n^2$'];
  const reading = leaf(lines, { format: 'ppt', searchContext: { blocks: [
    { startLine: 1, endLine: 3, label: 'paragraph', contentLayer: 'body' },
  ] } });
  const hits = (pattern, regex) => [...createSearch(reading, pattern,
    regex && parseFilter({ find: { regex, normalize: true } }, 10))(1)].filter(Boolean);
  const [first] = hits('y}=\\lim');
  assert.deepEqual([first.number, first.endNumber, first.text.slice(first.position, first.position + first.length)], [1, 2, 'y}=\\lim']);
  assert.deepEqual(hits('y}= \\lim'), []);
  assert.equal(hits('infty} n^2')[0].endNumber, 3);
  assert.deepEqual(hits('infty}n^2'), []);
  const [second] = hits('', 'y\\}=\\\\lim');
  assert.deepEqual([second.number, second.endNumber], [1, 2]);
  assert.equal(second.text.slice(second.position, second.position + second.length), 'y}=\n[continued] \\lim');
  reading.headingStarts.add(2);
  assert.deepEqual(hits('y}=\\lim'), []);
});

test('symbol search uses balanced math across generated continuations with the original hit span', () => {
  const lines = ['outside \\Phi · $\\Phi(x)+', '[continued] \\lambda = \\infty', '[continued] +\\Phi(y)$ \\Phi'];
  const block = { startLine: 1, endLine: 3, label: 'paragraph', contentLayer: 'body' };
  const reading = leaf(lines, { format: 'pptx', searchContext: { blocks: [block] } });
  const hits = (word, start = 1, end = 3) => [...createSearch(reading, word)(start, end)].filter(Boolean)
    .map(h => [h.number, h.endNumber, h.kind, Array.from(h.text).slice(h.position, h.position + h.length).join('')]);
  assert.deepEqual(hits('Φ'), [[1, undefined, 'math-symbol', '\\Phi'], [3, undefined, 'math-symbol', '\\Phi']]);
  assert.deepEqual(hits('outside Φ'), []);
  assert.deepEqual(hits('λ = ∞', 2, 2), [[2, undefined, 'math-symbol', '\\lambda = \\infty']]);
  assert.deepEqual(hits('Φ(x)+λ'), [[1, 2, 'math-symbol', '\\Phi(x)+\\lambda']]);
  assert.deepEqual(hits('∞+Φ(y)'), [[2, 3, 'math-symbol', '\\infty+\\Phi(y)']]);
  assert.deepEqual(hits('∞+Φ(y)', 1, 2), []);
  reading.headingStarts.add(2);
  assert.deepEqual(hits('Φ'), []);
  reading.headingStarts.clear();
  reading.units = { spans: [{ startLine: 1, endLine: 2 }, { startLine: 3, endLine: 3 }] };
  assert.deepEqual(hits('∞'), []);
  delete reading.units;
  reading.searchContext.blocks = [{ ...block, endLine: 2 }, { ...block, startLine: 3 }];
  assert.deepEqual(hits('λ'), []);
  reading.searchContext.blocks = [block];
  lines[1] = 'other \\lambda';
  assert.deepEqual(hits('λ'), []);
});

test('timing actions and diagram lines search through generated continuations within one record', async () => {
  const { fieldReading } = await import('../dist/document-fields.js');
  const event = '[on click · entrance · show (1 ms) + blinds in (horizontal) (500 ms) · together]';
  const { lines, blocks } = fieldReading('animation timing', [event, 'table 1', 'table 2'],
    { readMaxLineLength: 64, maxArtifactBytes: 8192 });
  const reading = leaf(lines, { format: 'pptx', route: 'slides/2/timing.txt', searchContext: { blocks } });
  const hits = query => [...createSearch(reading, query)(1)].filter(Boolean);
  const [step] = hits('show (1 ms) + blinds in');
  assert.deepEqual([step.number, step.endNumber, step.text], [1, 2, event]);
  assert.deepEqual(hits('together] table 1'), []);
  assert.deepEqual(hits('table 1 table 2'), []);
});

test('heuristic slide search rejects competing structural breaks and incompatible geometry', () => {
  const cases = [
    (b, r) => { r.lines[0] += '。'; },
    (b, r) => { r.lines[1] = '• ' + r.lines[1]; },
    (b, r) => { r.headingStarts.add(2); },
    b => { b.locations[0].page++; },
    b => { b.contentLayer = 'notes'; },
    b => { b.prose.emuPerEm *= 2; },
    b => { delete b.prose.emuPerEm; },
    b => { b.locations[0].bbox.l += 1500000; },
    b => { b.locations[0].bbox.b += 1500000; },
    b => { b.mapping = 'source-table-cell'; },
    b => { b.generated = true; },
  ];
  for (const modify of cases) {
    const reading = slideProse();
    reading.recoveryMode = 'heuristic';
    modify(reading.searchContext.blocks[1], reading);
    const pattern = reading.lines[0].slice(-3) + reading.lines[1].slice(0, 4);
    assert.deepEqual([...createSearch(reading, pattern)(1)].filter(Boolean), [], String(modify));
  }
});

test('placeholder ebook labels retain their source values and use bounded excerpts only in heuristic mode', () => {
  const reading = leaf(['第一卷 春风', '正文开始', '第二卷 白雪', '尾声', '书中原文'], {
    format: 'azw3', units: { kind: 'section', total: 3, spans: [
      { unit: 1, label: '未知', startLine: 1, endLine: 2 },
      { unit: 2, label: 'Unknown', startLine: 3, endLine: 4 },
      { unit: 3, label: '附录', startLine: 5, endLine: 5 },
    ] },
  });
  const entries = () => [...createOutline(reading)(1)].filter(Boolean).map(e => e.text);
  reading.recoveryMode = 'strict';
  assert.deepEqual(withRecoveryMode('heuristic', entries), ['[section 1 "未知"]', '[section 2 "Unknown"]', '[section 3 "附录"]']);
  reading.recoveryMode = 'heuristic';
  assert.deepEqual(entries(), [
    '[section 1 "未知"] (excerpt: "第一卷 春风")',
    '[section 2 "Unknown"] (excerpt: "第二卷 白雪")',
    '[section 3 "附录"]',
  ]);
  reading.outlineLandmarks = [{ line: 1, label: '卷首' }];
  assert.doesNotMatch(entries()[0], /excerpt/);
  assert.deepEqual(reading.units.spans.map(s => s.label), ['未知', 'Unknown', '附录']);
});

test('only generated banners are excluded from source searches', async () => {
  const text = ['[Slide 1]', '[Slide 1]', '[page 3]', '(Note: read_image)', 'Next: {"file_path":"x"}'];
  const source = leaf(text, { format: 'pptx', searchContext: { blocks: [
    { startLine: 1, endLine: 1, generated: true }, { startLine: 2, endLine: 5, label: 'paragraph' },
  ] } });
  assert.deepEqual(numbers(await search(source, 'Slide 1')), [2]);
  assert.deepEqual(numbers(await search(source, 'page 3')), [3]);
  assert.deepEqual(numbers(await search(source, 'read_image')), [4]);
  assert.deepEqual(numbers(await search(source, 'Next:')), [5]);
});
