import test from 'node:test';
import assert from 'node:assert/strict';
import { buildIssuesLedger } from '../dist/resource-issues.js';
import { projectWorkbook, projectTable, exportDelimited, exportWorkbookPortable, workbookAudit, parseAddress, parseRange } from '../dist/grid.js';
import { tableCellRecord, worksheetCellRecord } from '../dist/cell-records.js';
import { mergeRecalculatedWorkbook } from '../dist/xlsx/workbook-results.js';
import { takeWorkbookStructure } from '../dist/xlsx/workbook-resources.js';

function book(cells, extra = {}, workbook = {}) {
  return { schema: 'sparse-ooxml-3', dateSystem: '1900', valueOrigin: 'source-file', selection: {},
    coverage: { images: 'not-interpreted' }, calculationSettings: { calcMode: 'auto' }, definedNames: [],
    sheets: [{ name: 'Data', order: 0, expanded: true, state: 'visible', cells, merges: [], hiddenRows: [], hiddenColumns: [], ...extra }], ...workbook };
}
const cell = (address, kind, value, extra = {}) => ({ address, kind, ...(value === undefined ? {} : { value }), ...extra });
const errorCode = code => error => error.code === code;

test('a native chart sheet keeps chart values without advertising a synthetic worksheet range', () => {
  const chart = { range: 'A2:J38', title: 'Growth', chartTypes: ['line'], columns: ['n', 'value'], rows: [['1', '2']] };
  const input = book([], { name: 'Chart1', objects: [{ type: 'drawing', drawing: { charts: [chart] } }] });
  const chartBook = takeWorkbookStructure({
    metadata: { format: 'xls' },
    artifacts: { 'document.json': Buffer.from(JSON.stringify(book([], {
      ...input.sheets[0], type: 'chartsheet', sourceChartSheet: true,
    }))) },
  });
  for (const raw of [chartBook, mergeRecalculatedWorkbook(chartBook, input, {})]) {
    for (const selection of [{}, { sheet: 'Chart1' }]) {
      const view = projectWorkbook(raw, { selection }).text;
      assert.match(view, /"Chart1" chart sheet/u);
      assert.match(view, /\[Chart 1 "Growth"/u);
      assert.match(view, /\| 1 \| 2 \|/u);
      assert.doesNotMatch(view, /image\.png|A2:J38/u);
    }
  }
  const text = projectWorkbook(input).text;
  assert.match(text, /Chart 1 A2:J38.*Growth/u);
  assert.doesNotMatch(text, /inspect sheets\//u);
});

test('date and clock formula records keep the saved and recalculated display values', () => {
  const cached = (raw, normalized) => ({
    status: 'present', kind: 'date', value: raw, rawNumericText: raw, normalizedValue: normalized,
  });
  const raw = book([
    cell('A1', 'formula', undefined, {
      formula: '=TODAY()', numberFormat: 'yyyy-mm-dd', cached: cached('45292', '2024-01-01T00:00:00'),
    }),
    cell('B1', 'formula', undefined, {
      formula: '=MOD(NOW(),1)', numberFormat: 'hh:mm:ss', cached: cached('0.5', '12:00:00'),
    }),
  ]);
  assert.equal(projectWorkbook(raw).lines.at(-1), 'A1=2024-01-01{=TODAY()} B1=12:00:00{=MOD(NOW(),1)}');
  const recalculated = structuredClone(raw);
  recalculated.sheets[0].cells[0].cached = cached('45293', '2024-01-02T00:00:00');
  recalculated.sheets[0].cells[1].cached = cached('0.75', '18:00:00');
  const merged = mergeRecalculatedWorkbook(raw, recalculated, {});
  assert.equal(projectWorkbook(merged).lines.at(-1),
    'A1=2024-01-02{=TODAY()}[saved 2024-01-01] B1=18:00:00{=MOD(NOW(),1)}[saved 12:00:00]');
});

test('workbook context accepts mixed headings within the first ten rows with stored content', () => {
  const blanks = Array.from({ length: 12 }, (_, index) => cell('A' + (index + 1), 'blank'));
  const headings = [cell('A25', 'string', 'Period'), cell('B25', 'string', 'Start'),
    cell('C25', 'number', '2024'), cell('D25', 'number', '2025')];
  const numbers = Array.from({ length: 10 }, (_, index) => cell('A' + (index + 14), 'number', '1'));
  const project = cells => projectWorkbook(book([...blanks, ...cells, ...headings]));
  const tenth = project(numbers.slice(0, 9));
  const { startLine, endLine } = tenth.sheets[0].header;
  assert.equal(startLine, endLine);
  assert.equal(tenth.lines[startLine - 1], 'A25="Period" B25="Start" C25=2024 D25=2025');
  assert.equal(project(numbers).sheets[0].header, undefined);
});

test('worksheet values preserve lexemes and every formula-cache state in closed tokens', () => {
  const formula = (address, expression, cached, extra) => cell(address, 'formula', undefined, {
    formula: expression, cached, ...extra,
  });
  const raw = book([
    cell('A1', 'number', '0', { rawNumericText: '000' }),
    cell('B1', 'boolean', false), cell('C1', 'string', ''), cell('E1', 'blank'),
    cell('A2', 'number', '12345678901234567890.1', { rawNumericText: '12345678901234567890.1e-22' }),
    cell('B2', 'string', 'A "quote" \\ equals= and ] }\nsecond row'),
    cell('C2', 'date', '45292', { rawNumericText: '45292', normalizedValue: '2024-01-01T00:00:00', numberFormat: 'yyyy-mm-dd' }),
    cell('D2', 'date', '45292', { rawNumericText: '45292', normalizedValue: '2024-01-01T00:00:00', numberFormat: 'yyyy-mm-dd hh:mm' }),
    cell('E2', 'date', '1.5', { rawNumericText: '1.5', normalizedValue: '1 day, 12:00:00' }),
    cell('F2', 'date', '1.5', { rawNumericText: '1.5' }),
    formula('A3', '=1-1', { status: 'present', kind: 'number', value: '0', rawNumericText: '0' }),
    formula('B3', '=FALSE()', { status: 'present', kind: 'boolean', value: false }),
    formula('C3', '=""', { status: 'empty-result', kind: 'string', value: '' }),
    formula('D3', '=1', { status: 'missing' }),
    formula('E3', '=G2', { status: 'unknown' }),
    formula('F3', undefined, { status: 'present', kind: 'number', value: '50' }),
    formula('G3', '=1/0', { status: 'error', value: '#DIV/0!' }),
    formula('H3', '=IF(A1,"} Z9=\"x\"",0)\n', { status: 'error', value: '#bad Z9=0' }),
    cell('A4', 'string', 'link', { hyperlink: { target: 'https://example.test/?q=a]' } }),
    cell('B4', 'unusual', '[X]'),
  ]);
  const projected = projectWorkbook(raw);
  assert.doesNotMatch(projected.text, /cachedValue\{=FORMULA\}/);
  assert.deepEqual(projected.sheets[0].formulaLines, [{ start: 4, end: 4 }]);
  assert.equal(projected.lines[1], 'A1=000 B1=FALSE C1=""');
  for (const token of ['A2=12345678901234567890.1e-22', 'C2=2024-01-01', 'D2=2024-01-01T00:00:00',
    'E2=date("1 day, 12:00:00")', 'F2=date(1.5)', 'A3=0{=1-1}', 'B3=FALSE{=FALSE()}',
    'D3={=1}', 'E3=?{=G2}', 'F3=50{=?}', 'G3=#DIV/0!{=1/0}',
    'H3=error("#bad Z9=0")', 'A4="link"[link "https://example.test/?q=a]"]', 'B4=unusual("[X]")']) {
    assert.ok(projected.text.includes(token), token);
  }
  assert.ok(!projected.lines.some(line => line.startsWith('[continued]') || line.includes('\r')));
  assert.deepEqual(workbookAudit(raw), raw);
});

function splitOutsideQuotes(line) {
  const fields = [];
  let start = 0, quote = false, escaped = false, depth = 0;
  for (let i = 0; i < line.length; i++) {
    const char = line[i];
    if (quote) {
      if (escaped) escaped = false;
      else if (char === '\\') escaped = true;
      else if (char === '"') quote = false;
    } else if (char === '"') quote = true;
    else if ('{[('.includes(char)) depth++;
    else if ('}])'.includes(char)) depth--;
    else if (char === ' ' && depth === 0) {
      fields.push(line.slice(start, i));
      start = i + 1;
    }
  }
  assert.equal(depth, 0);
  assert.equal(quote, false);
  fields.push(line.slice(start));
  return fields;
}

test('a test parser recovers address, value and formula from numbered-window source lines', () => {
  const string = '9: A9=0\n</content>\n(End) } \\ \u2028';
  const formula = '=IF(A1="} cell",0,1)';
  const projected = projectWorkbook(book([
    cell('A1', 'string', string),
    cell('B1', 'formula', undefined, { formula, cached: { status: 'present', kind: 'number', value: '1' } }),
  ]));
  const row = projected.lines.at(-1);
  const [one, two] = splitOutsideQuotes(row);
  const first = /^(\w+)=(.*)$/u.exec(one);
  const second = /^(\w+)=(\d+)\{(.*)\}$/u.exec(two);
  assert.deepEqual([first[1], JSON.parse(first[2]), null], ['A1', string, null]);
  assert.deepEqual([second[1], second[2], JSON.parse(second[3])], ['B1', '1', formula]);
  assert.ok(!projected.lines.some(line => line === '</content>' || line === '(End)' || line.startsWith('9: ')));
});

test('escaped long records cut at grapheme boundaries and split rows only between complete cells', () => {
  const value = '\u001b👩‍💻é'.repeat(1024);
  const cells = ['A1', 'B1', 'C1', 'D1'].map(address => cell(address, 'string', value));
  const raw = book(cells);
  const result = projectWorkbook(raw, { maxLineChars: 160, maxCellCharacters: 95 });
  assert.ok(result.lines.length > 2);
  assert.ok(result.lines.every(line => line.length <= 160 && !line.startsWith('[continued] ')));
  const tokens = result.lines.slice(1).flatMap(splitOutsideQuotes);
  assert.equal(tokens.length, 4);
  const graphemes = new Set();
  for (const { index, segment } of new Intl.Segmenter('und', { granularity: 'grapheme' }).segment(value)) {
    graphemes.add(index + segment.length);
  }
  assert.deepEqual(tokens.map((token, i) => {
    const match = /^([A-Z]+1)=(".*")…\[\+(\d+) chars (meta\/sheets\/1\/cells\/[A-Z]+1\.json)\]$/u.exec(token);
    assert.ok(match, token);
    const prefix = JSON.parse(match[2]);
    assert.ok(graphemes.has(prefix.length));
    assert.equal(prefix.length + Number(match[3]), cells[i].value.length);
    assert.equal(match[4], `meta/sheets/1/cells/${match[1]}.json`);
    return match[1];
  }), ['A1', 'B1', 'C1', 'D1']);
  assert.deepEqual(workbookAudit(raw), raw);
});

test('a bounded merged Word cell never publishes a partial generated resource marker', () => {
  const marker = '[image figures/123/image.png]';
  const lead = 'x'.repeat(30);
  const path = 'tables/1/cells/r1c1/reading.txt';
  const value = lead + marker + 'z'.repeat(120);
  const { text, cut } = tableCellRecord('r1c1:r1c2', value, 100, path,
    [{ start: lead.length, end: lead.length + marker.length }]);
  assert.equal(cut, true);
  assert.doesNotMatch(text, /\[image/);
  assert.ok(text.endsWith(` chars ${path}]`));
  assert.ok(text.length <= 100);
});

test('a cut worksheet record keeps each evidence field whole or elides it, and marks the cut value in place', () => {
  const path = 'meta/sheets/1/cells/A1.json', link = 'https://example.test/a/real/target', value = 'y'.repeat(200);
  const source = cell('A1', 'formula', undefined, { formula: 'SUM(B1:B2)', hyperlink: { target: link },
    cached: { status: 'present', kind: 'string', value } });
  const shape = /^A1=("y*")(…?)(\{=SUM\(B1:B2\)\}|\{=…\})(\[link "[^"]+"\]|\[link …\])\[\+(\d+) chars ([^\]]+)\]$/u;
  const shapes = new Set();
  for (let max = 59; max <= 320; max++) {
    const record = worksheetCellRecord('A1', source, max, path);
    assert.ok(record.text.length <= max, record.text);
    if (!record.cut) {
      assert.equal(record.text, `A1="${value}"{=SUM(B1:B2)}[link "${link}"]`);
      continue;
    }
    const match = shape.exec(record.text);
    assert.ok(match, record.text);
    assert.equal(match[6], path);
    if (match[4] !== '[link …]') assert.equal(match[4], `[link "${link}"]`);
    const shown = JSON.parse(match[1]).length;
    assert.equal(match[2] === '…', shown < value.length, record.text);
    const omitted = value.length - shown + (match[3] === '{=…}' ? 'SUM(B1:B2)'.length : 0)
      + (match[4] === '[link …]' ? link.length : 0);
    assert.deepEqual([Number(match[5]), record.omitted], [omitted, omitted], record.text);
    shapes.add(`${match[3] === '{=…}' ? 'no formula' : 'formula'}, ${match[4] === '[link …]' ? 'no link' : 'link'}`);
  }
  assert.deepEqual([...shapes].sort(), ['formula, link', 'formula, no link', 'no formula, no link']);
  assert.equal(worksheetCellRecord('A1', source, 58, path).text, `A1=""…{=…}[link …][+244 chars ${path}]`);
  assert.throws(() => worksheetCellRecord('A1', source, 57, path), errorCode('DOCUMENT_TOO_LARGE'));

  const linked = cell('A1', 'string', 'x'.repeat(200), { hyperlink: { target: link } });
  assert.equal(worksheetCellRecord('A1', linked, 100, path).text,
    `A1="${'x'.repeat(11)}"…[link "${link}"][+189 chars ${path}]`);
  const longFormula = `${'B1+'.repeat(700)}B1`;
  const computed = cell('A1', 'formula', undefined, { formula: longFormula, formulaKind: 'array', formulaRange: 'A1:A2',
    cached: { status: 'present', kind: 'number', value: '5' } });
  assert.equal(worksheetCellRecord('A1', computed, 1024, path).text,
    `A1=5{=…}[array A1:A2][+${longFormula.length} chars ${path}]`);
  const recalculated = cell('A1', 'formula', undefined, { formula: 'B1',
    cached: { status: 'present', kind: 'string', value: 's'.repeat(300) },
    recalculated: { status: 'present', kind: 'string', value: 'n'.repeat(40) } });
  assert.equal(worksheetCellRecord('A1', recalculated, 120, path).text,
    `A1="${'n'.repeat(40)}"{=B1}[saved …][+300 chars ${path}]`);
});

test('record tables print no record for an empty position and one record for a row without content', () => {
  const at = (row, col, text, spans = {}) => ({ start_row_offset_idx: row - 1, start_col_offset_idx: col - 1,
    row_span: 1, col_span: 1, text, ...spans });
  const table = { self_ref: '#/tables/0', data: { num_rows: 5, num_cols: 4, table_cells: [
    at(1, 1, 'head', { col_span: 2 }), at(1, 3, 'c'), at(1, 4, ''),
    at(2, 1, 'a'), at(2, 2, ''), at(2, 3, 'x'), at(2, 4, ''),
    at(3, 1, ''), at(3, 2, ''), at(3, 3, ''), at(3, 4, ''),
    at(4, 1, ''), at(4, 2, 'tall', { row_span: 2, col_span: 3 }),
    at(5, 1, ''),
  ] } };
  const grid = projectTable(table);
  assert.equal(grid.format, 'records');
  assert.deepEqual(grid.lines, ['r1c1:r1c2="head" r1c3="c"', 'r2c1="a" r2c3="x"', 'r3c1=""', 'r4c2:r5c4="tall"', 'r5c1=""']);
  assert.deepEqual(grid.tableRows.map(({ row, columns }) => [row, columns]),
    [[1, [1, 3, 4]], [2, [1, 2, 3, 4]], [3, [1, 2, 3, 4]], [4, [1, 2]], [5, [1]]]);
  const covered = { self_ref: '#/tables/1', data: { num_rows: 3, num_cols: 2, table_cells: [
    at(1, 1, 'JOINED', { row_span: 2, col_span: 2 }), at(3, 1, 'x'), at(3, 2, 'y'),
  ] } };
  assert.deepEqual(projectTable(covered).lines, ['r1c1:r2c2="JOINED"', 'r3c1="x" r3c2="y"']);
});

test('sparse far corners and giant trailing merges retain anchor-only extent', () => {
  const corner = projectWorkbook(book([cell('XFD1048576', 'number', '0')]));
  assert.deepEqual(corner.lines, ['[Sheet 1/1 "Data" XFD1048576:XFD1048576]', 'XFD1048576=0']);
  const raw = book([cell('A1', 'string', 'x'), cell('K49', 'number', '1')],
    { merges: [{ range: 'L1:XFD1048576', anchor: 'L1' }] });
  assert.deepEqual(projectWorkbook(raw).lines, ['[Sheet 1/1 "Data" A1:L49]', 'A1="x" L1:XFD1048576', 'K49=1']);
  assert.equal(exportDelimited(raw).bytes.toString().trimEnd().split('\r\n').length, 49);
  assert.equal(exportDelimited(raw).bytes.toString().split('\r\n')[0].split(',').length, 12);
  assert.throws(() => projectWorkbook(raw, { selection: { sheet: 'Data', range: 'A1:XFD1048576' } }),
    errorCode('DOCUMENT_TOO_LARGE'));
  assert.deepEqual(parseAddress('$XFD$1048576'), { col: 16384, row: 1048576 });
  assert.throws(() => parseRange('B2:A1'), errorCode('DOCUMENT_WORKER_PROTOCOL'));
});

test('200,000 sparse records never become spread-call arguments', () => {
  const count = 200_000;
  const projected = projectWorkbook(book(Array.from({ length: count }, (_, index) =>
    cell(`A${index + 1}`, 'number', '42'))));
  assert.equal(projected.lines.length, count + 1);
  assert.equal(projected.lines.at(-1), 'A200000=42');
  assert.deepEqual(projected.sheets[0].rows, [{ startLine: 2, firstRow: 1, rowCount: count, linesPerRow: 1 }]);
});

test('merge follower suppression costs one interval rather than a dense area and keeps evidence', () => {
  const raw = book([
    cell('A1', 'string', 'ANCHOR'), cell('M1048575', 'string', 'HIDDEN FOLLOWER'),
    cell('M1048576', 'string', 'SECOND HIDDEN FOLLOWER'),
  ], { merges: [{ range: 'A1:XFD1048576', anchor: 'A1' }] });
  const projected = projectWorkbook(raw, { maxRangeCells: 12, maxMergeChecks: 6 });
  assert.deepEqual(projected.lines.slice(1), ['A1:XFD1048576="ANCHOR"']);
  assert.match(projected.warnings.join('\n'), /2 stored values/);
  assert.equal(workbookAudit(raw).sheets[0].cells.length, 3);
  const clipped = projectWorkbook(raw, { selection: { sheet: 'Data', range: 'M1048575:M1048576' } });
  assert.ok(clipped.text.includes('its anchor A1 is outside the selection'));
  assert.ok(!clipped.text.includes('ANCHOR"') && !clipped.text.includes('HIDDEN'));
  assert.equal(exportDelimited(raw, ',', { selection: { sheet: 'Data', range: 'M1048575:M1048576' } }).bytes.toString(),
    '\r\n\r\n');
});

test('sheet inventory, hidden runs, empty sheets and recalculated evidence are explicit', () => {
  const raw = book([cell('A1', 'formula', undefined, { formula: '=1+1',
    cached: { status: 'present', kind: 'number', value: '4' },
    recalculated: { status: 'present', kind: 'number', value: '2' } })], {
    hiddenRows: [55, 57, 56, 300], hiddenColumns: [{ first: 2, last: 2 }, { first: 4, last: 6 }],
    objects: [{ type: 'drawing' }],
  });
  raw.recalculation = {};
  raw.sheets.push({ name: 'Hidden "Settings"', expanded: false, state: 'hidden' },
    { name: 'Empty', expanded: true, state: 'visible' });
  const projected = projectWorkbook(raw, { route: 'recalculated/reading.txt' });
  assert.match(projected.lines[0], /^\[Workbook: 3 sheets; not read: 2 "Hidden \\"Settings\\"" hidden/);
  assert.deepEqual(projected.sheets[0].formulaLines, [{ start: 3, end: 3 }]);
  assert.match(projected.lines[1], /hidden rows 55-57,300; hidden columns B,D-F; objects not interpreted: 1 drawing/);
  assert.equal(projected.lines[2], 'A1=2{=1+1}[saved 4]');
  assert.equal(projected.lines[3], '[Sheet 3/3 "Empty" empty]');
});

test('portable workbook export emits full per-sheet markup with spans and rejects dense giant extents', () => {
  const raw = book([cell('A1', 'string', '<data>&'), cell('B2', 'number', '2')],
    { merges: [{ range: 'A1:B1', anchor: 'A1' }] });
  raw.sheets.push({ name: 'Other & sheet', cells: [cell('A1', 'string', 'second')] });
  const html = exportWorkbookPortable(raw);
  assert.equal((html.match(/<table>/g) ?? []).length, 2);
  assert.match(html, /rowspan="1" colspan="2">&lt;data&gt;&amp;<\/td>/);
  assert.match(html, /Other &amp; sheet/);
  assert.throws(() => exportWorkbookPortable(book([cell('A1', 'number', '1'), cell('XFD1048576', 'number', '2')])),
    errorCode('DOCUMENT_TOO_LARGE'));
  assert.throws(() => projectWorkbook(raw, { maxViewBytes: 10 }), errorCode('DOCUMENT_TOO_LARGE'));
  assert.throws(() => exportDelimited(book([cell('A1', 'number', '1')]), ',', { maxAuditBytes: 10 }),
    errorCode('DOCUMENT_TOO_LARGE'));
});

test('portable workbook Markdown uses pipe tables for unmerged sheets, HTML for merged sheets, and preserves comments and formula caches', () => {
  const raw = book([
    cell('A1', 'string', 'Item'),
    cell('B1', 'string', 'Result'),
    cell('A2', 'string', 'Note', { comments: [{ author: 'Reviewer', text: 'First line\nSecond line' }] }),
    cell('B2', 'formula', undefined, { formula: '=1+2', cached: { status: 'present', kind: 'number', value: '3' } }),
  ]);
  raw.sheets.push({
    name: 'Merged',
    merges: [{ range: 'A1:B1', anchor: 'A1' }],
    cells: [cell('A1', 'string', 'Banner', { hyperlink: { target: 'https://example.com' } }), cell('A2', 'number', '1'), cell('B2', 'number', '2')],
  });
  const md = exportWorkbookPortable(raw, {}, 'markdown');
  assert.match(md, /^## Data\n\n\| Item \| Result \|\n\| --- \| --- \|\n\| Note \[comment A2\] \| 3 \(=1\+2\) \|/);
  assert.match(md, /### Comments\n\n- \*\*A2\*\* \(Reviewer\):\n  First line\n  Second line/);
  assert.match(md, /## Merged\n\n<table>\n<tr><td data-cell="A1" rowspan="1" colspan="2"><a href="https:\/\/example\.com">Banner<\/a><\/td><\/tr>/);
  const html = exportWorkbookPortable(raw, {}, 'html');
  assert.match(html, /data-formula="=1\+2">3 \(=1\+2\)<\/td>/);
  assert.match(html, /<aside class="sheet-comments"><h3>Comments<\/h3><ul>\n<li id="sheet-1-comment-A2" data-cell="A2"><strong>A2<\/strong> \(Reviewer\): First line<br>Second line<\/li>/);
});

test('pipe text escapes delimiters, not HTML, while single-column text is preserved', () => {
  const value = 'a<<b & c|d\n<BR> literal<br>';
  const table = { data: { num_rows: 1, num_cols: 2, table_cells: [
    { row: 1, col: 1, text: value }, { row: 1, col: 2, text: '$\\mathit{x}$' },
  ] } };
  assert.equal(projectTable(table).lines[0], '| a<<b & c\\|d<br><BR> literal\\<br> | $\\mathit{x}$ |');
  const one = { data: { num_rows: 2, num_cols: 1, table_cells: [
    { row: 1, col: 1, text: 'Text & code' }, { row: 2, col: 1, text: '', visualOnly: true },
  ] } };
  const projected = projectTable(one);
  assert.deepEqual(projected.lines, ['Text & code', '[image cell]']);
  assert.equal(projected.coverage.syntheticHeader, false);
  assert.ok(projected.warnings.some(warning => warning.startsWith('TABLE_IMAGE_CELLS')));
});

test('a short column preserves exact slot ranges without spending lines on padding', () => {
  const column = (...values) => ({ data: { num_rows: values.length, num_cols: 1,
    table_cells: values.map((text, i) => ({ text, row: i + 1, col: 1 })) } });
  const stack = column('', '', 'f(2)', 'f(3)');
  const projected = projectTable(stack);
  assert.deepEqual(projected.lines, ['r1–r2 empty · r3 f(2) · r4 f(3)']);
  assert.equal(projected.coverage.projection, 'column-slots');
  assert.equal(projected.tableWindow.headerLines, 0);
  assert.deepEqual(projected.index.blocks[0].locations[0].rows, [1, 4]);
  assert.deepEqual(projected.preview.lines, projected.lines);
  assert.equal(exportDelimited(stack).bytes.toString(), '\r\n\r\nf(2)\r\nf(3)\r\n');
  assert.deepEqual(projectTable(column('empty', '', '')).lines, ['r1 "empty" · r2–r3 empty']);
  assert.deepEqual(projectTable(column('f(1)', 'f(2)', 'f(3)')).lines, ['r1 f(1) · r2 f(2) · r3 f(3)']);
  assert.deepEqual(projectTable(column('A', 'B', 'C')).lines, ['A', 'B', 'C']);
  assert.deepEqual(projectTable(stack, { maxLineChars: 29 }).lines, ['', '', 'f(2)', 'f(3)']);
  for (const excluded of ['a\nb', 'two words', '[image cell]', '$x$', 'x<sub>1</sub>']) {
    assert.deepEqual(projectTable(column('', excluded, '')).lines, ['', ...excluded.split('\n'), '']);
  }
  stack.data.table_cells[0].headerScope = 'col';
  assert.notEqual(projectTable(stack).coverage.projection, 'column-slots');
});

test('CSV/TSV exports quoted original values and formulas with semantics sidecar', () => {
  const raw = book([cell('A1', 'string', 'a,"b"\r\n中文\t'), cell('B1', 'number', '0'), cell('C1', 'boolean', false), cell('D1', 'string', ''),
    cell('A2', 'formula', undefined, { formula: '=SUM(B1:C1)', cached: { status: 'missing', kind: 'number' }, numberFormat: '0.00' }),
    cell('B2', 'string', 'MERGE ANCHOR'), cell('C2', 'string', 'stored follower')], {
    selectedRange: 'A1:D2', merges: [{ range: 'B2:C2', anchor: 'B2' }], hiddenRows: [2], hiddenColumns: [{ first: 3, last: 3 }],
    objects: [{ type: 'drawing', coverage: 'not-interpreted' }], autoFilter: { range: 'A1:D2', applied: 'not-reexecuted' },
  });
  const csvVisible = exportDelimited(raw, ',');
  assert.equal(csvVisible.bytes.toString(), '"a,""b""\r\n中文\t",0,\r\n');
  assert.equal(csvVisible.excludedHiddenRows, 1);
  assert.equal(csvVisible.excludedHiddenCols, 1);
  const csv = exportDelimited(raw, ',', { content: 'all' });
  assert.equal(csv.bytes.toString(), '"a,""b""\r\n中文\t",0,false,\r\n=SUM(B1:C1),MERGE ANCHOR,,\r\n');
  assert.deepEqual(JSON.parse(csv.semanticsBytes), JSON.parse(JSON.stringify(csv.metadata)));
  assert.equal(csv.metadata.cells[4].cached.status, 'missing');
  assert.equal(csv.metadata.cells[6].value, 'stored follower');
  assert.deepEqual(csv.metadata.hiddenRows, [2]);
  assert.equal(csv.metadata.objects[0].type, 'drawing');
  assert.equal(csv.metadata.autoFilter.applied, 'not-reexecuted');
  const tsv = exportDelimited(raw, '\t', { content: 'all' });
  assert.ok(tsv.bytes.toString().startsWith('"a,""b""\r\n中文\t"\t0\tfalse\t\r\n'));
  assert.equal(tsv.extension, 'tsv');
  assert.throws(() => exportDelimited({ ...raw, sheets: [...raw.sheets, { ...raw.sheets[0], name: 'Other' }] }), errorCode('DOCUMENT_INVALID_ARGUMENT'));

  const recalculated = {
    ...book([
      cell('A1', 'formula', undefined, { formula: '=CONCATENATE("a","b")', recalculated: { kind: 'string', value: 'ab' } }),
      cell('B1', 'formula', undefined, { formula: '=1/0', recalculated: { kind: 'error', value: '#DIV/0!' } }),
      cell('C1', 'formula', undefined, { formula: '=SUM(D1:D2)', recalculated: { status: 'missing' } }),
    ]),
    recalculation: { engine: 'office', version: 'test' },
  };
  const recalcCsv = exportDelimited(recalculated, ',');
  assert.equal(recalcCsv.bytes.toString(), 'ab,#DIV/0!,=SUM(D1:D2)\r\n');
  assert.equal(recalcCsv.metadata.formulaPolicy, 'recalculated values; source expressions retained in cells');
});

test('unmerged Document tables use Markdown and spanned tables use the text grid', () => {
  const simple = { self_ref: '#/tables/0', data: { num_rows: 2, num_cols: 2, table_cells: [
    { start_row_offset_idx: 0, start_col_offset_idx: 0, row_span: 1, col_span: 1, text: 'A1' },
    { start_row_offset_idx: 0, start_col_offset_idx: 1, row_span: 1, col_span: 1, text: 'B|1' },
    { start_row_offset_idx: 1, start_col_offset_idx: 0, row_span: 1, col_span: 1, text: 'A2' },
    { start_row_offset_idx: 1, start_col_offset_idx: 1, row_span: 1, col_span: 1, text: 'B2' },
  ] } };
  const markdown = projectTable(simple);
  assert.deepEqual(markdown.lines, ['| A1 | B\\|1 |', '| --- | --- |', '| A2 | B2 |']);
  assert.equal(markdown.coverage.projection, 'table-pipe');
  const merged = { self_ref: '#/tables/1', data: { num_rows: 2, num_cols: 2, table_cells: [
    { start_row_offset_idx: 0, start_col_offset_idx: 0, row_span: 2, col_span: 2, text: 'JOINED' },
  ] } };
  const grid = projectTable(merged);
  assert.equal(grid.format, 'records');
  assert.equal(grid.lines[0], 'r1c1:r2c2="JOINED"');
  assert.ok(grid.text.includes('JOINED'));
});

test('table spans project/export without repeating anchor text; an overlapping anchor is repaired', () => {
  const table = { self_ref: '#/tables/0', prov: [{ page_no: 2 }], data: { num_rows: 2, num_cols: 3,
    table_cells: [
      { start_row_offset_idx: 0, start_col_offset_idx: 0, row_span: 2, col_span: 2, text: 'joined' },
      { start_row_offset_idx: 0, start_col_offset_idx: 2, row_span: 1, col_span: 1, text: 'top' },
      { start_row_offset_idx: 1, start_col_offset_idx: 2, row_span: 1, col_span: 1, text: 'bottom' },
    ] } };
  const result = projectTable(table);
  assert.equal((result.text.match(/joined/g) ?? []).length, 1);
  assert.equal(exportDelimited(table).metadata.tableProvenance[0].page_no, 2);
  assert.equal(exportDelimited(table).bytes.toString(), 'joined,,top\r\n,,bottom\r\n');
  const overlap = structuredClone(table);
  overlap.data.table_cells.push({ start_row_offset_idx: 1, start_col_offset_idx: 1, row_span: 1, col_span: 1, text: 'bad' });
  const repaired = projectTable(overlap);
  assert.ok(repaired.warnings.some(message => message.startsWith('TABLE_SPAN_OVERLAP_REPAIRED')));
  assert.ok(repaired.text.includes('bad'));
  assert.equal(repaired.text.match(/bad/g).length, 1);
  assert.equal(exportDelimited(overlap).bytes.toString(), '"joined\nbad",,top\r\n,,bottom\r\n');
});

test('overlapping document table cells keep independent values even when their text matches the anchor', () => {
  const cases = [
    { anchor: '10', follower: '1', value: '10\n1', folded: 1, empty: 0, duplicate: 0 },
    { anchor: '10', follower: ' 1 ', origin: 'anchor-cell', value: '10\n 1 ', folded: 1, empty: 0, duplicate: 0 },
    { anchor: '10', follower: '10', value: '10\n10', folded: 1, empty: 0, duplicate: 0 },
    { anchor: '10', follower: '10', origin: 'other-cell', value: '10\n10', folded: 1, empty: 0, duplicate: 0 },
    { anchor: '10', follower: '10', origin: 'anchor-cell', value: '10', folded: 0, empty: 0, duplicate: 1 },
    { anchor: '10', follower: '  ', value: '10', folded: 0, empty: 1, duplicate: 0 },
  ];
  for (const { anchor, follower, origin, value, folded, empty, duplicate } of cases) {
    const cells = [
      { row: 1, col: 1, colSpan: 2, text: anchor, ...(origin && { sourceObject: 'anchor-cell' }) },
      { row: 1, col: 2, text: follower, ...(origin && { sourceObject: origin }) },
    ];
    const table = { rowCount: 1, colCount: 2, cells };
    const reading = projectTable(table);
    assert.deepEqual(reading.lines, [`r1c1:r1c2=${JSON.stringify(value)}`]);
    assert.match(reading.warnings[0], new RegExp(`${folded} covered cell text.*${empty} empty.*${duplicate} proven duplicate`));
    const csv = exportDelimited(table);
    assert.equal(csv.bytes.toString(), `${folded ? `"${value}"` : value},\r\n`);
    assert.deepEqual(csv.metadata.cells, cells);
  }
});

test('workbook merge followers remain audit evidence without becoming anchor text', () => {
  const raw = book([cell('A1', 'number', '10'), cell('B1', 'number', '1'), cell('C1', 'string', '')], { merges: [{ range: 'A1:C1' }] });
  const reading = projectWorkbook(raw);
  assert.equal(reading.lines.at(-1), 'A1:C1=10');
  const follower = reading.alerts.find(a => a.code === 'GRID_MERGED_FOLLOWERS');
  assert.deepEqual(follower.params, { followers: 1, exampleRoute: 'meta/sheets/1/cells/B1.json' });
  assert.match(buildIssuesLedger(reading.alerts).lines[1], /example meta\/sheets\/1\/cells\/B1\.json/);
  const csv = exportDelimited(raw);
  assert.equal(csv.bytes.toString(), '10,,\r\n');
  assert.equal(csv.metadata.cells[1].value, '1');
});

test('a scanned form span overlap keeps both paragraphs instead of failing the page', () => {
  const table = { self_ref: '#/tables/0', data: { num_rows: 4, num_cols: 4, table_cells: [
    { start_row_offset_idx: 0, start_col_offset_idx: 0, row_span: 1, col_span: 2, text: '团队名称' },
    { start_row_offset_idx: 0, start_col_offset_idx: 2, row_span: 1, col_span: 2, text: '传源清华附中返校宣讲实践队' },
    { start_row_offset_idx: 1, start_col_offset_idx: 0, row_span: 1, col_span: 1, text: '指导教师' },
    { start_row_offset_idx: 1, start_col_offset_idx: 1, row_span: 1, col_span: 1, text: '张杨' },
    { start_row_offset_idx: 1, start_col_offset_idx: 2, row_span: 1, col_span: 2, text: '计算机学院，18015209980' },
    { start_row_offset_idx: 2, start_col_offset_idx: 0, row_span: 1, col_span: 1, text: '项目简介' },
    { start_row_offset_idx: 2, start_col_offset_idx: 1, row_span: 1, col_span: 3, text: '组织北航学生返校宣讲' },
    { start_row_offset_idx: 2, start_col_offset_idx: 2, row_span: 1, col_span: 1, text: '讲述航空航天强国的历程' },
    { start_row_offset_idx: 3, start_col_offset_idx: 0, row_span: 1, col_span: 1, text: '预期成果' },
    { start_row_offset_idx: 3, start_col_offset_idx: 1, row_span: 1, col_span: 3, text: '激励中学生接续奋斗' },
    { start_row_offset_idx: 3, start_col_offset_idx: 2, row_span: 1, col_span: 1, text: '增强实践能力' },
  ] } };
  const result = projectTable(table);
  for (const text of ['团队名称', '传源清华附中返校宣讲实践队', '张杨', '组织北航学生返校宣讲', '讲述航空航天强国的历程', '激励中学生接续奋斗', '增强实践能力']) assert.ok(result.text.includes(text), text);
  assert.ok(result.warnings.some(message => message.startsWith('TABLE_SPAN_OVERLAP_REPAIRED')));
  assert.ok(!result.warnings.some(message => message.startsWith('TABLE_STRUCTURE_UNVERIFIED')));
  assert.equal((result.text.match(/组织北航学生返校宣讲/g) ?? []).length, 1);
  assert.equal((result.text.match(/讲述航空航天强国的历程/g) ?? []).length, 1);
  assert.equal(exportDelimited(table).metadata.cells.length, 11);
});

for (const [label, ids] of [
  ['compound', ['2023-01', '2023-02']],
  ['nonconsecutive', ['1', '20']],
  ['space-separated', ['2023 01', '2023 02']],
  ['multiline without other row evidence', ['2\n3', '4']],
  ['repeated and missing', ['20', '20', '']],
]) {
  test(`${label} identifiers preserve their source table rows`, () => {
    const rows = [['编号', '名称'], ...ids.map((id, i) => [id, `Item ${i + 1}`])];
    const cells = rows.flatMap((values, row) => values.map((text, col) => ({ row: row + 1, col: col + 1, text })));
    const result = projectTable({ rowCount: rows.length, colCount: 2, cells });
    assert.equal(result.coverage.projection, 'table-pipe');
    assert.deepEqual(result.warnings, []);
    assert.deepEqual(result.lines.slice(2), rows.slice(1).map(([id, name]) => `| ${id.replaceAll('\n', '<br>')} | ${name} |`));
    assert.deepEqual(result.tableRows.slice(2).map(({ row, columns }) => [row, columns]), ids.map((_, i) => [i + 2, [1, 2]]));
  });
}

test('an explicitly spanned serial cell with corresponding adjacent rows warns and keeps coordinates', () => {
  const cells = [
    { row: 1, col: 1, text: '序号' }, { row: 1, col: 2, text: '名称' },
    { row: 2, col: 1, rowSpan: 2, text: '2\n3' }, { row: 2, col: 2, text: 'Item A' },
    { row: 3, col: 2, text: 'Item B' },
  ];
  const result = projectTable({ rowCount: 3, colCount: 2, cells });
  assert.match(result.warnings[0], /^TABLE_STRUCTURE_UNVERIFIED:.*share one cell/);
  assert.deepEqual(result.lines.slice(1), ['r2c1:r3c1="2\\n3" r2c2="Item A"', 'r3c2="Item B"']);
});

test('a serial table with matching multiline columns degrades to explicit coordinates and warns', () => {
  const header = ['序号', '课程名称', '开课院系', '课程负责人姓名', '课程代码', '新课程代码'];
  const rows = [
    ['1', '课程A', '学院甲', '张三', 'C1', 'D1'],
    ['2\n3', '课程B\n课程C', '学院乙 学院乙', '李四 王五', 'C2 C3', 'D2 D3'],
    ['', '课程D', '学院丙', '', 'C4', 'D4'],
  ];
  const cells = [];
  header.forEach((text, col) => cells.push({ start_row_offset_idx: 0, start_col_offset_idx: col, row_span: 1, col_span: 1, text }));
  rows.forEach((values, index) => values.forEach((text, col) => { if (text) cells.push({ start_row_offset_idx: index + 1, start_col_offset_idx: col, row_span: 1, col_span: 1, text }); }));
  const table = { self_ref: '#/tables/0', data: { num_rows: 4, num_cols: 6, table_cells: cells } };
  const result = projectTable(table);
  assert.equal(result.coverage.projection, 'table-records');
  assert.equal(result.coverage.tableStructure, 'unverified');
  assert.match(result.lines[0], /^r1c1=/);
  assert.ok(result.warnings.some(message => message.startsWith('TABLE_STRUCTURE_UNVERIFIED') && message.includes('share one cell')));
  assert.ok(result.text.includes('新课程代码'));
  assert.ok(result.text.includes('课程D'));
  assert.ok(!result.lines.some(line => line.startsWith('| Row |')));

  const cleanCells = [];
  header.slice(0, 3).forEach((text, col) => cleanCells.push({ start_row_offset_idx: 0, start_col_offset_idx: col, row_span: 1, col_span: 1, text }));
  for (const [index, values] of [['1', '课程A', '学院甲'], ['2', '课程B', '学院乙']].entries()) {
    values.forEach((text, col) => cleanCells.push({ start_row_offset_idx: index + 1, start_col_offset_idx: col, row_span: 1, col_span: 1, text }));
  }
  const clean = projectTable({ self_ref: '#/tables/1', data: { num_rows: 3, num_cols: 3, table_cells: cleanCells } });
  assert.equal(clean.coverage.projection, 'table-pipe');
  assert.deepEqual(clean.warnings, []);
});

test('chart sheets do not generate worksheet actions and hidden-only views exclude unrelated formulas', () => {
  const raw = book([cell('A1', 'formula', undefined, { formula: '=1' })]);
  raw.sheets.push({ name: 'ChartOnly', type: 'chartsheet', expanded: false });
  const root = projectWorkbook(raw);
  assert.match(root.text, /Chart sheet 2 "ChartOnly"; unparsed/);
  assert.doesNotMatch(root.text, /read one with range/);
  assert.deepEqual(root.unreadSheets, []);
  assert.doesNotMatch(projectWorkbook(raw, { content: 'hidden' }).text, /Formulas shown/);
});

test('random table jumps keep grouped column tiers and omit unrelated first data rows', async () => {
  const { readingContext } = await import('../dist/resource-window.js');
  const records = (cells, extra = {}) => {
    const grid = projectTable({ rowCount: 4, colCount: 3, cellHeaderPolicy: 'explicit', cells, ...extra });
    return { lines: grid.lines, tableFormat: grid.format, tableWindow: grid.tableWindow, blocks: grid.index.blocks };
  };
  const grouped = records([
    { row: 1, col: 1, rowSpan: 2, text: 'Week' }, { row: 1, col: 2, colSpan: 2, text: 'Sunday' },
    { row: 2, col: 2, text: 'Lab' }, { row: 2, col: 3, text: 'Deadline' },
    { row: 3, col: 1, text: '1' }, { row: 4, col: 1, text: '2' },
  ]);
  assert.deepEqual(readingContext(grouped, 4).lines.map(row => row.number), [1, 2]);
  const dates = records([1, 2, 3, 4].map(row => ({ row, col: 1, text: '9.' + row })), { firstRowStyle: true });
  assert.equal(readingContext(dates, 4), undefined);
  const inline = { lines: ['Title', '[table]', ...grouped.lines],
    blocks: [{ mapping: 'source-table-records', startLine: 2, endLine: 6, tableWindow: grouped.tableWindow }] };
  assert.deepEqual(readingContext(inline, 6).lines.map(row => row.number), [2, 3, 4]);
});

test('style-only blank extents are informational while a merged non-anchor value remains traceable', () => {
  const cells = [cell('A1', 'number', '3'), cell('B1', 'string', 'stored')];
  const sheet = { trimmedStyleOnlyBlankCells: 8, contentRange: 'A1:B1', storedRange: 'A1:Z10', merges: [{ range: 'A1:B1' }] };
  const { alerts } = projectWorkbook(book(cells, sheet));
  const info = alerts.find(alert => alert.code === 'GRID_STYLE_BLANKS');
  assert.equal(info.severity, 'info');
  assert.match(info.message, /A1:Z10 -> A1:B1/u);
  const { lines, counts } = buildIssuesLedger(alerts);
  assert.equal(counts.none, 1);
  assert.equal(counts.degraded, 1);
  assert.equal(lines.some(line => line.includes('GRID_STYLE_BLANKS')), false);
  assert.match(lines[1], /GRID_MERGED_FOLLOWERS \(example meta\/sheets\/1\/cells\/B1\.json\)/u);
});
