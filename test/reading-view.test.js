import assert from 'node:assert/strict';
import test from 'node:test';
import { resolveConfig } from '../dist/config.js';
import { assertDocioRead } from '../dist/contracts.js';
import { SessionDisclosureTracker } from '../dist/host/session-disclosure.js';
import { withTextResource } from '../dist/host/text-resource.js';
import { parseIntervals, formatIntervals } from '../dist/view/intervals.js';
import { planView } from '../dist/view/plan.js';
import { documentResources } from '../dist/view/resources.js';
import { project } from '../dist/view/project.js';
import { planViewWindow } from '../dist/presentation/view-window.js';
import { renderView } from '../dist/presentation/view.js';
import { deliveryDigest } from '../dist/presentation/disclosure.js';
import { deliveredNoticeKeys } from '../dist/presentation/disclosed.js';

const caps = resolveConfig();
const signal = new AbortController().signal;
const source = { displayPath: '/a.pdf', mount: 'a.pdf', version: 1, format: 'pdf', locationKind: 'pdf-page' };
const path = 'docio://a.pdf/versions/1/reading.txt';
const reading = (lines, extra) => ({
  source, resourceUri: path, route: 'reading.txt', root: 'docio://a.pdf/versions/1',
  totalLines: lines.length, lines, facts: { quality: 'not-verified' }, alerts: [], headingStarts: new Set(), ...extra,
});

function document(lines, extra) {
  const frozen = reading(lines, extra);
  const markers = extra?.lineMarkers;
  const access = {
    source,
    async freeze() { return { ...frozen }; },
    async read(_target, offset, limit) {
      return { ...frozen, offset, references: [], lines: lines.slice(offset - 1, offset - 1 + limit)
        .map((text, index) => {
          const number = index + offset;
          const marker = markers?.get(number);
          return marker ? { text, number, marker } : { text, number };
        }) };
    },
  };
  return async (args, config = caps) => {
    const view = planView(args, config);
    const resources = documentResources(access, view, args.file_path?.startsWith('docio:') ? args.file_path : undefined, config);
    const value = await planViewWindow(resources, view, { ...args, caps: config, signal });
    assertDocioRead(value);
    assert.ok(Buffer.byteLength(renderView(value)) <= config.readMaxBytes);
    return value;
  };
}

function file(chunks, config = caps, size) {
  const events = [];
  const target = { targetKey: 'id', displayPath: '/notes' };
  let stats = 0;
  const ctx = {
    emit(name, _target, event) { events.push([name, event]); },
    fs: {
      resolve: async () => target,
      processPath: () => '/notes',
      // Electron ASAR entries get a new synthetic inode on each stat.
      stat: async () => ({ type: 'file', version: 'v' + ++stats, size }),
      async streamText() {
        assert.equal(size, undefined);
        return (async function* () { yield* chunks; })();
      },
      async readText() {
        assert.notEqual(size, undefined, 'unknown-size text must be streamed');
        return chunks.join('');
      },
    },
  };
  const read = async (args, abort = signal) => {
    const view = planView(args, config);
    return withTextResource(ctx, { signal: abort }, '/notes', view, config, async resources => {
      const value = await planViewWindow(resources, view, { ...args, caps: config, signal: abort });
      assertDocioRead(value);
      assert.ok(Buffer.byteLength(renderView(value)) <= config.readMaxBytes);
      return value;
    });
  };
  return { events, read, stats: () => stats };
}

async function complete(read, initial) {
  const lines = [];
  const visited = new Set();
  let args = initial;
  do {
    const result = await read(args);
    const shown = result.lines;
    assert.ok(shown.length <= (args.limit ?? caps.readLimit));
    lines.push(...shown);
    args = result.window.next;
    if (args) {
      const token = args.resume ?? JSON.stringify(args);
      assert.ok(!visited.has(token));
      visited.add(token);
      assert.ok(visited.size < 1000);
      assert.deepEqual(args, JSON.parse(renderView(result).match(/Next: (\{.*\})\)$/u)[1]));
    }
  } while (args);
  return lines;
}

test('intervals normalize without allocating positions, reject unsafe endpoints and preserve open tails', () => {
  assert.equal(formatIntervals(parseIntervals('30-,1,5-7,-3,7-9,2,12,5', 'lines')), '1-3,5-9,12,30-');
  assert.equal(parseIntervals('1-9007199254740991', 'lines').length, 1);
  for (const bad of [0, '', '-', '1,,3', '4.5', '02', '0', '10-3', '2-3-4', '9007199254740992', '1-' + '9'.repeat(500)]) {
    assert.throws(() => parseIntervals(bad, 'lines'), { code: 'INVALID_ARGS' });
  }
  for (const args of [
    { find: {} }, { find: { regex: '(?=a)' } }, { find: { regex: '(a)\\1' } }, { find: { regex: '' } }, { find: { text: 'x', regex: 'a' } },
    { context: 1 }, { find: 'a', context: { after: -1 } }, { view: 'outline', context: 1 }, { pages: '1,2', range: 'Book' },
    { range: [] }, { range: ['a!A1:XFD1000', 'b!A1'] }, { resume: 'bad' },
  ]) assert.throws(() => planView(args, caps), { code: 'INVALID_ARGS' });
});

test('literal matches cover their whole original span and cannot borrow lines outside the selection', async () => {
  const read = document(['before', 'mid alpha', 'beta end', 'after', 'ignored']);
  const args = { find: 'alpha beta', context: 1, limit: 1 };
  const lines = await complete(read, args);
  assert.deepEqual(lines.map(l => [l.number, l.role]), [[1,'context'],[2,'hit'],[3,'hit'],[4,'context']]);
  assert.equal(lines[1].text, 'mid alpha');
  assert.equal(lines[2].matchStart, 2);
  assert.equal(lines[2].matchEnd, 3);
  assert.deepEqual(await complete(read, { ...args, lines: '1-2,4' }), []);
  assert.deepEqual(await complete(read, { find: { regex: 'alpha beta' } }), []);
});

test('unit boundaries constrain expansion, while regex anchors act on individual semantic segments', async () => {
  const read = document(['abc', 'Test', 'other', 'Test', 'end'], {
    units: { kind: 'page', total: 2, exact: true, spans: [
      { startLine: 1, endLine: 2, unit: 1 }, { startLine: 3, endLine: 5, unit: 2 },
    ] },
  });
  const lines = await complete(read, { find: { regex: '(?i)^test$' }, lines: '1-3,5', context: 4, limit: 1 });
  assert.deepEqual(lines.map(l => l.number), [1, 2]);
  assert.ok(lines.every(l => l.unit.index === 1));
  assert.deepEqual(await complete(read, { find: { regex: 'test' } }), []);
});

test('explicit line feeds and normalized layout joins keep source spans, roles and continuation scope', async () => {
  const rows = ['prior', 'Ａlpha', 'be\u00adta', 'next', 'ignored'];
  const values = result => result.map(({ text, role }) => [text, role]);
  for (const read of [file([rows.join('\r\n')]).read, document(rows)]) {
    const full = await complete(read, { find: { regex: 'Ａlpha\\nbe\u00adta' }, context: 1, limit: 1 });
    assert.deepEqual(values(full), [['prior', 'context'], [rows[1], 'hit'], [rows[2], 'hit'], ['next', 'context']]);
    assert.deepEqual(full.slice(1, 3).map(row => [row.matchStart, row.matchEnd]), [[2, 3], [2, 3]]);
    const normalized = { find: { regex: '(?i)^alpha beta', normalize: true }, context: 1, limit: 1 };
    const first = await read(normalized);
    assert.match(renderView(first), /regex .*\(normalized\)/u);
    assert.deepEqual(first.window.next.find, normalized.find);
    assert.deepEqual(first.window.next.context, normalized.context);
    await assert.rejects(read({ ...first.window.next, find: { ...normalized.find, normalize: false } }), { code: 'INVALID_ARGS' });
    assert.deepEqual(values(await complete(read, normalized)), [['prior', 'context'], [rows[1], 'hit'], [rows[2], 'hit'], ['next', 'context']]);
    assert.deepEqual(await complete(read, { ...normalized, lines: '1-2,4-' }), []);
    assert.deepEqual(await complete(read, { find: { regex: '(?i)alpha beta' } }), []);
    assert.deepEqual(await complete(read, { find: { regex: 'Ａlpha', normalize: true } }), []);
    assert.deepEqual(await complete(read, { find: { regex: '．', normalize: true } }), []);
  }
});

test('regex honors unit boundaries, table fields, and source-confirmed PDF hyphens', async () => {
  const read = document(['inter-', 'national', 'trade', 'policy', '| x | y |'], {
    searchContext: { softHyphens: { 1: [5] } },
    units: { kind: 'page', total: 2, spans: [
      { startLine: 1, endLine: 3, unit: 1 }, { startLine: 4, endLine: 5, unit: 2 },
    ] },
  });
  const hits = await complete(read, { find: { regex: 'international trade', normalize: true }, limit: 1 });
  assert.deepEqual(hits.map(row => row.number), [1, 2, 3]);
  assert.deepEqual(await complete(read, { find: { regex: 'trade\\s+policy', normalize: true } }), []);
  assert.deepEqual(await complete(read, { find: { regex: '(?s)x.*y', normalize: true } }), []);
  assert.deepEqual(await complete(read, { find: { regex: 'national\\ntrade' }, lines: '1-2,4' }), []);
  assert.deepEqual(await complete(read, { find: { regex: 'international' } }), []);
});

test('nested search, context and area validation rejects ambiguous or unsupported shapes', () => {
  for (const find of [null, false, 1, [], '  ', {}, { text: 'x', regex: 'y' }, { text: 'x', normalize: true },
    { text: 'x', field: 'any' }, { regex: 'x', normalize: 1 }, { regex: 'x', flags: 'i' }]) {
    assert.throws(() => planView({ find }, caps), { code: 'INVALID_ARGS' });
  }
  for (const context of [null, '-A1', [], {}, { after: 2, extra: 1 }, { before: null }, { after: -1 }, 1.2]) {
    assert.throws(() => planView({ find: 'x', context }, caps), { code: 'INVALID_ARGS' });
  }
  for (const range of ['A0', 'Sheet!', 'Sheet!B:A', 'Sheet!20:10', 'A1:XFE1', '1048577:1048577', "'Bad!A1", 'a!b!C3',
    [], ['Data', ''], ['Data', null], 'Table[Revenue]']) {
    assert.throws(() => planView({ range }, caps), { code: 'INVALID_ARGS' });
  }
  const refs = planView({ range: ["'O''Brien'!$B:$F", "'A1'", 'Sales!$3:$4', 'Sales!$A$2:$C$7', 'Sales!a2:c7'] }, caps);
  assert.deepEqual(refs.selector.selections, [
    { sheet: "O'Brien", axis: { kind: 'columns', start: 'B', end: 'F' } }, { sheet: 'A1' },
    { sheet: 'Sales', axis: { kind: 'rows', start: '3', end: '4' } }, { sheet: 'Sales', range: 'A2:C7' },
  ]);
  const singleSheet = { ...caps, maxWorkbookSheets: 1, maxRangeCells: 2 };
  assert.equal(planView({ range: ['Sales!A1', 'Sales!B2'] }, singleSheet).selector.selections.length, 2);
  assert.throws(() => planView({ range: ['Sales!A1', 'Sales!B2:B3'] }, singleSheet), /budget/u);
});

test('native stream counts all CRLF lines across chunks, preserves empty lines and guards file observations', async () => {
  const { events, read } = file(['a\r','\n\r','\n','b\n','tail']);
  const rows = await complete(read, { limit: 1 });
  assert.deepEqual(rows.map(l => l.text), ['a', '', 'b', 'tail']);
  assert.equal(events.length, 4);
  assert.deepEqual(events, [1, 2, 3, 4].map(n => ['fs/observed', { kind: 'present', version: 'v' + n }]));
  assert.deepEqual(await complete(read, { lines: '5-' }), []);
  await assert.rejects(read({}, AbortSignal.abort()), { name: 'AbortError' });
  assert.equal(events.length, 5);
});

test('plain reads and continuations use one stat even for ASAR-style synthetic versions', async () => {
  const content = '# First\ntext\n# Second\n';
  for (const size of [Buffer.byteLength(content), undefined]) {
    const { read, events, stats } = file([content], caps, size);
    const first = await read({ view: 'outline', limit: 1 });
    assert.equal(stats(), 1);
    const next = first.window.next;
    assert.equal(next.file_path, '/notes');
    const second = await read(next);
    assert.equal(stats(), 2);
    assert.deepEqual(second.lines.map(line => line.text), ['# Second']);
    assert.deepEqual(events.map(([, event]) => event.version), ['v1', 'v2']);
    await assert.rejects(read({ ...next, view: 'text' }), { code: 'INVALID_ARGS' });
    assert.equal(events.length, 2);
  }
});

test('a late plain-text match remains visible even beyond the maximum line preview', async () => {
  const { read } = file(['a'.repeat(20000), '🦆target', 'b'.repeat(200), '\nnext'], resolveConfig({readMaxLineLength: 30}));
  for (const args of [{ find: { regex: 'target' } }, { find: 'TARGET' }]) {
    const [hit] = await complete(read, args);
    assert.match(hit.text, /🦆target.*excerpt/u);
    assert.equal(hit.number, 1);
    assert.equal(hit.role, 'hit');
  }
});

test('context respects readLimit and exhausted pages never prefetch the next resource', async () => {
  const config = resolveConfig({ readLimit: 3 });
  assert.throws(() => planView({ find: 'x', context: 4 }, config), { code: 'INVALID_ARGS' });
  assert.throws(() => planView({ find: 'x', context: { before: 1 } }, config), { code: 'INVALID_ARGS' });
  const { read } = file(['a\nb\nc\nx\n'], config);
  const all = await complete(read, { find: 'x', context: 3, limit: 1 });
  assert.deepEqual(all.map(row => row.number), [1, 2, 3, 4]);
  assert.equal(all[0].forHit, 4);
  const requests = [];
  const access = {
    source, pageCount: 4,
    async read({ page }, offset, limit) {
      requests.push(page);
      const route = 'pages/' + page + '/reading.txt';
      return reading([{ number: 1, text: 'page ' + page }], {
        offset, references: [], route, resourceUri: 'docio://a.pdf/versions/1/' + route,
      });
    },
  };
  const singlePageConfig = resolveConfig({ readLimit: 1 });
  const view = planView({ pages: '1,3-' }, singlePageConfig);
  const resources = documentResources(access, view, undefined, singlePageConfig);
  const first = await planViewWindow(resources, view, { caps: singlePageConfig, signal });
  assert.deepEqual(requests, [1]);
  await planViewWindow(resources, view, { caps: singlePageConfig, signal, resume: first.window.next.resume });
  assert.deepEqual(requests, [1, 3]);
});

test('RE2 stream probes preserve boundary assertions, overlapping hits, soft joins and empty lines', async () => {
  const lines = Array.from({ length: 100 }, (_, i) => 'noise-' + i);
  lines.splice(15, 4, 'AB', 'AB', 'AB', 'AB');
  lines.splice(30, 2, 'long-' + 'a'.repeat(200) + '－Ｉnter\u00ad', 'national');
  lines.splice(47, 4, 'first', '', '', 'last');
  lines.splice(62, 2, 'alpha ', '  beta');
  lines.splice(78, 2, '漢', '字');
  const { read } = file([lines.join('\n')], resolveConfig({ readMaxLineLength: 32 }));
  const cases = [
    [{ regex: 'AB\\nAB' }, [16,17,18,19]],
    [{ regex: '(?m)^AB\\nAB$' }, [16,17,18,19]],
    [{ regex: '(?i)-international', normalize: true }, [31,32]],
    [{ regex: 'first\\n\\n\\nlast' }, [48,49,50,51]],
    [{ regex: '(?s)first.{3}last' }, [48,49,50,51]],
    [{ regex: 'alpha beta', normalize: true }, [63,64]],
    [{ regex: '漢字', normalize: true }, [79,80]],
    [{ regex: 'AB\\x0aAB' }, [16,17,18,19]],
  ];
  for (const [find, expected] of cases) {
    for (const limit of [1, 20]) {
      const rows = await complete(read, { find, limit });
      assert.deepEqual(rows.map(item => item.number), expected, JSON.stringify(find));
      if (expected[0] === 31) assert.match(rows[0].text, /－Ｉnter/u);
    }
  }
  const span = n => ({ find: { regex: Array(n).fill('x').join('\\n') } });
  const repeated = file([Array(18).fill('x').join('\n')]).read;
  assert.deepEqual(await complete(repeated, span(17)), []);
  assert.equal((await complete(repeated, span(16))).length, 18);
});

test('workbook fields project independently, including real cell newlines, links and comments', async () => {
  const lines = ['A1="Ａ\\nB"[comment "note"][link "https://example.test"] B1=9{=SUM(C1:D1)}', 'A2="next"'];
  const workbook = { ...source, format: 'xlsx' };
  const frozen = reading(lines, { source: workbook });
  const read = async find => {
    const view = planView({ find }, caps);
    const resources = documentResources({ source: workbook, freeze: async () => ({ ...frozen }) }, view, undefined, caps);
    const result = await planViewWindow(resources, view, { caps, signal });
    assertDocioRead(result);
    return result.lines.map(({ cell, field }) => [cell, field]);
  };
  assert.deepEqual(await read({ regex: '^Ａ\\nB$', field: 'value' }), [['A1', 'value']]);
  assert.deepEqual(await read({ regex: 'A B', normalize: true, field: 'value' }), [['A1', 'value']]);
  assert.deepEqual(await read({ regex: 'A B', field: 'value' }), []);
  assert.deepEqual(await read({ text: 'NOTE', field: 'comment' }), [['A1','comment']]);
  assert.deepEqual(await read({ regex: '^https:', field: 'link' }), [['A1','link']]);
  assert.deepEqual(await read({ regex: '^=SUM', field: 'formula' }), [['B1','formula']]);
  for (const regex of ['B.*note', 'note.*https', '9.*SUM', 'SUM.*next']) {
    assert.deepEqual(await read({ regex: '(?s)' + regex, normalize: true }), []);
  }
});

test('a selected input line over the search budget fails explicitly and unselected lines still count', async () => {
  const config = resolveConfig({ maxArtifactBytes: 256 });
  const { read, events } = file(['a\n', '界'.repeat(100), '\nz'], config);
  await assert.rejects(read({ find: { regex: '界' } }), { code: 'DOCUMENT_TOO_LARGE' });
  assert.equal(events.length, 0);
  const result = await read({ lines: '1,3', find: { regex: 'a|z' } });
  assert.equal(result.groups[0].totalLines, 3);
  assert.deepEqual(result.lines.map(row => [row.group, row.number]), [[0, 1], [0, 3]]);
});

test('a zero-hit selection reports the visual-only pages inside its bounds', async () => {
  const read = document(['[page 1]', '[page 2]'], {
    units: { kind: 'page', total: 2, exact: true, spans: [
      { startLine: 1, endLine: 1, unit: 1 }, { startLine: 2, endLine: 2, unit: 2 },
    ] },
    alerts: [1,2].map(index => ({ code: 'PDF_NO_NATIVE_TEXT', severity: 'warning',
      message: 'No text', unit: {kind: 'page', index} })),
  });
  const result = await read({ lines: '2', find: { regex: 'name' } });
  const text = renderView(result);
  assert.match(text, /No matches/u);
  assert.match(text, /pages="2"/u);
  assert.doesNotMatch(text, /pages="1/u);
  const empty = await read({ lines: '9-', find: { regex: 'name' } });
  assert.match(renderView(empty), /No selected lines/u);
});

test('window byte caps include every header, UTF-8 body and the full replay arguments', async () => {
  const config = resolveConfig({ readMaxBytes: 600 });
  const rows = Array.from({ length: 26 }, (_, n) => (n % 2 ? 'x' : 'y') + '🔎'.repeat(28));
  const args = { lines: '1-13,15-', find: { regex: 'x|y' }, context: 3, limit: 25 };
  const expected = rows.filter((_, i) => i !== 13);
  for (const read of [file([rows.join('\n')], config).read, a => document(rows)(a, config)]) {
    const all = await complete(read, args);
    assert.deepEqual(all.map(l => l.text), expected);
    const result = await read(args);
    assert.equal(result.window.stop, 'cap');
    assert.ok(result.window.next);
    await assert.rejects(read({ ...result.window.next, find: { regex: 'x' } }), { code: 'INVALID_ARGS' });
  }
});

test('one-row budgets replay overlapping context with exact roles on both resource kinds', async () => {
  const rows = ['yes','no','no','yes','no','yes','no','no','no','yes','no'];
  const plan = { lines: '1-2,4-7,9-', find: { regex: '^yes$' }, context: 1 };
  const expected = [1,-2,4,-5,6,-7,-9,10,-11];
  for (const read of [file([rows.join('\n')]).read, document(rows)]) {
    for (const limit of [1,2,3,7]) {
      const delivered = await complete(read, { ...plan, limit });
      assert.deepEqual(delivered.map(l => l.role === 'hit' ? l.number : -l.number), expected);
    }
  }
});

test('synthetic selection agrees with an independent set-union oracle at arbitrary resume boundaries', async () => {
  let seed = 7;
  const roll = n => ((seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0) >>> 8) % n;
  for (let trial = 0; trial < 120; trial++) {
    const lines = Array.from({ length: 25 }, () => roll(4) === 1 ? 'match' : 'miss');
    const context = roll(6);
    const plan = planView({ lines: '1-8,10-16,18-', find: { regex: '^match$' }, context }, caps);
    const roles = new Map();
    for (const { start, end } of plan.lines) {
      const last = Math.min(lines.length, end);
      for (let n = start; n <= last; n++) if (lines[n-1] === 'match') {
        for (let j = Math.max(start, n-context); j <= Math.min(last, n+context); j++) roles.set(j, lines[j-1] === 'match' ? 'hit' : 'context');
      }
    }
    const from = 1 + roll(lines.length);
    const expected = [...roles].filter(([n]) => n >= from).sort(([a],[b]) => a-b);
    for (const leaf of [
      { kind: 'document', reading: reading(lines), totalLines: lines.length },
      { kind: 'file', stream: lines.map((text, i) => ({ text, number: i+1 })) },
    ]) {
      const actual = [];
      for await (const row of project(leaf, plan, from, 30, signal)) actual.push([row.number, row.role]);
      assert.deepEqual(actual, expected);
    }
  }
});

test('view chrome preserves source repetitions and separates actual gaps from unit boundaries', async () => {
  const rows = ['legend', '[Sheet 1/2 "A"]', 'echo', 'echo', 'echo', '[Sheet 2/2 "B"]', 'echo'];
  const read = document(rows, {
    lineMarkers: new Map([[2, 'sheet'], [6, 'sheet']]),
    units: { kind: 'sheet', total: 2, exact: false, spans: [
      { startLine: 2, endLine: 5, unit: 1, label: 'A' }, { startLine: 6, endLine: 7, unit: 2, label: 'B' },
    ] },
  });
  const full = renderView(await read({ lines: '1-7' }));
  assert.equal(full.match(/docio:\/\//gu).length, 1);
  assert.doesNotMatch(full, /\(Source |End of selection|\(…\)|\(sheet \d/u);
  assert.deepEqual(full.split('\n').filter(line => /^\d+: /u.test(line)), rows.map((s, i) => (i + 1) + ': ' + s));
  const sparse = renderView(await read({ lines: '3,5,7' }));
  assert.equal(sparse.match(/\(sheet 1 "A"\)/gu).length, 1);
  assert.match(sparse, /3: echo\n--\n5: echo\n\(sheet 2 "B"\)\n7: echo/u);
  const { read: plain } = file(['echo\necho\n(+1 diagnostic: diagnostics.json)\n']);
  assert.match(renderView(await plain({ lines: '1-3' })), /1: echo\n2: echo\n3: \(\+1 diagnostic/u);
  const joined = renderView(await plain({ find: { regex: 'echo\\necho' } }));
  assert.match(joined, /\(Match spans 1-2\)/u);
  assert.doesNotMatch(joined, /Hits 1-2,/u);
});

test('presentation search skips only the typed furniture prefix and preserves a closing text bracket', async () => {
  const read = document(['[footer] Topic [2]', '[footer] Topic [2]', 'Topic [2]'], {
    searchContext: { blocks: [
      { startLine: 1, endLine: 1, sourceFurniture: { role: 'footer' }, contentLayer: 'furniture' },
      { startLine: 2, endLine: 2, contentLayer: 'body' },
    ] },
  });
  const match = await read({ find: { regex: '^Topic \\[2\\]$' } });
  assert.deepEqual(match.lines.map(row => row.number), [1, 3]);
  assert.equal(match.lines[0].text, '[footer] Topic [2]');
  const label = await read({ find: 'footer' });
  assert.deepEqual(label.lines.map(row => row.number), [2]);
});


test('grouped disclosure learns only delivered notices, keeps line roles and expires with the session', () => {
  const tracker = new SessionDisclosureTracker();
  const diagnostic = '(+2 diagnostics: issues.txt)';
  const story = '(Note: 1 story is outside the body reading (1 reading character); see index.txt)';
  const keys = [diagnostic, story].flatMap(line => deliveredNoticeKeys('reading.txt', line, 512));
  const memory = { session: { header: { id: 'notices' } } };
  const content = [{ type: 'text', text: 'reading' }];
  const record = {
    mount: 'a.doc', version: 1, digest: deliveryDigest(content),
    notices: [{ route: 'reading.txt', keys }],
    rows: [{ route: 'reading.txt', spans: [[1, 1], [2, 2], [4, 4]], last: 4 }],
  };
  const pending = { agent: memory, record };
  const plan = (agent, version = 1) => tracker.planDisclosure(agent, 'a.doc', version, 'reading.txt',
    { isDocumentReading: true });
  const seen = (agent, line, version = 1, route = 'reading.txt') => !!plan(agent, version).seenNotice?.(route, line);
  tracker.commitDelivered(undefined, 'ignored', {}, { content }, pending);
  tracker.commitDelivered(undefined, 'error', undefined, { isError: true, content }, pending);
  assert.equal(seen(memory, diagnostic), false);
  // A rewritten response keeps the meta but loses the content it described.
  tracker.commitDelivered(undefined, 'rewritten', undefined, { content: [{ type: 'text', text: 'redacted' }] }, pending);
  assert.equal(seen(memory, diagnostic), false);
  tracker.commitDelivered(undefined, 'ok', undefined, { content, meta: { docio: { disclosure: record } } }, pending);
  const replay = { session: {
    deriveMessages: () => [{ role: 'tool', toolCallId: 'call-1', content }],
    snapshotEvents: () => [{ type: 'tool/result',
      data: { message: { toolCallId: 'call-1' }, meta: { docio: { disclosure: record } } } }],
  } };
  for (const agent of [memory, replay]) {
    assert.equal(plan(agent).header, true);
    assert.equal(plan(agent).explore, true);
    assert.equal(plan(agent).notes, true);
    assert.equal(plan(agent).coveredLines('reading.txt', 2, 2), true);
    assert.equal(plan(agent).coveredLines('reading.txt', 3, 3), false);
    for (const notice of [diagnostic, story]) {
      assert.ok(seen(agent, notice));
      assert.ok(!seen(agent, notice, 2));
    }
    assert.ok(!seen(agent, story, 1, 'review/reading.txt'));
    assert.ok(!seen(agent, '(+3 diagnostics: issues.txt)'));
    assert.ok(!seen(agent, '(+2 diagnostics: pages/1/diagnostics.json)'));
    assert.ok(!seen(agent, '(+1 more note, 2 diagnostics: issues.txt)'));
  }
  // A tampered delivery digest declines the record; a navigation record carries no body spans.
  const tampered = { session: {
    deriveMessages: () => [{ role: 'tool', toolCallId: 'call-1', content: [{ type: 'text', text: 'tampered' }] }],
    snapshotEvents: () => [{ type: 'tool/result',
      data: { message: { toolCallId: 'call-1' }, meta: { docio: { disclosure: record } } } }],
  } };
  assert.ok(!seen(tampered, diagnostic));
  const navigation = { ...record, rows: undefined };
  const nav = { session: {
    deriveMessages: () => [{ role: 'tool', toolCallId: 'call-1', content }],
    snapshotEvents: () => [{ type: 'tool/result',
      data: { message: { toolCallId: 'call-1' }, meta: { docio: { disclosure: navigation } } } }],
  } };
  assert.equal(plan(nav).coveredLines('reading.txt', 1, 1), false);
  tracker.resetSession(memory);
  assert.ok(!seen(memory, diagnostic));
});

test('grouped replay keeps exact per-resource spans and ignores navigation snippets', () => {
  const tracker = new SessionDisclosureTracker();
  const a = 'pages/1/reading.txt', b = 'pages/2/reading.txt';
  const content = [{ type: 'text', text: 'grouped reading' }];
  const record = {
    mount: 'a.pdf', version: 1, digest: deliveryDigest(content),
    rows: [{ route: a, spans: [[1, 1], [3, 3]], last: 3 }, { route: b, spans: [[2, 2]], last: 2 }],
  };
  const memory = { session: { header: { id: 'mem' } } };
  tracker.commitDelivered(undefined, 'first', undefined, { content }, { agent: memory, record });
  const replay = { session: {
    deriveMessages: () => [{ role: 'tool', toolCallId: 'call-1', content }],
    snapshotEvents: () => [{ type: 'tool/result',
      data: { message: { toolCallId: 'call-1' }, meta: { docio: { disclosure: record } } } }],
  } };
  const seen = (agent, route, n) => tracker.planDisclosure(agent, 'a.pdf', 1, route, {
    isDocumentReading: true,
  }).coveredLines(route, n, n);
  for (const agent of [memory, replay]) {
    assert.ok(seen(agent, a, 1) && seen(agent, a, 3) && !seen(agent, a, 2));
    assert.ok(!seen(agent, b, 1) && seen(agent, b, 2) && !seen(agent, b, 3));
  }
  const nav = { session: {
    deriveMessages: () => [{ role: 'tool', toolCallId: 'call-1', content }],
    snapshotEvents: () => [{ type: 'tool/result',
      data: { message: { toolCallId: 'call-1' }, meta: { docio: { disclosure: { ...record, rows: undefined } } } } }],
  } };
  assert.equal(seen(nav, a, 1), false);
});

test('replayed context is not body, and visible intervals and navigation are isolated by source and visibility', () => {
  const tracker = new SessionDisclosureTracker();
  const content = [{ type: 'text', text: 'sheet' }];
  const route = 'hidden/sheets/1/reading.txt';
  const record = {
    mount: 'sheet.xlsx', version: 1, digest: deliveryDigest(content),
    notices: [{ route, keys: deliveredNoticeKeys(route, '(Explore: index.txt)', 512) }],
    rows: [{ route, spans: [[9, 9]], last: 9 }],
  };
  const messages = [{ role: 'tool', toolCallId: 'call-1', content }];
  const events = [{ type: 'tool/result',
    data: { message: { toolCallId: 'call-1' }, meta: { docio: { disclosure: record } } } }];
  const agent = { session: { deriveMessages: () => messages, snapshotEvents: () => events } };
  const plan = () => tracker.planDisclosure(agent, 'sheet.xlsx', 1, route, { isDocumentReading: false });
  const now = plan();
  assert.ok(!now.coveredLines(route, 1, 1) && !now.coveredLines(route, 3, 4));
  assert.ok(now.coveredLines(route, 9, 9));
  assert.ok(now.seenNotice(route, '(Explore: index.txt)'));
  for (const leaf of ['sheets/1/reading.txt', 'all/sheets/1/reading.txt', 'recalculated/hidden/sheets/1/reading.txt']) {
    assert.equal(now.seenNotice(leaf, '(Explore: index.txt)'), false);
    assert.equal(now.coveredLines(leaf, 9, 9), false);
  }
  messages.push({ role: 'tool', toolCallId: 'call-2', content });
  events.push({ type: 'tool/result', data: { message: { toolCallId: 'call-2' },
    meta: { docio: { disclosure: { ...record, rows: [{ route, spans: [[9, 10]], last: 10 }] } } } } });
  assert.ok(plan().coveredLines(route, 9, 10));
  assert.equal(now.coveredLines(route, 9, 10), false);
});
