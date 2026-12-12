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
  const access = {
    source,
    async freeze() { return { ...frozen }; },
    async read(_target, offset, limit) {
      return { ...frozen, offset, references: [], lines: lines.slice(offset - 1, offset - 1 + limit)
        .map((text, index) => ({ text, number: index + offset })) };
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

function file(chunks, config = caps, changed = false) {
  const events = [];
  const target = { targetKey: 'id', displayPath: '/notes' };
  let stats = 0;
  const ctx = {
    emit(name, _target, event) { events.push([name, event]); },
    fs: {
      resolve: async () => target,
      processPath: () => '/notes',
      stat: async () => ({ type: 'file', version: changed && stats++ ? 'v2' : 'v1' }),
      async streamText() { return (async function* () { yield* chunks; })(); },
      async readText() { assert.fail('unknown-size text must be streamed'); },
    },
  };
  const read = async (args, abort = signal) => {
    const view = planView(args, config);
    return withTextResource(ctx, { signal: abort }, '/notes', view, config, args.offset, async resources => {
      const value = await planViewWindow(resources, view, { ...args, caps: config, signal: abort });
      assertDocioRead(value);
      assert.ok(Buffer.byteLength(renderView(value)) <= config.readMaxBytes);
      return value;
    });
  };
  return { events, read };
}

async function complete(read, initial) {
  const lines = [];
  const visited = new Set();
  let args = initial;
  do {
    const result = await read(args);
    const shown = result.groups.flatMap(g => g.lines);
    assert.ok(shown.length <= (args.limit ?? caps.readLimit));
    lines.push(...shown);
    args = result.window.next;
    if (args) {
      assert.ok(!visited.has(args.resume));
      visited.add(args.resume);
      assert.ok(visited.size < 1000);
      assert.deepEqual(args, JSON.parse(renderView(result).match(/Next: (\{.*\})\)\n<\/content>$/u)[1]));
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
    { offset: 1, lines: '3' }, { regex: '(?=a)' }, { regex: '(a)\\1' }, { regex: '' }, { pattern: 'x', regex: 'a' },
    { context: 1 }, { pattern: 'a', after: -1 }, { view: 'outline', before: 1 }, { pages: '1,2', offset: 3 },
    { sheet: [], range: 'A1' }, { sheet: ['a', 'b'], range: 'A1:XFD1000' }, { resume: 'bad' },
  ]) assert.throws(() => planView(args, caps), { code: 'INVALID_ARGS' });
});

test('literal matches cover their whole original span and cannot borrow lines outside the selection', async () => {
  const read = document(['before', 'mid alpha', 'beta end', 'after', 'ignored']);
  const args = { pattern: 'alpha beta', context: 1, limit: 1 };
  const lines = await complete(read, args);
  assert.deepEqual(lines.map(l => [l.number, l.role]), [[1,'context'],[2,'hit'],[3,'hit'],[4,'context']]);
  assert.equal(lines[1].text, 'mid alpha');
  assert.equal(lines[2].matchStart, 2);
  assert.equal(lines[2].matchEnd, 3);
  assert.deepEqual(await complete(read, { ...args, lines: '1-2,4' }), []);
  assert.deepEqual(await complete(read, { regex: 'alpha beta' }), []);
});

test('unit boundaries constrain expansion, while regex anchors act on individual semantic segments', async () => {
  const read = document(['abc', 'Test', 'other', 'Test', 'end'], {
    units: { kind: 'page', total: 2, exact: true, spans: [
      { startLine: 1, endLine: 2, unit: 1 }, { startLine: 3, endLine: 5, unit: 2 },
    ] },
  });
  const lines = await complete(read, { regex: '(?i)^test$', lines: '1-3,5', context: 4, limit: 1 });
  assert.deepEqual(lines.map(l => l.number), [1, 2]);
  assert.ok(lines.every(l => l.unit.index === 1));
  assert.deepEqual(await complete(read, { regex: 'test' }), []);
});

test('native stream counts all CRLF lines across chunks, preserves empty lines and guards file observations', async () => {
  const { events, read } = file(['a\r','\n\r','\n','b\n','tail']);
  const rows = await complete(read, { limit: 1 });
  assert.deepEqual(rows.map(l => l.text), ['a', '', 'b', 'tail']);
  assert.equal(events.length, 4);
  assert.ok(events.every(([key, event]) => key === 'fs/observed' && event.version === 'v1'));
  const invalidated = file(['abc'], caps, true);
  await assert.rejects(invalidated.read({}), { code: 'DOCUMENT_SOURCE_CHANGED' });
  assert.equal(invalidated.events.length, 0);
  await assert.rejects(read({ offset: 5 }), { code: 'FS_NOT_FOUND' });
  await assert.rejects(read({}, AbortSignal.abort()), { name: 'AbortError' });
  assert.equal(events.length, 4);
});

test('a late plain-text match remains visible even beyond the maximum line preview', async () => {
  const { read } = file(['a'.repeat(20000), '🦆target', 'b'.repeat(200), '\nnext'], resolveConfig({readMaxLineLength: 30}));
  for (const args of [{ regex: 'target' }, { pattern: 'TARGET' }]) {
    const [hit] = await complete(read, args);
    assert.match(hit.text, /🦆target.*excerpt/u);
    assert.equal(hit.number, 1);
    assert.equal(hit.role, 'hit');
  }
});

test('context is independent of the response limit and exhausted pages never prefetch the next resource', async () => {
  const config = resolveConfig({ readLimit: 1, maxContextLines: 3 });
  assert.throws(() => planView({ pattern: 'x', before: 4 }, config), { code: 'INVALID_ARGS' });
  const { read } = file(['a\nb\nc\nx\n'], config);
  const all = await complete(read, { pattern: 'x', before: 3 });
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
  const view = planView({ pages: '1,3-' }, config);
  const resources = documentResources(access, view, undefined, config);
  const first = await planViewWindow(resources, view, { caps: config, signal });
  assert.deepEqual(requests, [1]);
  await planViewWindow(resources, view, { caps: config, signal, resume: first.window.next.resume });
  assert.deepEqual(requests, [1, 3]);
});

test('a selected input line over the search budget fails explicitly and unselected lines still count', async () => {
  const config = resolveConfig({ maxViewBytes: 256 });
  const { read, events } = file(['a\n', '界'.repeat(100), '\nz'], config);
  await assert.rejects(read({ regex: '界' }), { code: 'DOCUMENT_TOO_LARGE' });
  assert.equal(events.length, 0);
  const result = await read({ lines: '1,3', regex: 'a|z' });
  assert.equal(result.groups[0].totalLines, 3);
  assert.deepEqual(result.groups[0].lines.map(row => row.number), [1, 3]);
});

test('a zero-hit selection reports the visual-only pages inside its bounds', async () => {
  const read = document(['[page 1]', '[page 2]'], {
    units: { kind: 'page', total: 2, exact: true, spans: [
      { startLine: 1, endLine: 1, unit: 1 }, { startLine: 2, endLine: 2, unit: 2 },
    ] },
    alerts: [1,2].map(index => ({ code: 'PDF_NO_NATIVE_TEXT', severity: 'warning',
      message: 'No text', unit: {kind: 'page', index} })),
  });
  const result = await read({ lines: '2', regex: 'name' });
  const text = renderView(result);
  assert.match(text, /No matches/u);
  assert.match(text, /pages="2"/u);
  assert.doesNotMatch(text, /pages="1/u);
  const empty = await read({ lines: '9-', regex: 'name' });
  assert.match(renderView(empty), /No selected lines/u);
});

test('window byte caps include every header, UTF-8 body and the full replay arguments', async () => {
  const config = resolveConfig({ readMaxBytes: 600 });
  const rows = Array.from({ length: 26 }, (_, n) => (n % 2 ? 'x' : 'y') + '🔎'.repeat(28));
  const args = { lines: '1-13,15-', regex: 'x|y', context: 3, limit: 25 };
  const expected = rows.filter((_, i) => i !== 13);
  for (const read of [file([rows.join('\n')], config).read, a => document(rows)(a, config)]) {
    const all = await complete(read, args);
    assert.deepEqual(all.map(l => l.text), expected);
    const result = await read(args);
    assert.equal(result.window.stop, 'cap');
    assert.ok(result.window.next);
    await assert.rejects(read({ ...result.window.next, regex: 'x' }), { code: 'INVALID_ARGS' });
  }
});

test('one-row budgets replay overlapping context with exact roles on both resource kinds', async () => {
  const rows = ['yes','no','no','yes','no','yes','no','no','no','yes','no'];
  const plan = { lines: '1-2,4-7,9-', regex: '^yes$', context: 2, before: 1 };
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
    const before = roll(6), after = roll(6);
    const plan = planView({ lines: '1-8,10-16,18-', regex: '^match$', before, after }, caps);
    const roles = new Map();
    for (const { start, end } of plan.lines) {
      const last = Math.min(lines.length, end);
      for (let n = start; n <= last; n++) if (lines[n-1] === 'match') {
        for (let j = Math.max(start, n-before); j <= Math.min(last, n+after); j++) roles.set(j, lines[j-1] === 'match' ? 'hit' : 'context');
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

test('delivery and session replay keep exact per-resource spans and ignore navigation snippets', async () => {
  const tracker = new SessionDisclosureTracker();
  const a = 'pages/1/reading.txt', b = 'pages/2/reading.txt';
  const body = [
    '<path>/a.pdf</path>', '<type>file</type>', '<content>', '(pdf text view; root docio://a.pdf/versions/1)',
    '(Source file_path="docio://a.pdf/versions/1/' + a + '", page 1 of 2)', '1: first', '3: third',
    '(Source file_path="docio://a.pdf/versions/1/' + b + '", page 2 of 2)', '2: second', '</content>',
  ].join('\n');
  const blocks = [{ type: 'text', text: body }];
  const memory = { session: { header: { id: 'mem' } } };
  tracker.commitDelivered(undefined, 'first', undefined, false, blocks, { agent: memory, mount: 'a.pdf', version: 1, route: a,
    isDocumentReading: false, view: true });
  const replay = { session: { deriveMessages: () => [{ role: 'tool', content: blocks }] } };
  const seen = (agent, route, n) => tracker.planDisclosure(agent, 'a.pdf', 1, route, {
    isDocumentReading: true, sheetHeaderLines: { start: n, end: n },
  }).skipWideSheetHeader;
  for (const agent of [memory, replay]) {
    assert.ok(seen(agent, a, 1) && seen(agent, a, 3) && !seen(agent, a, 2));
    assert.ok(!seen(agent, b, 1) && seen(agent, b, 2) && !seen(agent, b, 3));
  }
  const nav = { session: { deriveMessages: () => [{ role: 'tool',
    content: [{ type: 'text', text: body.replace('text view;', 'regex "term" view;') }] }] } };
  assert.equal(seen(nav, a, 1), false);
});
