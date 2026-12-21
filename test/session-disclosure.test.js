import assert from 'node:assert/strict';
import test from 'node:test';
import { writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { renderView } from '../dist/presentation/view.js';
import { fixtureWorkbook } from '../scripts/fixture-workbook.mjs';
import { sessionHostHarness } from './host-document-fixture.js';
import { pdfDocumentBytes } from './pdf-native-fixture.js';

const createHost = t => sessionHostHarness(t, { prefix: 'docio-session-disclosure-' });

const hiddenHelp = 'query="docio://evolving.pdf/versions". Append /N to that URI to read version N';

test('session-level disclosure keeps the header and discloses Explore once from line 1, not from offsets, outline, or search', async t => {
  const { workspace, makeAgent, execute } = await createHost(t);
  const pdfPath = join(workspace, 'report.pdf');
  await writeFile(pdfPath, pdfDocumentBytes([
    ['Alpha Section', 'Line two on page one', 'Line three on page one'],
    ['Beta Section', 'Line two on page two', 'Line three on page two'],
    ['Gamma Section', 'Target phrase here', 'Tail line'],
  ]));

  const agent = makeAgent('session-offset-first');

  // An offset window supplies the Base header but does not consume Explore.
  const firstJump = await execute(agent, 'read', { query: 'report.pdf | lines 5-', limit: 2 });
  assert.equal(firstJump.res.isError, false, firstJump.text);
  assert.match(firstJump.text, /\(Base docio:\/\/report\.pdf\/versions\/1 · pdf\)/u);
  assert.doesNotMatch(firstJump.text, /\(Explore:/u);
  assert.equal(firstJump.res.value.groups[0].explore, undefined);
  assert.equal(firstJump.res.value.documentDisclosure, undefined);
  assert.equal(renderView(firstJump.res.value), firstJump.text);

  // The first delivered window that starts at line 1 discloses Explore; the
  // already delivered Base header stays compact.
  const rereadStart = await execute(agent, 'read', { query: 'report.pdf | lines 1-', limit: 2 });
  assert.equal(rereadStart.res.isError, false, rereadStart.text);
  assert.match(rereadStart.text, /\(Explore: index\.txt\)/u);
  assert.deepEqual(rereadStart.res.value.groups[0].explore.map(item => item.route), ['index.txt']);
  assert.equal(rereadStart.res.value.documentDisclosure, 'compact');
  assert.doesNotMatch(rereadStart.text, /\(Base /u);
  assert.deepEqual(rereadStart.res.value.window.next && Object.keys(rereadStart.res.value.window.next), ['resume']);
  assert.ok(rereadStart.text.includes('Next: ' + JSON.stringify(rereadStart.res.value.window.next)));
  assert.equal(renderView(rereadStart.res.value), rereadStart.text);

  // A second line-1 window is deduplicated within the session.
  const dedup = await execute(agent, 'read', { query: 'report.pdf | lines 1-', limit: 2 });
  assert.equal(dedup.res.isError, false, dedup.text);
  assert.doesNotMatch(dedup.text, /\(Explore:/u);
  assert.equal(dedup.res.value.groups[0].explore, undefined);
  assert.equal(dedup.res.value.documentDisclosure, 'compact');
  assert.doesNotMatch(dedup.text, /\(Base /u);

  const outline = await execute(agent, 'read', { query: 'docio://report.pdf | outline' });
  assert.equal(outline.res.isError, false, outline.text);
  assert.equal(outline.res.value.mode, 'outline');
  assert.equal(outline.res.value.documentDisclosure, 'compact');
  assert.match(outline.text, /\n1: \[page 1\] Alpha Section\n5: \[page 2\] Beta Section\n9: \[page 3\] Gamma Section\n/u);
  assert.doesNotMatch(outline.text, /\(Base |\(Explore:|\d+ pages/u);
  assert.equal(outline.res.value.groups[0].explore, undefined);

  const search = await execute(agent, 'read', { query: "docio://report.pdf | rg -Fi 'Target phrase'" });
  assert.equal(search.res.isError, false, search.text);
  assert.equal(search.res.value.mode, 'literal');
  assert.deepEqual(search.res.value.find, { text: 'Target phrase', before: 0, after: 0 });
  assert.equal(search.res.value.documentDisclosure, 'compact');
  assert.match(search.text, /\n11: Target phrase here\n/u);
  assert.doesNotMatch(search.text, /\(Base |\(Explore:|\d+ pages/u);
  assert.equal(search.res.value.groups[0].explore, undefined);

  // Neither outline nor search consumes or repeats the body Explore disclosure.
  const after = await execute(agent, 'read', { query: 'report.pdf | lines 1-', limit: 2 });
  assert.equal(after.res.isError, false, after.text);
  assert.doesNotMatch(after.text, /\(Explore:/u);
  assert.equal(after.res.value.groups[0].explore, undefined);
  assert.equal(after.res.value.documentDisclosure, 'compact');
  for (const result of [firstJump, rereadStart, dedup, outline, search, after]) {
    assert.equal(renderView(result.res.value), result.text);
  }
});

test('reading an outline or search first does not consume the first line-1 Explore disclosure', async t => {
  const { workspace, makeAgent, execute } = await createHost(t);
  await writeFile(join(workspace, 'book.pdf'), pdfDocumentBytes([
    ['Chapter One', 'Opening sentence'],
    ['Chapter Two', 'Second sentence'],
  ]));

  const agent = makeAgent('session-outline-first');

  const outline = await execute(agent, 'read', { query: 'book.pdf | outline' });
  assert.equal(outline.res.isError, false, outline.text);
  assert.match(outline.text, /\(Base docio:\/\/\S*book\.pdf\/versions\/1 · pdf · outline\)/u);
  assert.match(outline.text, /\n1: \[page 1\] Chapter One\n4: \[page 2\] Chapter Two\n/u);
  assert.doesNotMatch(outline.text, /\(Explore:/u);
  assert.equal(outline.res.value.groups[0].explore, undefined);
  assert.equal(outline.res.value.documentDisclosure, undefined);

  const body = await execute(agent, 'read', { query: 'book.pdf | lines 1-', limit: 3 });
  assert.equal(body.res.isError, false, body.text);
  assert.match(body.text, /\(Explore: index\.txt\)/u);
  assert.deepEqual(body.res.value.groups[0].explore.map(item => item.route), ['index.txt']);
  assert.equal(body.res.value.documentDisclosure, 'compact');
  assert.doesNotMatch(body.text, /\(Base /u);
  assert.equal(body.res.value.window.stop, 'limit');
  assert.deepEqual(body.res.value.window.next && Object.keys(body.res.value.window.next), ['resume']);
  assert.ok(body.text.includes('Next: ' + JSON.stringify(body.res.value.window.next)));
  assert.match(body.text, /\n1: \[page 1\]\n2: Chapter One\n3: Opening sentence\n/u);

  const bodyAgain = await execute(agent, 'read', { query: 'book.pdf | lines 1-', limit: 3 });
  assert.equal(bodyAgain.res.isError, false, bodyAgain.text);
  assert.doesNotMatch(bodyAgain.text, /\(Explore:/u);
  assert.equal(bodyAgain.res.value.groups[0].explore, undefined);
  assert.equal(bodyAgain.res.value.documentDisclosure, 'compact');

  const resumed = await execute(agent, 'read', { resume: body.res.value.window.next.resume });
  assert.equal(resumed.res.isError, false, resumed.text);
  assert.match(resumed.text, /\n4: \[page 2\]\n5: Chapter Two\n6: Second sentence\n/u);
  assert.equal(resumed.res.value.window.next, null);
  assert.doesNotMatch(resumed.text, /\(Explore:/u);
  assert.equal(resumed.res.value.documentDisclosure, 'compact');

  // A fresh session searching first still gets Explore on its own first line-1 read.
  const searcher = makeAgent('session-search-first');
  const search = await execute(searcher, 'read', { query: "book.pdf | rg -Fi 'Second sentence'" });
  assert.equal(search.res.isError, false, search.text);
  assert.match(search.text, /\(Base docio:\/\/\S*book\.pdf\/versions\/1 · pdf · literal "Second sentence"\)/u);
  assert.doesNotMatch(search.text, /\(Explore:/u);
  const searchBody = await execute(searcher, 'read', { query: 'book.pdf | lines 1-', limit: 3 });
  assert.equal(searchBody.res.isError, false, searchBody.text);
  assert.match(searchBody.text, /\(Explore: index\.txt\)/u);
  assert.deepEqual(searchBody.res.value.groups[0].explore.map(item => item.route), ['index.txt']);
  assert.equal(searchBody.res.value.documentDisclosure, 'compact');
});

test('multi-agent and distinct sessions isolate disclosure state independently', async t => {
  const { workspace, makeAgent, execute } = await createHost(t);
  await writeFile(join(workspace, 'shared.xlsx'), fixtureWorkbook([
    { name: 'Summary', rows: [{ cells: ['Total', 10] }] },
    { name: 'Hidden', state: 'hidden', rows: [{ cells: ['Secret'] }] },
  ]));

  const parent = makeAgent('session-parent');
  const child = makeAgent('session-subagent', parent);

  const parentFirst = await execute(parent, 'read', { query: 'shared.xlsx' });
  assert.equal(parentFirst.res.isError, false, parentFirst.text);
  assert.match(parentFirst.text, /\(Base docio:\/\/shared\.xlsx\/versions\/1 · xlsx\)/u);
  assert.match(parentFirst.text, /2 sheets/u);
  assert.match(parentFirst.text, /\(Explore: index\.txt \[1 unread\/hidden\]\)/u);
  assert.deepEqual(parentFirst.res.value.groups[0].explore.map(item => item.route), ['index.txt']);
  assert.equal(parentFirst.res.value.documentDisclosure, undefined);

  const parentSecond = await execute(parent, 'read', { query: 'shared.xlsx' });
  assert.equal(parentSecond.res.isError, false, parentSecond.text);
  assert.equal(parentSecond.res.value.documentDisclosure, 'compact');
  assert.doesNotMatch(parentSecond.text, /\(Base |\(Explore:/u);
  assert.equal(parentSecond.res.value.groups[0].explore, undefined);

  const childFirst = await execute(child, 'read', { query: 'shared.xlsx' });
  assert.equal(childFirst.res.isError, false, childFirst.text);
  assert.match(childFirst.text, /2 sheets/u);
  assert.match(childFirst.text, /\(Explore: index\.txt \[1 unread\/hidden\]\)/u);
  assert.deepEqual(childFirst.res.value.groups[0].explore.map(item => item.route), ['index.txt']);

  const childSecond = await execute(child, 'read', { query: 'shared.xlsx' });
  assert.equal(childSecond.res.isError, false, childSecond.text);
  assert.equal(childSecond.res.value.documentDisclosure, 'compact');
  assert.doesNotMatch(childSecond.text, /\(Base |\(Explore:/u);
  assert.equal(childSecond.res.value.groups[0].explore, undefined);
});

test('context compaction refreshes disclosure state only for the compacted session', async t => {
  const { ctx, workspace, makeAgent, execute } = await createHost(t);
  await writeFile(join(workspace, 'deck.pdf'), pdfDocumentBytes([
    ['Slide One', 'Body one'],
    ['Slide Two', 'Body two'],
  ]));

  const agentA = makeAgent('session-compact-a');
  const agentB = makeAgent('session-compact-b');

  const aFirst = await execute(agentA, 'read', { query: 'deck.pdf', limit: 2 });
  assert.equal(aFirst.res.isError, false, aFirst.text);
  assert.match(aFirst.text, /\(Explore: index\.txt\)/u);
  const bFirst = await execute(agentB, 'read', { query: 'deck.pdf', limit: 2 });
  assert.equal(bFirst.res.isError, false, bFirst.text);
  assert.match(bFirst.text, /\(Explore: index\.txt\)/u);

  const aCompactBefore = await execute(agentA, 'read', { query: 'deck.pdf | lines 1-', limit: 2 });
  assert.equal(aCompactBefore.res.isError, false, aCompactBefore.text);
  assert.doesNotMatch(aCompactBefore.text, /\(Explore:/u);
  assert.equal(aCompactBefore.res.value.documentDisclosure, 'compact');

  ctx.emit('session/event', agentA.session, { type: 'compaction/end', seq: 10, time: Date.now(), data: {} });

  const aAfterCompaction = await execute(agentA, 'read', { query: 'deck.pdf | lines 1-', limit: 2 });
  assert.equal(aAfterCompaction.res.isError, false, aAfterCompaction.text);
  assert.match(aAfterCompaction.text, /\(Base docio:\/\/.*deck\.pdf\/versions\/1 · pdf\)/u);
  assert.match(aAfterCompaction.text, /\(Explore: index\.txt\)/u);
  assert.deepEqual(aAfterCompaction.res.value.groups[0].explore.map(item => item.route), ['index.txt']);
  assert.equal(aAfterCompaction.res.value.documentDisclosure, undefined);

  const bUnaffected = await execute(agentB, 'read', { query: 'deck.pdf | lines 1-', limit: 2 });
  assert.equal(bUnaffected.res.isError, false, bUnaffected.text);
  assert.doesNotMatch(bUnaffected.text, /\(pdf document|\(Explore:/u);
  assert.equal(bUnaffected.res.value.groups[0].explore, undefined);
  assert.equal(bUnaffected.res.value.documentDisclosure, 'compact');

  const aDeduplicatedAgain = await execute(agentA, 'read', { query: 'deck.pdf | lines 1-', limit: 2 });
  assert.equal(aDeduplicatedAgain.res.isError, false, aDeduplicatedAgain.text);
  assert.doesNotMatch(aDeduplicatedAgain.text, /\(Explore:/u);
  assert.equal(aDeduplicatedAgain.res.value.documentDisclosure, 'compact');

  ctx.emit('session/event', agentA.session, {
    type: 'user/message',
    seq: 11,
    time: Date.now(),
    surfaceOp: { op: 'replace', startSeq: 1, endSeq: 9 },
    data: {},
  });

  const aAfterSurfaceReplace = await execute(agentA, 'read', { query: 'deck.pdf | lines 1-', limit: 2 });
  assert.equal(aAfterSurfaceReplace.res.isError, false, aAfterSurfaceReplace.text);
  assert.match(aAfterSurfaceReplace.text, /\(Explore: index\.txt\)/u);

  ctx.emit('agent/created', { agent: agentB, source: 'compact' });
  const bAfterRestartCompact = await execute(agentB, 'read', { query: 'deck.pdf | lines 1-', limit: 2 });
  assert.equal(bAfterRestartCompact.res.isError, false, bAfterRestartCompact.text);
  assert.match(bAfterRestartCompact.text, /\(Explore: index\.txt\)/u);
});

test('document version update re-discloses, while reading sub-leaves or empty windows does not prematurely consume disclosure', async t => {
  const { workspace, makeAgent, execute } = await createHost(t);
  const filePath = join(workspace, 'evolving.pdf');
  await writeFile(filePath, pdfDocumentBytes([['V1 Page 1'], ['V1 Page 2']]));

  const agent = makeAgent('session-subleaf-version');

  // A selection beyond the source is a legal empty window, not a failed call.
  // It delivers the Base header but must not consume Explore.
  const empty = await execute(agent, 'read', { query: 'evolving.pdf | lines 999-' });
  assert.equal(empty.res.isError, false, empty.text);
  assert.equal(empty.res.value.groups[0].outside, true);
  assert.match(empty.text, /\(Base docio:\/\/evolving\.pdf\/versions\/1 · pdf\)/u);
  assert.match(empty.text, /\(No selected lines, 4 source lines\)/u);
  assert.doesNotMatch(empty.text, /\(Explore:/u);

  const leafFirst = await execute(agent, 'read', { query: 'evolving.pdf | pages 1' });
  assert.equal(leafFirst.res.isError, false, leafFirst.text);
  assert.match(leafFirst.text, /\(Base docio:\/\/evolving\.pdf\/versions\/1 · pdf pages\/1\)/u);
  assert.doesNotMatch(leafFirst.text, /\(Explore:/u);
  assert.equal(leafFirst.res.value.groups[0].explore, undefined);

  // The header was already delivered by the empty window; Explore was not.
  const rootFirst = await execute(agent, 'read', { query: 'evolving.pdf', limit: 2 });
  assert.equal(rootFirst.res.isError, false, rootFirst.text);
  assert.equal(rootFirst.res.value.documentDisclosure, 'compact');
  assert.doesNotMatch(rootFirst.text, /\(Base /u);
  assert.match(rootFirst.text, /\(Explore: index\.txt\)/u);
  assert.deepEqual(rootFirst.res.value.groups[0].explore.map(item => item.route), ['index.txt']);
  assert.equal(rootFirst.res.value.source.version, 1);

  const rootSecond = await execute(agent, 'read', { query: 'evolving.pdf | lines 3-', limit: 2 });
  assert.equal(rootSecond.res.isError, false, rootSecond.text);
  assert.doesNotMatch(rootSecond.text, /\(Explore:/u);
  assert.equal(rootSecond.res.value.groups[0].explore, undefined);
  assert.equal(rootSecond.res.value.documentDisclosure, 'compact');

  await writeFile(filePath, pdfDocumentBytes([['V2 Page 1'], ['V2 Page 2'], ['V2 Page 3']]));
  const v2First = await execute(agent, 'read', { query: 'evolving.pdf', limit: 2 });
  assert.equal(v2First.res.isError, false, v2First.text);
  assert.match(v2First.text, /The document content has changed/u);
  assert.ok(v2First.text.includes(hiddenHelp));
  assert.match(v2First.text, /\(Base docio:\/\/evolving\.pdf\/versions\/2 · pdf\)/u);
  assert.match(v2First.text, /\(Explore: index\.txt\)/u);
  assert.equal(v2First.res.value.sourceChanged, true);
  assert.equal(v2First.res.value.versionHistoryHelp, true);
  assert.equal(v2First.res.value.documentDisclosure, undefined);

  const v2Second = await execute(agent, 'read', { query: 'evolving.pdf | lines 3-', limit: 2 });
  assert.equal(v2Second.res.isError, false, v2Second.text);
  assert.doesNotMatch(v2Second.text, /3 pages|\(Explore:|The document content has changed/u);
  assert.equal(v2Second.res.value.sourceChanged, undefined);
  assert.equal(v2Second.res.value.versionHistoryHelp, undefined);
  assert.equal(v2Second.res.value.groups[0].explore, undefined);
  assert.equal(v2Second.res.value.documentDisclosure, 'compact');
});

test('document notes are disclosed on the first offset read, omitted on re-read, and restored after compaction', async t => {
  const { ctx, workspace, makeAgent, execute } = await createHost(t);
  await writeFile(join(workspace, 'scan.pdf'), pdfDocumentBytes([
    ['Page one text', 'Line two', 'Line three'],
    [],
    ['Page three text'],
  ]));

  const agent = makeAgent('session-doc-notes');

  // Offset > 1: the window covers the visual-only page 2, so the located
  // document note is disclosed along with the Base header, but Explore is not.
  const first = await execute(agent, 'read', { query: 'scan.pdf | lines 5-', limit: 2 });
  assert.equal(first.res.isError, false, first.text);
  assert.match(first.text, /\(Base docio:\/\/scan\.pdf\/versions\/1 · pdf\)/u);
  assert.match(first.text, /No extractable text on page 2 \(1 of 3\) - read_image\(query="… \| pages 2"\)/u);
  assert.doesNotMatch(first.text, /without text layer|scan\/no-text|\(Explore:/u);
  assert.equal(first.res.value.groups[0].explore, undefined);
  assert.equal(first.res.value.documentDisclosure, undefined);

  // Re-read starting at line 1: Explore is delivered once, the note stays suppressed.
  const whole = await execute(agent, 'read', { query: 'scan.pdf | lines 1-', limit: 8 });
  assert.equal(whole.res.isError, false, whole.text);
  assert.equal(whole.res.value.documentDisclosure, 'compact');
  assert.doesNotMatch(whole.text, /\(Base |No extractable text/u);
  assert.match(whole.text, /\(Explore: index\.txt\)/u);
  assert.deepEqual(whole.res.value.groups[0].explore.map(item => item.route), ['index.txt']);
  assert.match(whole.text, /\n5: \[page 2\]\n6: \[visual-only page\]\n/u);

  const wholeAgain = await execute(agent, 'read', { query: 'scan.pdf | lines 1-', limit: 8 });
  assert.equal(wholeAgain.res.isError, false, wholeAgain.text);
  assert.doesNotMatch(wholeAgain.text, /\(Base |\(Explore:|No extractable text/u);
  assert.equal(wholeAgain.res.value.groups[0].explore, undefined);
  assert.equal(wholeAgain.res.value.documentDisclosure, 'compact');

  ctx.emit('session/event', agent.session, { type: 'compaction/summary', seq: 4, time: Date.now(), data: {} });

  const afterCompact = await execute(agent, 'read', { query: 'scan.pdf | lines 1-', limit: 8 });
  assert.equal(afterCompact.res.isError, false, afterCompact.text);
  assert.match(afterCompact.text, /\(Base docio:\/\/scan\.pdf\/versions\/1 · pdf\)/u);
  assert.match(afterCompact.text, /\(Explore: index\.txt\)/u);
  assert.match(afterCompact.text, /No extractable text on page 2 \(1 of 3\)/u);
  assert.equal(afterCompact.res.value.documentDisclosure, undefined);
});
