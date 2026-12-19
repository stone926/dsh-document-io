import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { lstat, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { openCfb } from '../dist/cfb/cfb-file.js';
import { prepareDocBookmarks } from '../dist/doc/doc-bookmarks.js';
import { readDocPieces } from '../dist/doc/doc-binary-pieces.js';
import { readBookmarkTables } from '../dist/doc/doc-bookmark-tables.js';
import { readDocFields } from '../dist/doc/doc-fields.js';
import { applyDocFieldVisibility } from '../dist/doc/doc-styles.js';
import { docBookmarkFixture } from './doc-bookmark-fixture.js';
import { docCachedPictureFixture, docEqFieldFixture, docPicfPngFixture, docSprm } from './doc-fields-fixture.js';

const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');

async function temporary(t, fixture) {
  const directory = await mkdtemp(join(tmpdir(), 'docio-bookmark-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const source = join(directory, 'source.doc');
  await writeFile(source, fixture.bytes);
  return { source, output: join(directory, 'output.doc'), directory };
}

function freshFields(fixture, expectedAdmission = 'accepted', expectedText = '\\mathrm{x}') {
  const { bytes, word, table } = fixture;
  const cfb = openCfb(bytes);
  try {
    const parsed = readDocPieces(word, table);
    const fields = readDocFields(cfb, word, table, parsed).entries;
    const visibility = applyDocFieldVisibility(word, table, parsed, fields);
    assert.deepEqual(visibility, []);
    assert.ok(fields.length);
    for (const field of fields) {
      assert.equal(field.currentViewAdmission, expectedAdmission);
      if (!field.sourceKind) assert.equal(field.equation?.text, expectedText);
      field.originalSha256 = sha256(bytes);
      field.sourceId = 'field-' + field.beginCp;
    }
    return fields;
  } finally {
    cfb.close();
  }
}

function bytesOf(cfb, name) {
  const stream = cfb.stream(name);
  assert.ok(stream);
  return stream.read(0, stream.size);
}

for (const [sectors, tableSize, expected] of [
  [128, 4097, [0, 0, 0]],
  [128, 4096, [1, 1, 0]],
  [109 * 128, 4096, [1, 1, 1]],
  [(109 + 127) * 128, 4096, [1, 1, 1]],
]) {
  test(`DOC bookmark append verifies all streams with ${sectors} original sectors and a ${tableSize}-byte table`, async t => {
    const fixture = docBookmarkFixture({ sectors, tableSize, existingBookmark: true });
    const { source, output } = await temporary(t, fixture);
    const fields = freshFields(fixture);
    const result = await prepareDocBookmarks(source, output, fields);
    assert.equal(result.status, 'prepared', JSON.stringify(result.diagnostics));
    const { appendedSectors, appendedFatSectors, appendedDifatSectors } = result.allocation;
    assert.deepEqual([appendedSectors, appendedFatSectors, appendedDifatSectors], expected);
    assert.deepEqual(await readFile(source), fixture.bytes);
    const prepared = await readFile(output);
    assert.equal(result.preparedSha256, sha256(prepared));
    assert.equal(prepared.length, fixture.bytes.length + 512 * expected.reduce((total, extra) => total + extra));
    const cfb = openCfb(prepared, { mode: 'append-proof' });
    try {
      const table = bytesOf(cfb, '0Table'), word = bytesOf(cfb, 'WordDocument');
      assert.deepEqual(table.subarray(0, fixture.table.length), fixture.table);
      assert.deepEqual(bytesOf(cfb, 'Extra'), fixture.extra);
      assert.deepEqual(bytesOf(cfb, 'ObjectPool/_700/Equation Native'), fixture.native);
      const fibOffset = 154 + 21 * 8;
      assert.deepEqual(word.subarray(0, fibOffset), fixture.word.subarray(0, fibOffset));
      assert.deepEqual(word.subarray(fibOffset + 24), fixture.word.subarray(fibOffset + 24));
      assert.equal(word.readUInt32LE(fibOffset), fixture.table.length);
      const { records, sentinel } = readBookmarkTables(word, table, readDocPieces(word, table), {});
      const marker = result.mapping[0];
      assert.match(marker.name, /^dshEq_[0-9a-f]{24}$/);
      assert.deepEqual(records.map(({ name, beginCp, endCpExclusive, flags }) => [name, beginCp, endCpExclusive, flags]),
        [[marker.name, fields[0].beginCp, fields[0].endCp + 1, 0x4000], ['Original', 1, 2, 0x4001]]);
      assert.equal(sentinel, fixture.text.length + 1);
    } finally {
      cfb.close();
    }
  });
}

test('DOC markers follow field CP order and degrade only candidates outside the budgets', async t => {
  const fixture = docBookmarkFixture({ occurrences: 2 });
  const { source, output, directory } = await temporary(t, fixture);
  const fields = freshFields(fixture).reverse();
  const bounded = await prepareDocBookmarks(source, output, fields, { maxWordBookmarkFieldCandidates: 1 });
  assert.equal(bounded.status, 'prepared', JSON.stringify(bounded.diagnostics));
  assert.equal(bounded.mapping[0].beginCp, 0);
  assert.equal(bounded.candidateAccounting.omittedCandidateCount, 1);
  assert.deepEqual(bounded.knownLosses.map(issue => issue.code), ['DOC_BOOKMARK_CANDIDATES_TRUNCATED']);
  const sameStreamWithinTotalBudget = await prepareDocBookmarks(source, join(directory, 'full.doc'), fields,
    { maxWordBookmarkEquationTotalBytes: fixture.native.length });
  assert.equal(sameStreamWithinTotalBudget.status, 'prepared');
  assert.equal(sameStreamWithinTotalBudget.mapping[0].name, bounded.mapping[0].name);
  assert.ok(sameStreamWithinTotalBudget.mapping[1].beginCp > sameStreamWithinTotalBudget.mapping[0].beginCp);
  const limited = await prepareDocBookmarks(source, join(directory, 'limited.doc'), fields, { maxWordBookmarkEquationBytes: 1 });
  assert.equal(limited.status, 'not-needed');
  assert.equal(limited.candidateAccounting.rejectedEquationStreamCandidateCount, 2);
  assert.equal(limited.knownLosses[0].details.candidateCount, 2);
  await assert.rejects(lstat(join(directory, 'limited.doc')), { code: 'ENOENT' });
});

test('DOC bookmarks admit a freshly reverified Equation Editor body followed by an uninterpreted tail', async t => {
  const equationData = Buffer.from('03010103000a01040101010283780000010288300000000000000000f0', 'hex');
  const fixture = docBookmarkFixture({ equationData }), { source, output, directory } = await temporary(t, fixture);
  const bodyText = '\\begin{gathered}x\\\\0\\end{gathered}';
  const fields = freshFields(fixture, 'accepted', bodyText + '\\text{[MTEF\\ trailing\\ data]}');
  const [diagnostic] = fields[0].equation.diagnostics;
  assert.equal(diagnostic.code, 'MTEF_TRAILING_DATA');
  assert.equal(diagnostic.previewHex, '000000f0');
  assert.equal(diagnostic.equationBodyTextEnd, bodyText.length);
  assert.equal((await prepareDocBookmarks(source, output, fields)).mapping.length, 1);

  const forged = structuredClone(fields);
  forged[0].equation.diagnostics[0].equationBodyTextEnd--;
  const rejected = await prepareDocBookmarks(source, join(directory, 'forged.doc'), forged);
  assert.deepEqual(rejected.mapping, []);
  assert.equal(rejected.diagnostics[0].code, 'DOC_BOOKMARK_EQUATION_MISMATCH');
});

test('DOC preparation declines stale evidence, ambiguous candidates and conflicting output paths', async t => {
  const fixture = docBookmarkFixture();
  const { source, output } = await temporary(t, fixture);
  const fields = freshFields(fixture);
  for (const [input, code] of [
    [[{ ...fields[0], originalSha256: '0'.repeat(64) }], 'DOC_BOOKMARK_SOURCE_HASH_MISMATCH'],
    [[{ ...fields[0], equation: { ...fields[0].equation, streamSha256: '0'.repeat(64) } }], 'DOC_BOOKMARK_EQUATION_MISMATCH'],
    [[fields[0], { ...fields[0], sourceId: 'different' }], 'DOC_BOOKMARK_FIELD_INVALID'],
    [[{ ...fields[0], endCp: '20' }], 'DOC_BOOKMARK_FIELD_INVALID'],
    [[null], 'DOC_BOOKMARK_FIELD_INVALID'],
  ]) {
    const result = await prepareDocBookmarks(source, output, input, {}, sha256(fixture.bytes));
    assert.equal(result.status, 'unavailable');
    assert.equal(result.diagnostics.at(-1).code, code);
    await assert.rejects(lstat(output), { code: 'ENOENT' });
  }
  assert.equal((await prepareDocBookmarks(source, source, fields)).diagnostics[0].code, 'DOC_BOOKMARK_OUTPUT_INVALID');
  await writeFile(output, 'owner');
  assert.equal((await prepareDocBookmarks(source, output, fields)).diagnostics[0].code, 'DOC_BOOKMARK_OUTPUT_INVALID');
  assert.equal(await readFile(output, 'utf8'), 'owner');
  assert.deepEqual(await readFile(source), fixture.bytes);
});

test('DOC preparation refuses malformed allocation and existing bookmarks without a copy', async t => {
  const directoryEntry = id => 1024 + id * 128;
  for (const [description, mutation, code] of [
    ['FAT cycle', fixture => fixture.fatWrite(fixture.tableStream.start + 7, fixture.tableStream.start), 'DOC_BOOKMARK_CFB_INVALID'],
    ['out-of-file FAT allocation', fixture => fixture.fatWrite(127, 0xfffffffe), 'DOC_BOOKMARK_CFB_INVALID'],
    ['stream alias', fixture => fixture.bytes.writeUInt32LE(fixture.wordStream.start, directoryEntry(2) + 116), 'DOC_BOOKMARK_CFB_INVALID'],
    ['unverified version', fixture => fixture.bytes.writeUInt16LE(4, 26), 'DOC_BOOKMARK_CFB_UNSUPPORTED'],
    ['directory cycle', fixture => fixture.bytes.writeUInt32LE(3, directoryEntry(3) + 68), 'DOC_BOOKMARK_CFB_INVALID'],
    ['ancestor ordering violation', fixture => {
      const start = directoryEntry(4);
      fixture.bytes.fill(0, start, start + 64);
      fixture.bytes.write('ZZZZZZZZZZZ', start, 'utf16le');
      fixture.bytes.writeUInt16LE(24, start + 64);
      fixture.bytes.writeUInt32LE(0xffffffff, directoryEntry(2) + 68);
      fixture.bytes.writeUInt32LE(4, directoryEntry(2) + 72);
    }, 'DOC_BOOKMARK_CFB_DIRECTORY_ORDER'],
    ['red parent and child', fixture => { fixture.bytes[directoryEntry(2) + 67] = 0; }, 'DOC_BOOKMARK_CFB_DIRECTORY_COLOR'],
    ['wrong bookmark sentinel', fixture => {
      const field = fixture.word.readUInt32LE(154 + 23 * 8);
      fixture.bytes.writeUInt32LE(0x7fffffff, fixture.offset(fixture.tableStream.start) + field + 4);
    }, 'DOC_BOOKMARK_TABLE_INVALID'],
  ]) {
    await t.test(description, async subtest => {
      const fixture = docBookmarkFixture({ existingBookmark: true });
      const fields = freshFields(fixture);
      mutation(fixture);
      for (const field of fields) field.originalSha256 = sha256(fixture.bytes);
      const { source, output } = await temporary(subtest, fixture);
      const result = await prepareDocBookmarks(source, output, fields);
      assert.equal(result.status, 'unavailable');
      assert.equal(result.diagnostics.at(-1).code, code);
      await assert.rejects(lstat(output), { code: 'ENOENT' });
      assert.deepEqual(await readFile(source), fixture.bytes);
    });
  }
});

test('an original bookmark boundary tie excludes only that candidate', async t => {
  const fixture = docBookmarkFixture({ occurrences: 2, tie: true });
  const { source, output } = await temporary(t, fixture);
  const fields = freshFields(fixture);
  const result = await prepareDocBookmarks(source, output, fields);
  assert.equal(result.status, 'prepared', JSON.stringify(result.diagnostics));
  assert.deepEqual(result.mapping.map(marker => marker.beginCp), [fields[1].beginCp]);
  assert.equal(result.diagnostics.at(-1).code, 'DOC_BOOKMARK_ENDPOINT_TIE');
});

test('an EQ marker binds the verified instruction and style evidence', async t => {
  const fixture = docEqFieldFixture();
  const { source, output, directory } = await temporary(t, fixture);
  const fields = freshFields(fixture);
  const result = await prepareDocBookmarks(source, output, fields);
  assert.equal(result.status, 'prepared', JSON.stringify(result.diagnostics));
  const [marker] = result.mapping;
  assert.equal(marker.sourceKind, 'eq-instruction');
  assert.equal(marker.instructionSha256, fields[0].instructionSha256);
  assert.equal(marker.endCpExclusive, fields[0].endCp + 1);
  const stale = { ...fields[0], instruction: fields[0].instruction.replace('v0', 'v1') };
  const refused = await prepareDocBookmarks(source, join(directory, 'stale.doc'), [stale]);
  assert.equal(refused.status, 'unavailable');
  assert.equal(refused.diagnostics.at(-1).code, 'DOC_BOOKMARK_EQ_MISMATCH');
});

test('picture marker preparation rechecks the PNG identity and fresh visibility', async t => {
  const fixture = docCachedPictureFixture();
  const { source, output, directory } = await temporary(t, fixture);
  const fields = freshFields(fixture);
  const successful = await prepareDocBookmarks(source, output, fields);
  assert.equal(successful.status, 'prepared', JSON.stringify(successful.diagnostics));
  const [marker] = successful.mapping;
  assert.match(marker.name, /^dshPic_/);
  assert.equal(marker.picLocation, fixture.location);
  assert.equal(marker.pictureSha256, sha256(fixture.payload));
  const before = openCfb(fixture.bytes), after = openCfb(await readFile(output));
  try {
    assert.deepEqual(bytesOf(after, 'Data'), bytesOf(before, 'Data'));
  } finally {
    after.close();
    before.close();
  }
  const tampered = { ...fields[0], picture: { ...fields[0].picture, sha256: 'a'.repeat(64) } };
  const refused = await prepareDocBookmarks(source, join(directory, 'tampered.doc'), [tampered]);
  assert.equal(refused.diagnostics.at(-1).code, 'DOC_BOOKMARK_PICTURE_MISMATCH');
  const hiddenFlag = docSprm(0x083c, Buffer.from([1]));
  const picLocation = Buffer.alloc(4);
  picLocation.writeUInt32LE(fixture.location);
  const hidden = docCachedPictureFixture({ direct: new Map([
    [fixture.resultCp - 1, hiddenFlag],
    [fixture.resultCp, Buffer.concat([docSprm(0x0855, Buffer.from([1])), docSprm(0x6a03, picLocation), hiddenFlag])],
  ]) });
  const hiddenPaths = await temporary(t, hidden);
  const [field] = freshFields(hidden, 'excluded');
  const forged = await prepareDocBookmarks(hiddenPaths.source, hiddenPaths.output, [{ ...field, currentViewAdmission: 'accepted' }]);
  assert.equal(forged.status, 'unavailable');
  assert.equal(forged.diagnostics.at(-1).code, 'DOC_BOOKMARK_FIELD_MISMATCH');
  await assert.rejects(lstat(hiddenPaths.output), { code: 'ENOENT' });
});

test('picture marker preparation verifies crop evidence even when the PNG bytes match', async t => {
  const fixture = docCachedPictureFixture({ picture: docPicfPngFixture({ blipProperties: [[0x0102, 32768], 0x0104] }) });
  const { source, output, directory } = await temporary(t, fixture);
  const [field] = freshFields(fixture);
  assert.deepEqual(field.picture.crop, [50000, 0, 0, 0]);
  assert.equal((await prepareDocBookmarks(source, output, [field])).status, 'prepared');
  for (const [kind, alter] of [
    ['omitted', picture => { delete picture.crop; }],
    ['swapped', picture => { picture.crop = [0, 0, 50000, 0]; }],
    ['provenance', picture => { delete picture.provenance.crop; }],
  ]) {
    const tampered = structuredClone(field);
    alter(tampered.picture);
    const result = await prepareDocBookmarks(source, join(directory, kind + '.doc'), [tampered]);
    assert.equal(result.status, 'unavailable');
    assert.equal(result.diagnostics.at(-1).code, 'DOC_BOOKMARK_PICTURE_MISMATCH');
  }
});

test('CFB bookmark proof resolves MS-CFB simple uppercase names and rejects ambiguous siblings', async t => {
  const fixture = docBookmarkFixture();
  const directoryEntry = id => 1024 + id * 128;
  const writeName = (id, name) => {
    const start = directoryEntry(id);
    fixture.bytes.fill(0, start, start + 64);
    fixture.bytes.write(name, start, 'utf16le');
    fixture.bytes.writeUInt16LE((name.length + 1) * 2, start + 64);
  };
  writeName(6, 'Equat\u0131on Native');
  const fields = freshFields(fixture);
  const { source, output, directory } = await temporary(t, fixture);
  const result = await prepareDocBookmarks(source, output, fields);
  assert.equal(result.status, 'prepared', JSON.stringify(result.diagnostics));
  const prepared = await readFile(output);
  assert.deepEqual(prepared.subarray(directoryEntry(6), directoryEntry(7)), fixture.bytes.subarray(directoryEntry(6), directoryEntry(7)));
  fixture.bytes.copy(fixture.bytes, directoryEntry(7), directoryEntry(6), directoryEntry(7));
  writeName(7, 'Equation Native');
  fixture.bytes.writeUInt32LE(7, directoryEntry(6) + 72);
  await writeFile(source, fixture.bytes);
  fields[0].originalSha256 = sha256(fixture.bytes);
  const refused = await prepareDocBookmarks(source, join(directory, 'duplicate.doc'), fields);
  assert.equal(refused.status, 'unavailable');
  assert.equal(refused.diagnostics.at(-1).code, 'DOC_BOOKMARK_CFB_DIRECTORY_ORDER');
});
