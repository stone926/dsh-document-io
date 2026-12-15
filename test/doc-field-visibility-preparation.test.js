import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdir, readFile, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import test from 'node:test';
import { openCfb } from '../dist/cfb/cfb-file.js';
import { DEFAULTS } from '../dist/document-service.js';
import { OfficeWorker } from '../dist/office/office-worker-client.js';
import { docSprm, fieldFixture } from './doc-fields-fixture.js';
import { workspaceTemporary } from './workspace-temporary.js';

const fieldVanish = operand => docSprm(0x0802, Buffer.from([operand]));
const clear = fieldVanish(0);
const bold = docSprm(0x0835, Buffer.from([1]));
const style = docSprm(0x4a30, Buffer.from([15, 0]));
const digest = bytes => createHash('sha256').update(bytes).digest('hex');

async function officeWorker(t, fixture) {
  const root = await workspaceTemporary('doc-field-visibility-');
  const source = join(root, 'source.doc');
  const worker = new OfficeWorker(DEFAULTS, root);
  t.after(async () => {
    await worker.dispose();
    await rm(root, { recursive: true, force: true });
  });
  await writeFile(source, fixture.bytes);
  const prepare = (name, input = source) => worker.request('prepare_doc_field_visibility',
    { source: input, format: 'doc', outputDir: join(root, name) });
  return { root, source, worker, prepare };
}

function characterRecordOffset(fixture, cp) {
  const page = 5 * 512, index = 4 * (fixture.text.length + 1) + cp;
  const pointer = fixture.word[page + index];
  return fixture.offset(fixture.wordStream.start) + page + pointer * 2;
}

for (const compressed of [false, true]) {
  test(`DOC conversion copy removes only false flags on verified body text with ${compressed ? 'compressed' : 'Unicode'} pieces`, async t => {
    const text = 'ABCD\x13 REF X \x14E\x15FG\r';
    const styled = Buffer.concat([style, clear, bold]);
    const direct = new Map([
      [0, styled], [1, fieldVanish(1)], [2, fieldVanish(0x81)], [3, clear], [text.indexOf('\x14') + 1, clear],
      [text.lastIndexOf('F'), Buffer.concat([clear, fieldVanish(1)])],
      [text.indexOf('G'), Buffer.concat([clear, docSprm(0x083c, Buffer.from([1]))])],
    ]);
    const fixture = fieldFixture(text, { types: [3], flags: [0x80], direct, compressed });
    const { root, source, prepare } = await officeWorker(t, fixture);
    const result = await prepare('copy');
    const preparedFile = join(root, 'copy', result.artifacts.source);
    const bytes = await readFile(preparedFile);
    const expected = Buffer.from(fixture.bytes);
    const styleRecord = characterRecordOffset(fixture, 0);
    const hiddenRecord = characterRecordOffset(fixture, text.indexOf('G'));
    Buffer.concat([Buffer.from([style.length + bold.length]), style, bold, Buffer.alloc(3)]).copy(expected, styleRecord);
    Buffer.from([3, 0x3c, 0x08, 1, 0, 0, 0]).copy(expected, hiddenRecord);
    assert.deepEqual(bytes, expected);
    assert.deepEqual(await readFile(source), fixture.bytes);
    assert.equal(result.fieldVisibilityEdits, 2);
    assert.equal(result.sourceSha256, digest(fixture.bytes));
    assert.equal(result.preparedSha256, digest(bytes));
    assert.deepEqual(await prepare('second-copy', preparedFile), { modified: false });
  });
}

test('DOC conversion leaves a false flag alone when field controls are unlisted', async t => {
  const fixture = fieldFixture('A\x13 REF X \x14E\x15\r', {
    types: [3], flags: [0x80], direct: new Map([[0, clear]]),
  });
  fixture.bytes.writeUInt32LE(0, fixture.offset(fixture.wordStream.start) + 154 + 8 * 16 + 4);
  const { prepare } = await officeWorker(t, fixture);
  assert.deepEqual(await prepare('copy'), { modified: false });
});

test('DOC conversion copy preserves original-field bookmarks from the preceding preparation', async t => {
  const fixture = fieldFixture('A\r\x13 EQ \\F(v0,g) \x15\r', {
    types: [49], flags: [0], direct: new Map([[0, clear]]),
  });
  const { root, source, worker, prepare } = await officeWorker(t, fixture);
  const outputDir = join(root, 'bookmarks');
  await mkdir(outputDir);
  const bookmarks = await worker.request('word_prepare_doc', { source, format: 'doc', outputDir });
  assert.equal(bookmarks.modified, true);
  const annotated = join(outputDir, bookmarks.artifacts.source);
  const prepared = await prepare('copy', annotated);
  assert.equal(prepared.fieldVisibilityEdits, 1);
  assert.equal(prepared.sourceSha256, bookmarks.preparedSha256);
  const annotatedCfb = openCfb(annotated);
  const finishedCfb = openCfb(join(root, 'copy', prepared.artifacts.source));
  try {
    assert.deepEqual(finishedCfb.entries, annotatedCfb.entries);
    for (const [index, entry] of annotatedCfb.entries.entries()) {
      if (entry.type !== 'stream' || entry.name === 'WordDocument') continue;
      const counterpart = finishedCfb.entries[index];
      assert.deepEqual(finishedCfb.stream(counterpart).read(0, entry.size), annotatedCfb.stream(entry).read(0, entry.size));
    }
    assert.deepEqual(finishedCfb.stream('WordDocument').read(0, 512), annotatedCfb.stream('WordDocument').read(0, 512));
    assert.deepEqual(await readFile(source), fixture.bytes);
  } finally {
    annotatedCfb.close();
    finishedCfb.close();
  }
});
