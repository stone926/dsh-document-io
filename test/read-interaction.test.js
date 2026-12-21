import assert from 'node:assert/strict';
import { writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import test from 'node:test';
import { validateJsonSchemaValue } from '@deepseek-ai/dsh-tools';
import { assertDocioRead } from '../dist/contracts.js';
import { hostHarness, makeXlsx } from './host-document-fixture.js';
import { pdfDocumentBytes } from './pdf-native-fixture.js';

function rows(value) {
  return value.lines.map(({ group, number, text, role, cell }) => [
    value.groups[group].part?.index, number, text, role, cell,
  ]);
}

test('all reads share a flat program interface and the exact Next shown to the model', async t => {
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'plain.txt'), 'test one\ncontext\ntest two\nend');
  await writeFile(join(h.directory, 'matches.pdf'), pdfDocumentBytes([['test one'], ['test two'], ['test three']]));
  await writeFile(join(h.directory, 'sheets.xlsx'), makeXlsx());
  const { schema } = h.ctx.tools.get('read', h.agent).output;
  assert.equal(schema.oneOf, undefined);
  for (const field of ['path', 'mode', 'totalLines', 'lines', 'notes', 'window']) assert.ok(schema.required.includes(field));
  for (const query of [
    { query: 'plain.txt' },
    { query: "plain.txt | rg --raw -C 1 'test'" },
    { query: 'matches.pdf | lines 1-' },
    { query: 'matches.pdf | outline' },
    { query: 'matches.pdf | rg -Fi test' },
    { query: "matches.pdf | pages 1,3 | rg --raw -C 1 'test'" },
    { query: 'matches.pdf | pages 2 | lines 1-' },
    { query: 'sheets.xlsx | range Sheet1!A1:B1 Sheet2!A1' },
  ]) {
    const full = await h.call('read', query);
    assert.equal(full.isError, false, JSON.stringify(full.error));
    assert.equal(full.value.kind, 'docio-view');
    const expected = rows(full.value);
    assert.ok(expected.length > 1, JSON.stringify(query));
    for (const call of [h.call, h.programCall]) {
      const actual = [];
      let args = { ...query, limit: 1 };
      let count = 0;
      while (args) {
        assert.ok(++count <= expected.length + 2, 'continuation stopped advancing');
        const { value, isError, error, content } = await call('read', args);
        assert.equal(isError, false, JSON.stringify(error));
        assert.equal(value.kind, 'docio-view');
        assert.deepEqual(validateJsonSchemaValue(schema, value), []);
        assertDocioRead(value);
        assert.ok(value.lines.length <= 1);
        assert.ok(value.lines.every(row => row.role && typeof row.text === 'string'));
        actual.push(...rows(value));
        const printed = /Next: (\{.*\})\)\n<\/content>$/u.exec(content[0].text);
        const next = value.window.next;
        assert.deepEqual(printed ? JSON.parse(printed[1]) : null, next);
        if (next) {
          assert.deepEqual(Object.keys(next), ['resume']);
          assert.equal(typeof next.resume, 'string');
          args = { resume: next.resume, limit: 1 };
        } else {
          assert.equal(value.window.stop, 'end');
          args = null;
        }
      }
      assert.deepEqual(actual, expected, JSON.stringify(query));
    }
  }
});

test('disjoint selections keep machine-readable warnings and resource-local row coordinates', async t => {
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'parts.pdf'), pdfDocumentBytes([[], ['only match'], []]));
  const result = await h.programCall('read', { query: 'parts.pdf | pages 1-3 | rg -Fi match' });
  assert.equal(result.isError, false, JSON.stringify(result.error));
  const { value } = result;
  assert.equal(value.kind, 'docio-view');
  assert.deepEqual(value.lines.map(row => [row.group, row.role]), [[1, 'hit']]);
  assert.equal(value.groups.length, 3);
  assert.equal(value.groups[0].facts.quality, 'known-loss');
  assert.deepEqual(value.notes.filter(n => n.code === 'PDF_NO_NATIVE_TEXT').map(n => n.group), [0, 2]);
  assert.equal(result.content[0].text.match(/no extractable text/giu).length, 1);
  assert.ok(value.groups.every(group => !Object.hasOwn(group, 'lines')));
  assert.throws(() => assertDocioRead({ ...value, lines: [{ ...value.lines[0], group: 3 }] }), TypeError);
  assert.throws(() => assertDocioRead({ ...value, notes: [{ ...value.notes[0], group: -1 }] }), TypeError);
});
