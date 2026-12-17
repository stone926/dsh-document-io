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
    group === undefined ? value.part?.index : value.groups[group].part?.index, number, text, role, cell,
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
    { file_path: 'plain.txt' },
    { file_path: 'plain.txt', find: { regex: 'test' }, context: 1 },
    { file_path: 'matches.pdf' },
    { file_path: 'matches.pdf', view: 'outline' },
    { file_path: 'matches.pdf', find: 'test' },
    { file_path: 'matches.pdf', pages: '1,3', find: { regex: 'test' }, context: 1 },
    { file_path: 'matches.pdf', pages: '2', lines: '1-' },
    { file_path: 'sheets.xlsx', range: ['Sheet1!A1:B1', 'Sheet2!A1'] },
  ]) {
    const full = await h.call('read', query);
    assert.equal(full.isError, false, JSON.stringify(full.error));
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
        assert.deepEqual(validateJsonSchemaValue(schema, value), []);
        assertDocioRead(value);
        assert.ok(value.lines.length <= 1);
        assert.ok(value.lines.every(row => row.role && typeof row.text === 'string'));
        actual.push(...rows(value));
        const printed = /Next: (\{.*\})\)\n<\/content>$/u.exec(content[0].text);
        args = value.window.next;
        assert.deepEqual(printed ? JSON.parse(printed[1]) : null, args);
        if (args) assert.equal(args.limit, 1);
        else assert.equal(value.window.stop, 'end');
      }
      assert.deepEqual(actual, expected, JSON.stringify(query));
    }
  }
});

test('disjoint selections keep machine-readable warnings and resource-local row coordinates', async t => {
  const h = await hostHarness(t);
  const file_path = 'parts.pdf';
  await writeFile(join(h.directory, file_path), pdfDocumentBytes([[], ['only match'], []]));
  const result = await h.programCall('read', { file_path, pages: '1-3', find: 'match' });
  assert.equal(result.isError, false, JSON.stringify(result.error));
  const { value } = result;
  assert.deepEqual(value.lines.map(row => [row.group, row.role]), [[1, 'hit']]);
  assert.equal(value.groups.length, 3);
  assert.equal(value.groups[0].facts.quality, 'known-loss');
  assert.deepEqual(value.notes.filter(n => n.code === 'PDF_NO_NATIVE_TEXT').map(n => n.group), [0, 2]);
  assert.equal(result.content[0].text.match(/no extractable text/giu).length, 1);
  assert.ok(value.groups.every(group => !Object.hasOwn(group, 'lines')));
  assert.throws(() => assertDocioRead({ ...value, lines: [{ ...value.lines[0], group: 3 }] }), TypeError);
  assert.throws(() => assertDocioRead({ ...value, notes: [{ ...value.notes[0], group: -1 }] }), TypeError);
});
