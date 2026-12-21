import assert from 'node:assert/strict';
import test from 'node:test';
import { writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { hostHarness, makeXlsx } from './host-document-fixture.js';
import { readQuery } from './query-test-support.js';

const file_path = 'search.xlsx';
const query = readQuery(file_path, { range: '*', find: { text: '99', field: 'value' } });

async function read(h, args) {
  const response = await h.call('read', args);
  assert.equal(response.isError, false, JSON.stringify(response.error));
  return response;
}

test('all-sheet search parses one revision once, resumes in source order and preserves standalone evidence', async t => {
  const a = await hostHarness(t), b = await hostHarness(t);
  const book = makeXlsx({ hiddenSheet: true });
  for (const h of [a, b]) await writeFile(join(h.directory, file_path), book);
  const worker = a.service.forWorkspace(a.directory).workbookWorker;
  const real = worker.request.bind(worker);
  const parses = [];
  worker.request = (op, args, ...rest) => {
    if (op === 'parse') parses.push(args.allWorksheets);
    return real(op, args, ...rest);
  };
  const first = await read(a, {
    query: readQuery(file_path, { range: '*', find: { regex: '[0-9]', field: 'value' } }), limit: 1,
  });
  assert.equal(first.value.groups[0].part.index, 1);
  const next = await read(a, { resume: first.value.window.next.resume });
  assert.equal(next.value.groups[0].part.index, 2);
  assert.match(next.content[0].text, /sheets\/2 "Hidden" \[hidden\]/u);
  const all = await read(a, { query });
  assert.match(all.content[0].text, /A1=99/);
  assert.match(all.content[0].text, /No matches on sheet 1/);
  const none = await read(a, { query: readQuery(file_path, { range: '*', find: 'definitely missing' }) });
  assert.match(none.content[0].text, /No matches on sheets 1-2 of 2/);
  const visible = await read(b, { query: readQuery(file_path, { find: { text: '99', field: 'value' } }) });
  assert.equal(visible.value.lines.length, 0);
  for (const [i, sheet] of ['Sheet1', 'Hidden'].entries()) {
    await read(b, { query: readQuery(file_path, { range: sheet }) });
    for (const leaf of ['reading.txt', 'meta/ir.json', 'meta/source-map.json', 'meta/report.json']) {
      const args = {
        query: readQuery('docio://search.xlsx/versions/1/' + (leaf.startsWith('meta/') ? 'meta/' : '') + 'sheets/' + (i + 1) + '/' + leaf.split('/').at(-1), { lines: '1-' }),
      };
      const [one, two] = await Promise.all([read(a, args), read(b, args)]);
      const rows = response => response.value.lines;
      assert.ok(rows(one)?.length, leaf);
      assert.deepEqual(rows(one), rows(two), sheet + '/' + leaf);
    }
  }
  assert.deepEqual(parses, [true]);
});

test('very hidden sheets are searchable and chart sheets retain their position without a cell reading', async t => {
  const h = await hostHarness(t);
  const files = unzipSync(makeXlsx({ hiddenSheet: true }));
  const insert = (path, from, to) => { files[path] = strToU8(strFromU8(files[path]).replace(from, to)); };
  insert('xl/workbook.xml', 'state="hidden"', 'state="veryHidden"');
  insert('xl/workbook.xml', '<sheet name="Hidden"', '<sheet name="Chart" sheetId="3" r:id="rId3"/><sheet name="Hidden"');
  insert('xl/_rels/workbook.xml.rels', '</Relationships>',
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet" Target="chartsheets/chart.xml"/></Relationships>');
  insert('[Content_Types].xml', '</Types>',
    '<Override PartName="/xl/chartsheets/chart.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"/></Types>');
  files['xl/chartsheets/chart.xml'] = strToU8('<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>');
  await writeFile(join(h.directory, file_path), zipSync(files));
  const response = await read(h, { query });
  assert.deepEqual(response.value.groups.map(group => group.part.index), [1, 3]);
  assert.match(response.content[0].text, /sheets\/3 "Hidden" \[veryHidden\]/u);
  assert.match(response.content[0].text, /sheets\/3\b/);
  assert.doesNotMatch(response.content[0].text, /No matches on sheets 1-2/);
});
