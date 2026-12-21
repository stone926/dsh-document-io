import assert from 'node:assert/strict';
import test from 'node:test';
import { readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { chartFiles } from './office-chart-fixture.js';
import { hostHarness } from './host-document-fixture.js';

const expected = {
  csv: ',Units\r\n"Q1, east",10\r\n"Q2 ""west""",\r\nQ3 | 北,101\r\n',
  tsv: '\tUnits\r\nQ1, east\t10\r\n"Q2 ""west"""\t\r\nQ3 | 北\t101\r\n',
};

test('Office series expose an address and export unescaped chart data including blank points and quotes', async t => {
  const h = await hostHarness(t);
  const files = chartFiles();
  for (const [ext, data] of Object.entries(files)) {
    const path = 'sales.' + ext;
    await writeFile(join(h.directory, path), data);
    const parent = await h.call('read', { query: path });
    assert.equal(parent.isError, false, JSON.stringify(parent.error));
    const route = ext === 'xlsx' ? 'sheets/1/charts/1' : parent.content[0].text.match(/(?:(?:slides|sheets)\/1\/)?(?:drawings|tables|charts)\/1(?=[; \]])/u)?.[0];
    assert.ok(route, parent.content[0].text);
    assert.match(parent.content[0].text, /1 missing .*Q2 "west"/);
    assert.match(parent.content[0].text, /\| Category \| Units \|/);
    for (const format of ['markdown', 'html']) {
      const rendered = await h.call('export', { query: path, format });
      assert.equal(rendered.isError, false, JSON.stringify(rendered.error));
      const text = await readFile(rendered.value.directory.mainFilePath, 'utf8');
      assert.match(text, /Quarterly sales/);
      assert.match(text, /1 missing/);
      assert.match(text, format === 'html' ? /<th>Category<\/th><th>Units<\/th>/ : /\| Category \| Units \|/);
    }
    const file_path = 'docio://' + path + '/versions/1/' + route;
    const grid = await h.call('read', { query: file_path });
    assert.match(grid.content[0].text, /Q3 \\\| 北 \| 101/);
    for (const format of ['csv', 'tsv']) {
      const output = ext + '.' + format;
      const result = await h.call('export', { query: file_path, format, output });
      assert.equal(result.isError, false, JSON.stringify(result.error));
      assert.deepEqual(await readFile(result.value.file.path), Buffer.from(expected[format]), output);
    }
  }
});

test('worksheet chart ordinals are scoped to the selected range and reject missing series', async t => {
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'range.xlsx'), chartFiles().xlsx);
  const parent = await h.call('read', { query: 'range.xlsx | range Sheet1!D1:G6' });
  const route = 'sheets/1/ranges/D1:G6/charts/1';
  assert.ok(!parent.content[0].text.includes(route), parent.content[0].text);
  assert.match(parent.content[0].text, /Q3 .*101/);
  const file_path = 'docio://range.xlsx/versions/1/' + route;
  const result = await h.call('export', { query: file_path, format: 'csv', output: 'range.csv' });
  assert.equal(result.isError, false, JSON.stringify(result.error));
  assert.deepEqual(await readFile(result.value.file.path), Buffer.from(expected.csv));
  assert.equal((await h.call('export', { query: file_path.replace('charts/1', 'charts/2'), format: 'csv' })).isError, true);
});

test('a native chartsheet resolves through its own drawing and uses no worksheet or synthetic range action', async t => {
  const h = await hostHarness(t);
  const { chartWorkbook } = await import('./pptx-ole-fixture.js');
  const { bytes, sheet } = chartWorkbook();
  await writeFile(join(h.directory, 'chart.xlsx'), bytes);
  const root = (await h.call('read', { query: 'chart.xlsx' })).content[0].text;
  assert.match(root, /chart sheet.*\n.*Quarterly revenue/i);
  assert.doesNotMatch(root, /unparsed|range=|image\.png/);
  const base = 'docio://chart.xlsx/versions/1/';
  const index = (await h.call('read', { query: base + 'index.txt' })).content[0].text;
  assert.ok(index.includes(sheet));
  assert.match(index, /read sheets\/1\/charts\/1/);
  const data = await h.call('read', { query: base + 'sheets/1/charts/1' });
  assert.match(data.content[0].text, /\| Q2 \| 8 \|/);
});

test('chart continuation distinguishes a replayed column heading from new data', async t => {
  const h = await hostHarness(t);
  await writeFile(join(h.directory, 'jump.xlsx'), chartFiles().xlsx);
  await h.call('read', { query: 'jump.xlsx' });
  const file_path = 'docio://jump.xlsx/versions/1/sheets/1/charts/1';
  const jump = await h.call('read', { query: file_path + ' | lines 5-6', limit: 1 });
  assert.equal(jump.isError, false, JSON.stringify(jump.error));
  assert.match(jump.content[0].text, /Context L3: .*Category.*Units/);
  assert.deepEqual(jump.value.lines.map(l => l.number), [5]);
  const next = await h.call('read', { resume: jump.value.window.next.resume });
  assert.equal(next.isError, false, JSON.stringify(next.error));
  assert.deepEqual(next.value.lines.map(l => l.number), [6]);
});
