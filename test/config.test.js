import assert from 'node:assert/strict';
import test from 'node:test';
import { Config } from '../dist/index.js';
import { GRID_DEFAULTS, projectWorkbook, projectTable, exportDelimited } from '../dist/grid.js';

const workbook = { sheets: [{ name: 'Data', order: 0, expanded: true, cells: [
  { address: 'A1', kind: 'string', value: '首格' },
  { address: 'D6', kind: 'number', value: '0', rawNumericText: '0' },
  { address: 'E7', kind: 'string', value: 'outside selection' },
], merges: [] }] };

test('host configuration exposes the worksheet image policy and omits retired engine options', () => {
  assert.equal(Config({ enableWorksheetRangeImages: false }).enableWorksheetRangeImages, false);
  for (const key of ['officeMode', 'officeEnvironmentEpoch', 'kitOptions', 'auxiliaryQueuedJobs', 'auxiliaryKitTimeoutMs', 'wordMath']) {
    assert.equal(Object.hasOwn(Config.dict, key), false, key);
  }
});

test('host defaults render workbooks, selected ranges and embedded tables without grid policy failures', () => {
  for (const input of [{}, { grid: {} }, { grid: { maxCellCharacters: 128 } }]) {
    const { grid } = Config(input);
    for (const key of Object.keys(grid)) assert.equal(grid[key], input.grid?.[key] ?? GRID_DEFAULTS[key]);
    const full = projectWorkbook(workbook, grid);
    assert.match(full.text, /首格/);
    const selected = projectWorkbook(workbook, { ...grid, selection: { sheet: 'Data', range: 'A1:D6' } });
    assert.match(selected.text, /首格/);
    assert.doesNotMatch(selected.text, /outside selection/);
    const table = projectTable({ data: { num_rows: 1, num_cols: 1, table_cells: [
      { start_row_offset_idx: 0, start_col_offset_idx: 0, row_span: 1, col_span: 1, text: 'embedded table' },
    ] } }, grid);
    assert.match(table.text, /embedded table/);
    for (const result of [full, selected, table]) {
      assert.ok(result.lines.every(line => line.length <= 2000));
    }
    assert.equal(exportDelimited(workbook, ',', { ...grid, selection: { sheet: 'Data', range: 'D6' } }).bytes.toString(), '0\r\n');
  }
});

test('invalid grid settings are rejected when loading configuration, before reading a document', () => {
  for (const value of [0, 63, 64.5, Infinity, Number.MAX_SAFE_INTEGER + 1]) {
    assert.throws(() => Config({ grid: { maxCellCharacters: value } }));
  }
  assert.equal(Config({ grid: { maxCellCharacters: 64 } }).grid.maxCellCharacters, 64);
});
