import assert from 'node:assert/strict';
import test from 'node:test';
import { chartMatrix, chartPreview, portableChart, tableChartMatrix } from '../dist/office/chart-reading.js';
import { percentMagnitude } from '../dist/office/chart-series.js';
import { projectWorkbook } from '../dist/grid.js';

const category = { field: 'cat', count: 3, source: 'cache', points: [[0, 'Q1'], [1, 'Q2'], [2, 'Q3']] };
const value = { field: 'val', count: 3, source: 'cache', points: [[0, '0.0000001234'], [1, '0'], [2, '1E-6']] };
const item = (kind, axis) => ({ kind, name: 'Quantity', source: 'cache', axes: ['133615', axis],
  dimensions: [category, value] });
const dual = {
  title: 'Compare', chartTypes: ['column', 'line'],
  axes: [
    { id: '133615', role: 'category', position: 'b', cross: '421283' },
    { id: '751359', role: 'value', position: 'r', cross: '133615', format: '0%' },
    { id: '421283', role: 'value', position: 'l', cross: '133615' },
  ],
  analysis: {
    series: [item('column', '421283'), item('line', '751359')],
    columns: [{ field: 'cat' }, { series: 0, field: 'val' }, { series: 1, field: 'val' }],
  },
  columns: ['', 'Quantity', 'Quantity'],
  rows: category.points.map(([i, name]) => [name, value.points[i][1], value.points[i][1]]),
};

test('duplicate series titles, point references and axis formats stay aligned across readings and portable exports', () => {
  const before = structuredClone(dual);
  const displayed = chartMatrix(dual);
  assert.notEqual(displayed.columns[1], displayed.columns[2]);
  assert.deepEqual(displayed.rows, [['Q1', '0.0000001234', '0.00001234%'], ['Q2', '0', '0%'], ['Q3', '1E-6', '0.0001%']]);
  assert.deepEqual(dual, before);
  for (const format of ['html', 'markdown']) {
    const text = [...portableChart(dual, format)].join('\n');
    assert.match(text, /0\.00001234%/);
    assert.doesNotMatch(text, /421283|751359|133615/);
    assert.ok(text.includes(displayed.columns[2]));
  }
  const scatter = structuredClone(dual);
  scatter.analysis.series = [{ ...item('scatter', '751359'), axes: ['421283', '751359'] }];
  scatter.axes = scatter.axes.filter(a => a.role === 'value');
  Object.assign(scatter.axes[0], { cross: '421283' });
  Object.assign(scatter.axes[1], { position: 'b', cross: '751359' });
  scatter.columns = ['Quantity (X)', 'Quantity (Y)'];
  scatter.analysis.columns = [{ field: 'xVal', series: 0 }, { field: 'yVal', series: 0 }];
  scatter.rows = [['0.25', '0.125']];
  assert.deepEqual(chartMatrix(scatter).rows, [['0.25', '12.5%']]);
});

test('point labels, trends, subtotals and relative errors have explicit meanings', () => {
  const chart = structuredClone(dual);
  Object.assign(chart.analysis.series[1], {
    labels: { showVal: '1', showPercent: '1', dLblPos: 'outEnd' },
    pointLabels: [{ idx: '2', caption: 'Top', showPercent: '0' }],
    errors: [{ errDir: 'y', errBarType: 'both', errValType: 'percentage', val: '2' }],
    trendlines: [{ trendlineType: 'poly', order: '3', dispRSqr: '1' }], subtotals: [0, 1],
  });
  const lines = chartMatrix(chart).details.join('\n');
  assert.match(lines, /labels value \+ percent outside end/);
  assert.match(lines, /label "Top" value outside end at Q3/);
  assert.match(lines, /polynomial trend degree 3 \(R² shown\)/);
  assert.match(lines, /subtotals at Q1, Q2/);
  assert.match(lines, /Y error ±2%/);
  assert.doesNotMatch(lines, / pp|showVal|idx=|trendlineType|#\d/);
  assert.equal(percentMagnitude('1e-15'), '0.0000000000001');
  assert.equal(percentMagnitude('-.25'), '-25');
  assert.equal(percentMagnitude('2.5100e+2'), '25100');
  assert.equal(percentMagnitude('1e-999999999'), undefined);
});

test('a compact worksheet chart advertises one intact data route and keeps its matrix in evidence', () => {
  const data = structuredClone(dual);
  data.rows = Array.from({ length: 42 }, (_, i) => ['K' + i, '100', '0.04']);
  assert.equal(chartPreview(data, 2000).table.length, 0);
  const input = { sheets: [{ name: 'Report', order: 0, expanded: true, state: 'visible', cells: [], merges: [],
    objects: [{ type: 'drawing', drawing: { textShapes: [], charts: [{ ...data, range: 'A1:D9' }] } }] }] };
  const view = projectWorkbook(input, { maxLineChars: 64 });
  assert.ok(view.lines.some(line => line.includes('sheets/1/charts/1')));
  assert.ok(view.lines.every(line => line.length <= 64));
  const empty = { num_rows: 4, num_cols: 3, table_cells: [] };
  assert.equal(tableChartMatrix({ chart: data, data: empty }), undefined);
});
