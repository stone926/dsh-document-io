import type { Rectangle, WorksheetDrawingChart, WorksheetIR } from '../grid-types.js';
import type { ChartAxis, ChartSeriesFacts } from '../office/chart-analysis.js';
import { alignCategorySeries, cellPoints, chartTable, dimension, recordDimension, type CategorySeries, type Column, type Points } from '../office/chart-series.js';
import { createWorkbookFormulaResolver, parseChartFormulaRange, type OoxmlChartFormulaResolver } from '../office/ooxml-charts.js';
import { DocumentError } from '../errors.js';
import { parseChartRecords, type SeriesSource } from './biff-chart-records.js';
import type { BinaryWorkbook, BinarySheet } from './biff-workbook.js';
import { readBiffSheet } from './biff-sheet.js';
import { includePoint, rangeName } from './xlsx-sheet.js';

type SavedChart = ReturnType<typeof parseChartRecords>;

export function chartSheet(book: BinaryWorkbook, sheet: BinarySheet): Partial<WorksheetIR> {
  const records = [];
  for (const record of book.reader.records(sheet.offset, sheet.end)) {
    book.budget.add('objects');
    records.push(record);
  }
  const chart: WorksheetDrawingChart = { anchor: 'absolute', sourceOrder: 1 };
  book.charts.push({ sheet: sheet.name, records, chart });
  return { sourceChartSheet: true, coverage: 'chartsheet-drawings', objects: [{
    type: 'drawing', relationship: null, coverage: 'chart-data',
    drawing: { part: book.stream + '/' + sheet.offset, textShapes: [], charts: [chart] },
  }] };
}

function chartData(saved: SavedChart, chart: WorksheetDrawingChart, resolve: OoxmlChartFormulaResolver, max: number, date1904: boolean) {
  const axes: ChartAxis[] = [], facts: ChartSeriesFacts[] = [];
  const categories: CategorySeries[] = [], coordinates: Column[] = [];
  const text = (value?: string, ref?: string) => value || (ref && resolve(ref, 1)?.values[0]);
  for (const label of saved.labels) {
    const title = text(label.value, label.ref);
    if (!title) continue;
    if (label.target === 1) chart.title = title;
    else if (label.target === 2 || label.target === 3) {
      const role = label.target === 2 ? 'value' : 'category';
      axes.push({ title, role, id: String(label.axis) + (role === 'value' ? 'Y' : 'X') });
    }
  }
  if (axes.length) chart.axes = axes;
  const kinds = new Set<string>();
  let work = 0;
  const points = (series: SeriesSource, id: number, field: string, item: ChartSeriesFacts) => {
    const formula = series.refs.get(id), values = series.cache.get(id), count = series.counts[id]!;
    if (!count || (work += count) > 2 * max || count > max) return;
    // An existing chart cache is a distinct saved view. A local cell lookup
    // can prove a difference, but cannot refresh or fill gaps in that view.
    if (values) {
      const data = { count, values };
      recordDimension(item, dimension(field, data, 'cache', formula, resolve));
      return data;
    }
    const found = formula && resolve(formula, count);
    if (!found || found.values.length !== count) return;
    const data = cellPoints(found, date1904);
    recordDimension(item, dimension(field, data, 'cells', formula));
    return data;
  };
  for (const [index, series] of saved.series.entries()) {
    if (series.group === undefined) continue;
    const group = saved.groups[series.group];
    if (!group?.kind) return;
    const { kind, grouping, axis } = group;
    kinds.add(kind);
    const name = text(series.name, series.refs.get(0)) ?? '';
    const item: ChartSeriesFacts = { kind, name, grouping, index: String(index),
      axes: axes.flatMap(a => a.id === axis + 'X' || a.id === axis + 'Y' ? [a.id] : []) };
    facts.push(item);
    if (kind === 'scatter' || kind === 'bubble') {
      const base = name || 'Series ' + (index + 1);
      const fields = [['xVal', 'X'], ['yVal', 'Y'], ['bubbleSize', 'Size']] as const;
      for (const [i, [field, label]] of fields.entries()) {
        if (i === 2 && kind !== 'bubble') continue;
        const data = points(series, [2, 1, 3][i]!, field, item);
        if (!data) return;
        coordinates.push({ binding: { field, series: facts.length - 1 }, name: base + ' (' + label + ')', points: data });
      }
    } else {
      const cat = points(series, 2, 'cat', item);
      const val = points(series, 1, 'val', item);
      if (!val || !cat && series.refs.has(2)) return;
      categories.push({ binding: { field: 'val', series: facts.length - 1 }, name, cat, val });
    }
  }
  if (!facts.length) return;
  const cols = categories.length ? alignCategorySeries(categories, max) : [];
  if (!cols) return;
  const columns = cols.concat(coordinates);
  const table = chartTable(columns, max);
  if (!table) return;
  Object.assign(chart, table, { chartTypes: [...kinds], analysis: { series: facts, date1904, blanks: saved.blanks,
    columns: columns.map(column => column.binding) },
    grouping: facts.every(f => f.grouping === facts[0]!.grouping) ? facts[0]!.grouping : undefined,
    valueSource: facts.some(f => f.dimensions?.some(d => d.source === 'cells')) ? 'formula-fallback' : undefined });
  return true;
}

// Resolve only local, bounded sheet ranges, reusing complete worksheet
// reads. A chart-only request can refer to cells on another worksheet.
// Its lookup cells stay separate from the model-visible selection.
export function finishCharts(book: BinaryWorkbook, sheets: WorksheetIR[], max: number) {
  if (!book.charts.length) return;
  const windows = new Map<string, Rectangle>(), sheetNames = new Set(book.sheets.map(s => s.name));
  const parsed = book.charts.flatMap(({ records, chart, sheet }) => {
    let data;
    try { data = parseChartRecords(book, records); }
    catch (error) {
      if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_CORRUPT') throw error;
      return [];
    }
    const refs = new Set([...data.series.flatMap(s => [...s.refs.values()]), ...data.labels.flatMap(l => l.ref ?? [])]);
    if (refs.size) chart.formulas = [...refs];
    for (const ref of refs) {
      const range = parseChartFormulaRange(ref);
      if (!range) continue;
      const name = range.sheet ?? sheet;
      if (!sheetNames.has(name) || range.lastCol > 256 || range.lastRow > 65536) continue;
      const start = includePoint(windows.get(name), range.firstRow, range.firstCol);
      windows.set(name, includePoint(start, range.lastRow, range.lastCol));
    }
    return [{ sheet, chart, data }];
  });
  const scope = [];
  for (const source of book.sheets) {
    if (source.type !== 'worksheet') continue;
    const sheet = sheets[source.order - 1]!, range = windows.get(source.name);
    if (!range) continue;
    if (sheet.expanded && sheet.cells && !sheet.selectedRange) scope.push(sheet);
    else if ((range.lastRow - range.firstRow + 1) * (range.lastCol - range.firstCol + 1) <= max) {
      const { cells } = readBiffSheet(book, source, { range: rangeName(range) }, undefined, true);
      scope.push({ name: source.name, cells });
    }
  }
  const lookup = createWorkbookFormulaResolver(scope);
  for (const { sheet, chart, data } of parsed) {
    const resolve: OoxmlChartFormulaResolver = (formula, limit) =>
      lookup(formula.includes('!') ? formula : "'" + sheet.replaceAll("'", "''") + "'!" + formula, limit);
    chartData(data, chart, resolve, max, book.dateSystem === '1904');
    book.budget.add('artifactBytes', Buffer.byteLength(JSON.stringify(chart)));
  }
  for (const sheet of sheets) for (const object of sheet.objects ?? []) {
    if (object.drawing?.charts?.some(item => !item.rows?.length)) object.coverage = 'partial-drawing';
  }
}
