import { pipeReadingCell } from '../table-records.js';
import type { TableIR } from '../grid-types.js';
import { markdownTableCell, markdownTableRow, markdownTableSeparator, tableCellText } from '../table-semantics.js';
import type { ChartAxis, ChartSeriesFacts } from './chart-analysis.js';
import { axisName, chartAxes, dimensionAxis, formatOoxmlChartSummary, seriesKind, type AxisBindings, type ChartData } from './chart-axes.js';
import { errorText, pointDetails, trendText } from './chart-labels.js';
import { formatCachedValue, isPercentFormat } from './chart-series.js';

export interface ChartMatrixData extends ChartData {
  columns: string[];
  rows: string[][];
  valueSource?: string;
  formulas?: string[];
}

export function hasChartMatrix(raw: unknown): raw is ChartMatrixData {
  const series = raw as Partial<ChartMatrixData> | null;
  const columns = series?.columns;
  return Array.isArray(columns) && columns.length > 0 && columns.every(name => typeof name === 'string')
    && Array.isArray(series?.rows) && series.rows.length > 0 && series.rows.every(row =>
      Array.isArray(row) && row.length <= columns.length && row.every(value => typeof value === 'string'));
}

const sourceText = (from: ChartSeriesFacts['source'], embedded?: boolean) => from === 'cache' ? 'cached values'
  : from === 'literal' ? 'literal values' : from === 'cells' ? embedded ? 'from embedded workbook' : 'from worksheet cells' : '';
const features = new Map([['hiLowLines', 'high–low lines'], ['upDownBars', 'up/down bars'], ['dropLines', 'drop lines']]);
const blanks = new Map([['gap', 'gaps for blanks'], ['span', 'connect across blanks'], ['zero', 'plot blanks as zero']]);
const clean = (text: string) => text.replace(/[\u0000-\u001f\u007f-\u009f\u2028\u2029]+/gu, ' ');
const pointChart = (item: ChartSeriesFacts) => item.kind === 'scatter' || item.kind === 'bubble';

// Repeated titles are common in combination charts. Disambiguate with
// visible properties before resorting to the position in the legend.
function seriesNames(data: ChartData, bindings: AxisBindings) {
  const series = data.analysis?.series ?? [];
  const names = series.map((s, i) => s.name || 'Series ' + (i + 1));
  const used = new Set<string>(), repeated = new Set<string>();
  for (const name of names) (used.has(name) ? repeated : used).add(name);
  if (!repeated.size) return names;
  const kinds = series.map(s => seriesKind(s.kind, s.grouping));
  const sameType = new Map<string, Set<string>>();
  for (const [i, name] of names.entries()) {
    const types = sameType.get(name) ?? new Set();
    types.add(kinds[i]!);
    sameType.set(name, types);
  }
  const qualifiers = series.map((s, i) => {
    if (!repeated.has(names[i]!)) return '';
    const axis = dimensionAxis(bindings, s, pointChart(s) ? 'yVal' : 'val');
    if (sameType.get(names[i]!)!.size > 1) return kinds[i];
    return kinds[i]! + (axis?.position === 'l' ? ', left' : axis?.position === 'r' ? ', right' : '');
  });
  const unique = new Map<string, number>();
  const labels = names.map((name, i) => {
    const label = qualifiers[i] ? name + ' (' + qualifiers[i] + ')' : name;
    unique.set(label, (unique.get(label) ?? 0) + 1);
    return label;
  });
  return labels.map((name, i) => unique.get(name)! > 1 ? name + ' · series ' + (i + 1) : name);
}

function describe(data: ChartData, bindings: AxisBindings, names: string[]) {
  const { analysis } = data;
  if (!analysis) return { notes: [], details: [] };
  const lines: string[] = [];
  const uniform = analysis.series.every(s => s.source === analysis.series[0]?.source);
  const source = uniform && analysis.series[0]?.source;
  const flags = [source && sourceText(source, data.embedded), analysis.blanks && blanks.get(analysis.blanks),
    ...(analysis.features ?? []).map(key => features.get(key) ?? key)].filter(Boolean);
  const multiple = new Set(analysis.series.map(s => seriesKind(s.kind, s.grouping))).size > 1;
  const axisText = (axis: ChartAxis) =>
    axis.role === 'date' || axis.reversed || axis.logBase || axis.role === 'value' &&
      (bindings.values.length > 1 || axis.title || axis.unit || axis.format && axis.format !== 'General');
  for (const axis of bindings.common) if (axisText(axis)) flags.push(axisName(axis));
  for (const [index, item] of analysis.series.entries()) {
    const binding = bindings.bindings.get(item)!;
    const parts: string[] = [];
    if (binding.unresolved) parts.push('axis unresolved');
    for (const axis of binding.axes) if (!bindings.common.has(axis) && axisText(axis)) parts.push(axisName(axis));
    if (!item.axes.length && multiple && !['pie', 'doughnut', 'ofPie'].includes(item.kind)) parts.push('axis unknown');
    for (const trend of item.trendlines ?? []) parts.push(trendText(trend));
    for (const error of item.errors ?? []) {
      const direction = error.errDir;
      const field = pointChart(item) ? direction === 'x' ? 'xVal' : 'yVal' : 'val';
      const axis = dimensionAxis(bindings, item, field);
      const relevant = direction === 'y' && ['l', 'r'].includes(axis?.position ?? '')
        || direction === 'x' && ['b', 't'].includes(axis?.position ?? '');
      parts.push(errorText(error, relevant && isPercentFormat(axis?.format)));
    }
    parts.push(...pointDetails(item, analysis.date1904));
    if (!parts.length && uniform && !multiple) continue;
    lines.push('[' + [names[index], multiple && (!item.name || item.name === names[index]) && seriesKind(item.kind, item.grouping),
      !uniform && sourceText(item.source, data.embedded), ...parts].filter(Boolean).join(' · ') + ']');
  }
  return { notes: flags.filter((flag): flag is string => typeof flag === 'string').map(clean), details: lines.map(clean) };
}

function displayColumns(data: ChartData, bindings: AxisBindings, names: string[]) {
  const date = bindings.categories.length === 1 && bindings.categories[0]!.role === 'date';
  return data.analysis?.columns?.map(({ field, series }) => {
    const item = series !== undefined ? data.analysis?.series[series] : undefined;
    const header = field === 'ordinal' ? 'Point' : field === 'cat' ? date ? 'Date' : 'Category'
      : names[series ?? 0] ?? 'Series ' + ((series ?? 0) + 1);
    const axis = item && dimensionAxis(bindings, item, field);
    return { field, header, original: item?.name, format: axis?.format };
  }) ?? [];
}

/** All display transforms use one-based table coordinates. Source cells and
 * the machine-readable series remain unchanged, including empty headers. */
export function chartReading(data: ChartData) {
  const bindings = chartAxes(data);
  const names = seriesNames(data, bindings);
  const columns = displayColumns(data, bindings, names);
  const { notes, details } = describe(data, bindings, names);
  const summary = [clean(formatOoxmlChartSummary(data, bindings)), ...notes].filter(Boolean).join('; ');
  const caption = '[' + [data.title ? 'chart: ' + clean(data.title) : 'chart', summary].filter(Boolean).join('; ') + ']';
  const cell = (row: number, col: number, value: string) => {
    const column = columns[col - 1];
    if (!column) return value;
    if (row === 1) {
      if (!value || value === column.original) return column.header;
      if (column.original && value.startsWith(column.original + ' (')) return column.header + value.slice(column.original.length);
      return value;
    }
    if (column.field === 'ordinal') return value || String(row - 1);
    if (!value || !isPercentFormat(column.format) || value.endsWith('%')) return value;
    return formatCachedValue(value, column.format, false);
  };
  return { caption, summary, details, cell };
}

export function chartMatrix(data: ChartData & { columns?: string[]; rows?: string[][] }) {
  const reading = chartReading(data);
  const columns = data.columns?.map((value, col) => reading.cell(1, col + 1, value)) ?? [];
  const rows = data.rows?.map((row, i) => row.map((v, j) => reading.cell(i + 2, j + 1, v))) ?? [];
  return { ...reading, columns, rows };
}

export const TABLE_PREVIEW_ROWS = 40;
export const TABLE_PREVIEW_BYTES = 8192;

export function chartPreview(data: ChartData & { columns?: string[]; rows?: string[][] }, width: number, inCells = false) {
  const reading = chartReading(data);
  const count = data.rows?.length ?? 0;
  const details = reading.details.length <= 8 && reading.details.every(line => line.length <= width)
    ? reading.details : [];
  const result = { caption: reading.caption, summary: reading.summary, count, details, table: [] as string[] };
  if (inCells || !data.columns?.length || !data.rows?.length || count >= TABLE_PREVIEW_ROWS
      || details !== reading.details) return result;
  const lines: string[] = [];
  let size = Buffer.byteLength([reading.caption, ...details].join('\n'));
  if (data.columns.length * 6 + 1 > width) return result;
  for (const [i, row] of [data.columns, ...data.rows].entries()) {
    const line = markdownTableRow(row.map((v, j) => pipeReadingCell(reading.cell(i + 1, j + 1, v))));
    if (line.length > width || (size += Buffer.byteLength(line) + 1) > TABLE_PREVIEW_BYTES) return result;
    lines.push(line);
    if (!i) lines.push(markdownTableSeparator(row.length));
  }
  return { ...result, table: lines };
}

// Both Office cell conventions describe the same dense series matrix.
export function tableChartMatrix(table: TableIR): ChartMatrixData | undefined {
  const data = table.data ?? table;
  const { num_rows: rows, num_cols: cols, table_cells: cells } = data;
  if (!table.chart || !rows || rows < 2 || !cols || cols < 1 || !cells || rows * cols !== cells.length) return;
  const matrix: string[][] = Array.from({ length: rows }, () => []);
  for (const cell of cells) {
    const r = cell.start_row_offset_idx ?? (cell.row ?? 0) - 1;
    const c = cell.start_col_offset_idx ?? (cell.col ?? 0) - 1;
    if (!Number.isInteger(c) || c < 0 || c >= cols || !matrix[r] || matrix[r][c] !== undefined) return;
    matrix[r][c] = tableCellText(cell);
  }
  return { ...table.chart, columns: matrix[0]!, rows: matrix.slice(1) };
}

/** Rendering values are independent of a delimited export of source cells. */
export function* portableChart(data: ChartMatrixData, format: 'html' | 'markdown', label?: string, range?: string) {
  const { summary, details, cell } = chartReading(data);
  const heading = data.title || label || 'Chart';
  const escape = (text: string) => clean(text).replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
  const notes = [summary, ...details].filter(Boolean);
  const header = data.columns.map((value, col) => cell(1, col + 1, value));
  if (format === 'markdown') {
    yield `### ${escape(heading)}${range ? ' (' + range + ')' : ''}`;
    yield '';
    for (const note of notes) yield escape(note);
    if (notes.length) yield '';
    yield markdownTableRow(header.map(value => markdownTableCell(value)));
    yield markdownTableSeparator(header.length);
    for (const [i, row] of data.rows.entries()) {
      yield markdownTableRow(row.map((v, j) => markdownTableCell(cell(i + 2, j + 1, v))));
    }
    yield '';
  } else {
    yield `<figure class="sheet-chart"><figcaption>${escape(heading)}</figcaption>`;
    for (const note of notes) yield `<p>${escape(note)}</p>`;
    yield `<table><thead><tr>${header.map(v => '<th>' + escape(v) + '</th>').join('')}</tr></thead><tbody>`;
    for (const [i, row] of data.rows.entries()) {
      yield `<tr>${row.map((v, j) => '<td>' + escape(cell(i + 2, j + 1, v)) + '</td>').join('')}</tr>`;
    }
    yield '</tbody></table></figure>';
  }
}
