import { tableCell, tableRecord } from './pptx-tables.js';
import { paragraphText } from './pptx-text.js';
import type { PptxBox, PptxTable, PptxTableCell } from './pptx-types.js';
import { A, C, CX, child, children, get, isNamespace, xmlInteger } from './pptx-xml.js';
import type { XmlNode } from './word-xml.js';

const MAX_CHART_CELLS = 20_000;
const POINT_CHARTS = new Set(['scatterChart', 'bubbleChart']);
const SERIES_CHARTS = new Set(['areaChart', 'area3DChart', 'barChart', 'bar3DChart', 'doughnutChart', 'lineChart', 'line3DChart',
  'ofPieChart', 'pieChart', 'pie3DChart', 'radarChart', 'stockChart', 'surfaceChart', 'surface3DChart', ...POINT_CHARTS]);

interface Points { count: number; values: Map<number, string> }
interface Series { node: XmlNode; axis?: string }
interface Column { name: string; points: Points }

function indexedPoints(node: XmlNode, count: number | undefined): Points | undefined {
  const values = new Map<number, string>();
  let length = 0;
  for (const point of children(node, C, 'pt')) {
    const index = xmlInteger(get(point, 'idx'));
    if (index === undefined || index < 0 || index >= (count ?? MAX_CHART_CELLS) || values.has(index)) return;
    values.set(index, child(point, C, 'v')?.text ?? '');
    length = Math.max(length, index + 1);
  }
  return { count: count ?? length, values };
}

function cachedPoints(field: XmlNode | undefined): Points | undefined {
  const cache = child(child(field, C, 'numRef'), C, 'numCache')
    ?? child(child(field, C, 'strRef'), C, 'strCache')
    ?? child(child(field, C, 'multiLvlStrRef'), C, 'multiLvlStrCache')
    ?? child(field, C, 'numLit') ?? child(field, C, 'strLit');
  if (!cache) return;
  const countNode = child(cache, C, 'ptCount'), count = xmlInteger(get(countNode, 'val'));
  if (countNode && (count === undefined || count < 0 || count > MAX_CHART_CELLS)) return;
  const levels = children(cache, C, 'lvl');
  if (!levels.length) return indexedPoints(cache, count);
  if (count === undefined || count * levels.length > MAX_CHART_CELLS) return;
  const paths = new Map<number, string>();
  for (const [depth, level] of levels.reverse().entries()) {
    const indexed = indexedPoints(level, count);
    if (!indexed) return;
    let group = '';
    for (let row = 0; row < count; row++) {
      group = indexed.values.get(row) ?? (depth < levels.length - 1 ? group : '');
      const prior = paths.get(row);
      if (group) paths.set(row, prior ? prior + ' / ' + group : group);
    }
  }
  return { count, values: paths };
}

function seriesName(series: XmlNode): string {
  const field = child(series, C, 'tx');
  return child(field, C, 'v')?.text || cachedPoints(field)?.values.get(0) || '';
}

function samePoints(a: Points, b: Points): boolean {
  if (a.count !== b.count || a.values.size !== b.values.size) return false;
  for (const [index, value] of a.values) if (b.values.get(index) !== value) return false;
  return true;
}

function chartColumns(series: Series[]): Column[] | undefined {
  const columns: Column[] = [];
  const withAxes = series.filter(value => value.axis).length;
  if (withAxes && withAxes !== series.length) return;
  let rows = 1;
  const add = (name: string, points: Points, reserve = 0): boolean => {
    rows = Math.max(rows, points.count + 1);
    if (rows * (columns.length + 1 + reserve) > MAX_CHART_CELLS) return false;
    columns.push({ name, points });
    return true;
  };
  if (withAxes) {
    for (const [index, { node, axis }] of series.entries()) {
      const name = seriesName(node) || `Series ${index + 1}`;
      const dimensions: [string, string][] = [['xVal', 'X'], ['yVal', 'Y']];
      if (axis === 'bubbleChart') dimensions.push(['bubbleSize', 'Size']);
      for (const [field, label] of dimensions) {
        const points = cachedPoints(child(node, C, field));
        if (!points || !add(`${name} (${label})`, points)) return;
      }
    }
  } else {
    let categories: Points | undefined;
    for (const { node } of series) {
      const field = child(node, C, 'cat');
      if (field) {
        const points = cachedPoints(field);
        if (!points || categories && !samePoints(categories, points)) return;
        categories = points;
      }
      const values = cachedPoints(child(node, C, 'val'));
      if (!values || !add(seriesName(node), values, 1)) return;
    }
    columns.unshift({ name: '', points: categories ?? { count: 0, values: new Map() } });
  }
  return columns;
}

export function chartTitle(root: XmlNode): string {
  const ns = root.ns === CX ? CX : C;
  const title = child(child(root, ns, 'chart'), ns, 'title'), tx = child(title, ns, 'tx');
  const rich = child(tx, ns, 'rich');
  if (rich) {
    return children(rich, A, 'p').map(paragraph => paragraphText(paragraph)).join(' ').trim();
  }
  return (ns === CX ? child(child(tx, CX, 'txData'), CX, 'v')?.text : cachedPoints(tx)?.values.get(0))?.trim() ?? '';
}

export function chartTable(root: XmlNode, page: number, box: PptxBox | null, sourceObject: string): PptxTable | undefined {
  const plot = child(child(root, C, 'chart'), C, 'plotArea');
  const series: Series[] = [];
  for (const chart of plot?.children ?? []) {
    if (!isNamespace(chart.ns, C) || !SERIES_CHARTS.has(chart.local)) continue;
    for (const node of children(chart, C, 'ser')) {
      if (series.length >= MAX_CHART_CELLS) return;
      series.push({ node, axis: POINT_CHARTS.has(chart.local) ? chart.local : undefined });
    }
  }
  if (!series.length) return;
  const columns = chartColumns(series);
  if (!columns) return;
  let rows = 0;
  for (const column of columns) rows = Math.max(rows, column.points.count);
  if (!rows || (rows + 1) * columns.length > MAX_CHART_CELLS || !columns.some(column => column.points.values.size)) return;
  const cells: PptxTableCell[] = [];
  for (let row = 0; row <= rows; row++) for (const [col, column] of columns.entries()) {
    const text = row === 0 ? column.name : column.points.values.get(row - 1) ?? '';
    cells.push(tableCell(row, col, text, 1, 1, { row_header: row > 0 && col === 0 && !series[0]!.axis,
      sourceObject: `${sourceObject}/r${row + 1}c${col + 1}` }));
  }
  return tableRecord(page, box, rows + 1, columns.length, cells, sourceObject, {
    reconstruction: { method: 'chart-series-data' }, geometryTrusted: false,
  });
}
