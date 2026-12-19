import { analysisFor, axisFacts, axisPosition, chartExSubtotals, seriesFacts, type ChartAnalysis, type ChartAxis,
  type ChartDimension, type ChartSeriesFacts } from './chart-analysis.js';
import { DEFAULT_CONFIG, positiveConfigValue } from '../config.js';
import { A, C, CX, child, children, descendants, get, isNamespace, xmlInteger } from '../pptx/pptx-xml.js';
import type { XmlNode } from '../word/word-xml.js';

const POINT_CHARTS = new Set(['scatterChart', 'bubbleChart']);
const SERIES_CHARTS = new Set(['areaChart', 'area3DChart', 'barChart', 'bar3DChart', 'doughnutChart', 'lineChart', 'line3DChart',
  'ofPieChart', 'pieChart', 'pie3DChart', 'radarChart', 'stockChart', 'surfaceChart', 'surface3DChart', ...POINT_CHARTS]);

const CHART_TYPE_LABELS: Readonly<Record<string, string>> = {
  areaChart: 'area',
  area3DChart: 'area',
  barChart: 'bar',
  bar3DChart: 'bar',
  doughnutChart: 'doughnut',
  lineChart: 'line',
  line3DChart: 'line',
  ofPieChart: 'ofPie',
  pieChart: 'pie',
  pie3DChart: 'pie',
  radarChart: 'radar',
  scatterChart: 'scatter',
  bubbleChart: 'bubble',
  stockChart: 'stock',
  surfaceChart: 'surface',
  surface3DChart: 'surface',
};

const BUILTIN_UNIT_LABELS: Readonly<Record<string, string>> = {
  hundreds: 'hundreds',
  thousands: 'thousands',
  tenThousands: '10k',
  hundredThousands: '100k',
  millions: 'millions',
  tenMillions: '10M',
  hundredMillions: '100M',
  billions: 'billions',
  trillions: 'trillions',
};

const NUMERIC_TEXT = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/u;

export interface ChartFormulaRange {
  sheet?: string;
  firstRow: number;
  firstCol: number;
  lastRow: number;
  lastCol: number;
}

export interface ResolvedChartFormulaValues {
  values: string[];
  formatCode?: string;
}

export type OoxmlChartFormulaResolver = (formula: string, maxCells: number) => ResolvedChartFormulaValues | undefined;

export interface OoxmlChartOptions {
  maxChartCells?: number;
  date1904?: boolean;
  resolveFormula?: OoxmlChartFormulaResolver;
}

export type OoxmlChartAxisInfo = ChartAxis;

export interface OoxmlChartData {
  columns: string[];
  rows: string[][];
  hasCategoryAxis: boolean;
  chartTypes: string[];
  grouping?: string;
  axes?: OoxmlChartAxisInfo[];
  analysis?: ChartAnalysis;
  valueSource?: 'cache' | 'formula-fallback';
  formulas?: string[];
}

interface Points {
  raw?: Map<number, string>;
  count: number;
  values: Map<number, string>;
  formatCode?: string;
}

interface Series {
  kind: string;
  group: XmlNode;
  node: XmlNode;
  axis?: string;
}

interface Column {
  name: string;
  points: Points;
}

function stripFormatLiterals(formatCode: string): string {
  const firstSection = formatCode.split(';')[0] ?? formatCode;
  return firstSection
    .replace(/"[^"]*"/gu, '')
    .replace(/\\./gu, '')
    .replace(/\[[^\]]*\]/gu, '');
}

function isPercentFormat(formatCode: string | undefined): boolean {
  if (!formatCode) return false;
  const cleaned = stripFormatLiterals(formatCode);
  return cleaned.includes('%') && !/[ydhHsS]/u.test(cleaned);
}

function isDateFormat(formatCode: string | undefined): boolean {
  if (!formatCode) return false;
  const cleaned = stripFormatLiterals(formatCode);
  if (cleaned.includes('%') || cleaned.includes('#')) return false;
  return /yy/iu.test(cleaned) && /[md]/iu.test(cleaned);
}

function formatExcelDate(serial: number, formatCode: string, date1904: boolean): string | undefined {
  if (!Number.isFinite(serial) || serial < 1 || serial > 2_958_465) return undefined;
  const wholeDays = Math.floor(serial);
  const fraction = serial - wholeDays;
  let utcMs: number;
  if (date1904) {
    utcMs = Date.UTC(1904, 0, 1) + wholeDays * 86_400_000;
  } else {
    // Excel 1900 leap-year bug: serial 60 is the non-existent 1900-02-29.
    const adjusted = wholeDays >= 60 ? wholeDays - 1 : wholeDays;
    utcMs = Date.UTC(1899, 11, 31) + adjusted * 86_400_000;
  }
  const dt = new Date(utcMs);
  if (!Number.isFinite(dt.getTime())) return undefined;
  const yyyy = String(dt.getUTCFullYear()).padStart(4, '0');
  const mm = String(dt.getUTCMonth() + 1).padStart(2, '0');
  const dd = String(dt.getUTCDate()).padStart(2, '0');
  const cleaned = stripFormatLiterals(formatCode);
  if (fraction > 1e-9 && /[hHsS]/u.test(cleaned)) {
    const totalSeconds = Math.round(fraction * 86_400);
    const hh = String(Math.floor(totalSeconds / 3600) % 24).padStart(2, '0');
    const mi = String(Math.floor((totalSeconds % 3600) / 60)).padStart(2, '0');
    const ss = String(totalSeconds % 60).padStart(2, '0');
    return `${yyyy}-${mm}-${dd}T${hh}:${mi}:${ss}`;
  }
  return `${yyyy}-${mm}-${dd}`;
}

function formatPercent(value: number, formatCode: string): string {
  const cleaned = stripFormatLiterals(formatCode);
  const dot = cleaned.indexOf('.');
  let decimals: number | undefined;
  if (dot >= 0) {
    const frac = cleaned.slice(dot + 1).match(/^[0#]+/u)?.[0] ?? '';
    decimals = Math.min(6, frac.length);
  }
  const scaled = value * 100;
  if (decimals !== undefined) {
    return `${Number(scaled.toFixed(decimals))}%`;
  }
  return `${Number(scaled.toPrecision(12))}%`;
}

function formatCachedValue(raw: string, formatCode: string | undefined, date1904: boolean): string {
  if (!formatCode || !raw || !NUMERIC_TEXT.test(raw.trim())) return raw;
  const num = Number(raw.trim());
  if (!Number.isFinite(num)) return raw;
  if (isPercentFormat(formatCode)) return formatPercent(num, formatCode);
  if (isDateFormat(formatCode)) return formatExcelDate(num, formatCode, date1904) ?? raw;
  return raw;
}

function columnLettersToNumber(letters: string): number {
  let col = 0;
  for (let i = 0; i < letters.length; i++) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  return col;
}

export function parseChartFormulaRange(formula: string): ChartFormulaRange | undefined {
  const trimmed = formula.trim().replace(/^=/, '').trim();
  if (!trimmed || trimmed.includes(',') || trimmed.includes('[') || trimmed.includes(']')) return undefined;
  let sheet: string | undefined;
  let refPart = trimmed;
  const bang = trimmed.lastIndexOf('!');
  if (bang >= 0) {
    const rawSheet = trimmed.slice(0, bang).trim();
    refPart = trimmed.slice(bang + 1).trim();
    if (!rawSheet) return undefined;
    if (rawSheet.startsWith("'") && rawSheet.endsWith("'") && rawSheet.length >= 2) {
      sheet = rawSheet.slice(1, -1).replace(/''/g, "'");
    } else {
      sheet = rawSheet;
    }
  }
  const match = /^\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})(?::\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6}))?$/u.exec(refPart);
  if (!match) return undefined;
  const colA = columnLettersToNumber(match[1]!.toUpperCase());
  const rowA = Number(match[2]);
  const colB = match[3] ? columnLettersToNumber(match[3].toUpperCase()) : colA;
  const rowB = match[4] ? Number(match[4]) : rowA;
  if (colA < 1 || colA > 16384 || colB < 1 || colB > 16384 || rowA < 1 || rowA > 1_048_576 || rowB < 1 || rowB > 1_048_576) {
    return undefined;
  }
  return {
    ...(sheet !== undefined ? { sheet } : {}),
    firstRow: Math.min(rowA, rowB),
    firstCol: Math.min(colA, colB),
    lastRow: Math.max(rowA, rowB),
    lastCol: Math.max(colA, colB),
  };
}

export interface ChartLookupCell {
  address: string;
  value?: unknown;
  cachedValue?: unknown;
  cached?: { value?: unknown };
  recalculated?: { value?: unknown };
  numberFormat?: string;
}

export function chartLookupValue(cell?: ChartLookupCell) {
  return cell?.recalculated?.value ?? cell?.value ?? cell?.cached?.value ?? cell?.cachedValue;
}

export interface ChartLookupSheet {
  name: string;
  cells?: readonly ChartLookupCell[];
}

export function createWorkbookFormulaResolver(
  sheets: readonly ChartLookupSheet[],
  defaultSheetName?: string,
): OoxmlChartFormulaResolver {
  const cellIndexBySheet = new Map<string, Map<string, ChartLookupCell>>();
  const canonicalSheetName = new Map<string, string>();
  for (const sheet of sheets) {
    canonicalSheetName.set(sheet.name.toLowerCase(), sheet.name);
  }
  const indexFor = (sheetName: string): Map<string, ChartLookupCell> | undefined => {
    const canonical = canonicalSheetName.get(sheetName.toLowerCase());
    if (!canonical) return undefined;
    let map = cellIndexBySheet.get(canonical);
    if (!map) {
      map = new Map();
      const sheet = sheets.find(s => s.name === canonical);
      for (const cell of sheet?.cells ?? []) map.set(cell.address.toUpperCase(), cell);
      cellIndexBySheet.set(canonical, map);
    }
    return map;
  };
  const colName = (col: number): string => {
    let n = col;
    let out = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      out = String.fromCharCode(65 + rem) + out;
      n = Math.floor((n - 1) / 26);
    }
    return out;
  };
  return (formula, maxCells) => {
    const parsed = parseChartFormulaRange(formula);
    if (!parsed) return undefined;
    const sheetName = parsed.sheet ?? defaultSheetName ?? (sheets.length === 1 ? sheets[0]!.name : undefined);
    if (!sheetName) return undefined;
    const cells = indexFor(sheetName);
    if (!cells) return undefined;
    const rows = parsed.lastRow - parsed.firstRow + 1;
    const cols = parsed.lastCol - parsed.firstCol + 1;
    if (rows * cols > maxCells) return undefined;
    const values: string[] = [];
    let formatCode: string | undefined;
    const multiRow = rows > 1 && cols > 1;
    for (let r = parsed.firstRow; r <= parsed.lastRow; r++) {
      if (multiRow) {
        const parts: string[] = [];
        for (let c = parsed.firstCol; c <= parsed.lastCol; c++) {
          const cell = cells.get(`${colName(c)}${r}`);
          const val = chartLookupValue(cell);
          if (val !== undefined && val !== null && String(val) !== '') parts.push(String(val));
        }
        values.push(parts.join(' / '));
      } else {
        for (let c = parsed.firstCol; c <= parsed.lastCol; c++) {
          const cell = cells.get(`${colName(c)}${r}`);
          const val = chartLookupValue(cell);
          if (!formatCode && typeof cell?.numberFormat === 'string' && cell.numberFormat && cell.numberFormat !== 'General') {
            formatCode = cell.numberFormat;
          }
          values.push(val === undefined || val === null ? '' : String(val));
        }
      }
    }
    if (!values.some(v => v !== '')) return undefined;
    return { values, ...(formatCode ? { formatCode } : {}) };
  };
}

function fieldFormula(field: XmlNode | undefined): string | undefined {
  const refNode = child(field, C, 'numRef') ?? child(field, C, 'strRef') ?? child(field, C, 'multiLvlStrRef');
  const text = child(refNode, C, 'f')?.text?.trim();
  return text || undefined;
}

export function collectOoxmlChartFormulas(root: XmlNode): string[] {
  const formulas: string[] = [];
  const seen = new Set<string>();
  const add = (value: string | undefined) => {
    const trimmed = value?.trim();
    if (!trimmed || seen.has(trimmed)) return;
    seen.add(trimmed);
    formulas.push(trimmed);
  };
  const ns = root.ns === CX ? CX : C;
  for (const f of descendants(root, ns, 'f')) add(f.text);
  return formulas;
}

export function ooxmlChartNeedsFormulaFallback(root: XmlNode): boolean {
  if (root.ns === CX) {
    for (const dim of descendants(root, CX, 'numDim')) {
      if (!children(dim, CX, 'lvl').length && child(dim, CX, 'f')?.text?.trim()) return true;
    }
    for (const dim of descendants(root, CX, 'strDim')) {
      if (!children(dim, CX, 'lvl').length && child(dim, CX, 'f')?.text?.trim()) return true;
    }
    return false;
  }
  for (const ref of descendants(root, C, 'numRef')) {
    if (!child(ref, C, 'numCache') && child(ref, C, 'f')?.text?.trim()) return true;
  }
  for (const ref of descendants(root, C, 'strRef')) {
    if (!child(ref, C, 'strCache') && child(ref, C, 'f')?.text?.trim()) return true;
  }
  return false;
}

function indexedPoints(
  node: XmlNode,
  count: number | undefined,
  maxCells: number,
  formatCode: string | undefined,
  date1904: boolean,
  ns: string = C,
): Points | undefined {
  const values = new Map<number, string>();
  const raw = formatCode ? new Map<number, string>() : undefined;
  let length = 0;
  for (const point of children(node, ns, 'pt')) {
    const index = xmlInteger(get(point, 'idx'));
    if (index === undefined || index < 0 || index >= (count ?? maxCells) || values.has(index)) return;
    const rawText = ns === CX ? (point.text ?? '') : (child(point, C, 'v')?.text ?? '');
    raw?.set(index, rawText);
    values.set(index, formatCachedValue(rawText, formatCode, date1904));
    length = Math.max(length, index + 1);
  }
  return { count: count ?? length, values, raw, ...(formatCode ? { formatCode } : {}) };
}

interface PointsResolution {
  points: Points;
  fromFormula?: boolean;
}

function cachedPoints(
  field: XmlNode | undefined,
  maxCells: number,
  date1904: boolean,
  resolveFormula?: OoxmlChartFormulaResolver,
): PointsResolution | undefined {
  const cache = child(child(field, C, 'numRef'), C, 'numCache')
    ?? child(child(field, C, 'strRef'), C, 'strCache')
    ?? child(child(field, C, 'multiLvlStrRef'), C, 'multiLvlStrCache')
    ?? child(field, C, 'numLit') ?? child(field, C, 'strLit');
  if (!cache) {
    const formula = fieldFormula(field);
    if (!formula || !resolveFormula) return;
    const resolved = resolveFormula(formula, maxCells);
    if (!resolved || !resolved.values.length || resolved.values.length > maxCells) return;
    const values = new Map<number, string>();
    const original = new Map<number, string>();
    for (let i = 0; i < resolved.values.length; i++) {
      const raw = resolved.values[i]!;
      if (raw !== '') original.set(i, raw);
      if (raw !== '') values.set(i, formatCachedValue(raw, resolved.formatCode, date1904));
    }
    return {
      points: { count: resolved.values.length, raw: original, values, ...(resolved.formatCode ? { formatCode: resolved.formatCode } : {}) },
      fromFormula: true,
    };
  }
  const formatCode = child(cache, C, 'formatCode')?.text?.trim() || undefined;
  const countNode = child(cache, C, 'ptCount'), count = xmlInteger(get(countNode, 'val'));
  if (countNode && (count === undefined || count < 0 || count > maxCells)) return;
  const levels = children(cache, C, 'lvl');
  if (!levels.length) {
    const pts = indexedPoints(cache, count, maxCells, formatCode, date1904);
    return pts ? { points: pts } : undefined;
  }
  if (count === undefined || count * levels.length > maxCells) return;
  const paths = new Map<number, string>();
  for (const [depth, level] of levels.reverse().entries()) {
    const indexed = indexedPoints(level, count, maxCells, undefined, date1904);
    if (!indexed) return;
    let group = '';
    for (let row = 0; row < count; row++) {
      group = indexed.values.get(row) ?? (depth < levels.length - 1 ? group : '');
      const prior = paths.get(row);
      if (group) paths.set(row, prior ? prior + ' / ' + group : group);
    }
  }
  return { points: { count, values: paths } };
}

function seriesName(series: XmlNode, maxCells: number, date1904: boolean, resolveFormula?: OoxmlChartFormulaResolver): string {
  const field = child(series, C, 'tx');
  return child(field, C, 'v')?.text || cachedPoints(field, maxCells, date1904, resolveFormula)?.points.values.get(0) || '';
}

function samePoints(a: Points, b: Points): boolean {
  if (a.count !== b.count || a.values.size !== b.values.size) return false;
  for (const [index, value] of a.values) if (b.values.get(index) !== value) return false;
  return true;
}

function plainRichParagraph(paragraph: XmlNode): string {
  const parts: string[] = [];
  for (const node of descendants(paragraph, A, 't')) {
    if (node.text) parts.push(node.text);
  }
  return parts.join('');
}

function extractTxTitle(
  tx: XmlNode | undefined,
  ns: string,
  formatParagraph: (paragraph: XmlNode) => string = plainRichParagraph,
  resolveFormula?: OoxmlChartFormulaResolver,
): string {
  if (!tx) return '';
  const rich = child(tx, ns, 'rich');
  if (rich) {
    return children(rich, A, 'p').map(paragraph => formatParagraph(paragraph)).join(' ').trim();
  }
  if (ns === CX) {
    const direct = child(child(tx, CX, 'txData'), CX, 'v')?.text?.trim();
    if (direct) return direct;
    const f = child(child(tx, CX, 'txData'), CX, 'f')?.text?.trim();
    return (f && resolveFormula?.(f, 16)?.values[0]?.trim()) || '';
  }
  return cachedPoints(tx, Number.MAX_SAFE_INTEGER, false, resolveFormula)?.points.values.get(0)?.trim() ?? '';
}

function extractChartAxes(plot: XmlNode | undefined): OoxmlChartAxisInfo[] {
  if (!plot) return [];
  const axes: OoxmlChartAxisInfo[] = [];
  for (const node of plot.children) {
    if (!isNamespace(node.ns, C)) continue;
    let role: OoxmlChartAxisInfo['role'] | undefined;
    if (node.local === 'catAx') role = 'category';
    else if (node.local === 'dateAx') role = 'date';
    else if (node.local === 'serAx') role = 'series';
    else if (node.local === 'valAx') role = 'value';
    if (!role) continue;
    const title = extractTxTitle(child(child(node, C, 'title'), C, 'tx'), C) || undefined;
    const dispUnits = child(node, C, 'dispUnits');
    const customLabel = extractTxTitle(child(child(dispUnits, C, 'dispUnitsLbl'), C, 'tx'), C) || undefined;
    const builtIn = get(child(dispUnits, C, 'builtInUnit'), 'val');
    const customUnit = get(child(dispUnits, C, 'custUnit'), 'val');
    const unit = customLabel
      ?? (builtIn ? (BUILTIN_UNIT_LABELS[builtIn] ?? builtIn) : undefined)
      ?? (customUnit ? `x${customUnit}` : undefined);
    axes.push({ role, ...axisFacts(node), title, unit });
  }
  return axes;
}

function extractChartExAxes(plot: XmlNode | undefined): OoxmlChartAxisInfo[] {
  if (!plot) return [];
  const axes: OoxmlChartAxisInfo[] = [];
  for (const axis of children(plot, CX, 'axis')) {
    const isVal = Boolean(child(axis, CX, 'valScaling'));
    const title = extractTxTitle(child(child(axis, CX, 'title'), CX, 'tx'), CX) || undefined;
    const rawUnit = get(child(axis, CX, 'units'), 'unit');
    const unit = rawUnit && rawUnit !== 'none' ? (BUILTIN_UNIT_LABELS[rawUnit] ?? rawUnit) : undefined;
    axes.push({ role: isVal ? 'value' : 'category', id: get(axis, 'id'), position: get(axis, 'pos'),
      format: get(child(axis, CX, 'numFmt'), 'formatCode'), title, unit });
  }
  return axes;
}

function alignCategorySeries(
  catSeries: { name: string; cat?: Points; val: Points }[],
  maxCells: number,
): Column[] | undefined {
  // Fast path: all series share identical category arrays or have no categories.
  let sharedCat: Points | undefined;
  let uniform = true;
  for (const item of catSeries) {
    if (!item.cat) continue;
    if (!sharedCat) sharedCat = item.cat;
    else if (!samePoints(sharedCat, item.cat)) {
      uniform = false;
      break;
    }
  }
  if (uniform) {
    const columns: Column[] = [{ name: '', points: sharedCat ?? { count: 0, values: new Map() } }];
    let rows = (sharedCat?.count ?? 0) + 1;
    for (const item of catSeries) {
      rows = Math.max(rows, item.val.count + 1);
      if (rows * (columns.length + 1) > maxCells) return undefined;
      columns.push({ name: item.name, points: item.val });
    }
    return columns;
  }

  // Match the nth occurrence of a label to its nth occurrence in other
  // series. Missing categories have no cross-series identity.
  const slots = new Map<string, number[]>();
  const captions = new Map<number, string>();
  const columns: Column[] = [];
  let rows = 0;
  for (const item of catSeries) {
    const occurrences = new Map<string, number>();
    const aligned = new Map<number, string>();
    const count = Math.max(item.cat?.count ?? 0, item.val.count);
    for (let i = 0; i < count; i++) {
      const label = item.cat?.values.get(i);
      let row: number | undefined;
      if (label) {
        const n = occurrences.get(label) ?? 0;
        occurrences.set(label, n + 1);
        const group = slots.get(label) ?? [];
        row = group[n];
        if (row === undefined) {
          row = rows++;
          group.push(row);
          captions.set(row, label);
          slots.set(label, group);
        }
      } else row = rows++;
      if ((rows + 1) * (catSeries.length + 1) > maxCells) return undefined;
      const value = item.val.values.get(i);
      if (value !== undefined) aligned.set(row, value);
    }
    columns.push({ name: item.name, points: { count: rows, values: aligned } });
  }
  for (const column of columns) column.points.count = rows;
  return [{ name: '', points: { count: rows, values: captions } }, ...columns];
}

function dimension(field: string, points: Points, source: ChartDimension['source'],
  formula?: string, resolve?: OoxmlChartFormulaResolver): ChartDimension {
  const raw = [...(points.raw ?? points.values)];
  const result: ChartDimension = { field, count: points.count, points: raw, source, formula, format: points.formatCode };
  const cells = source === 'cache' && formula && resolve?.(formula, points.count);
  if (cells) {
    for (const [index, cache] of raw) {
      const cell = cells.values[index];
      // A partial sheet lookup cannot distinguish a blank from an unrequested cell.
      if (cell === undefined || cell === '' || cell === cache) continue;
      if (NUMERIC_TEXT.test(cache) && NUMERIC_TEXT.test(cell) && Number.isFinite(+cell) && +cell === +cache) continue;
      (result.differences ??= []).push({ index, cache, cell });
    }
  }
  return result;
}

function recordDimension(item: ChartSeriesFacts, data: ChartDimension) {
  (item.dimensions ??= []).push(data);
  if (data.field !== 'val' && data.field !== 'yVal') return;
  item.source = data.source;
  const missing = data.count - data.points.length;
  if (missing) item.missing = missing;
  const empty = data.points.reduce((count, [, value]) => count + Number(value === ''), 0);
  if (empty) item.empty = empty;
}

function seriesDimension(field: string, series: XmlNode, result: { points: Points; fromFormula?: boolean },
  resolve?: OoxmlChartFormulaResolver) {
  const node = child(series, C, field);
  const literal = child(node, C, 'numLit') ?? child(node, C, 'strLit');
  return dimension(field, result.points, result.fromFormula ? 'cells' : literal ? 'literal' : 'cache', fieldFormula(node), resolve);
}

function chartColumns(
  series: Series[],
  facts: ChartSeriesFacts[],
  maxCells: number,
  date1904: boolean,
  resolveFormula?: OoxmlChartFormulaResolver,
): { columns: Column[]; hasCategoryAxis: boolean; usedFormulaFallback: boolean } | undefined {
  const catInputs: { name: string; cat?: Points; val: Points }[] = [];
  const pointColumns: Column[] = [];
  let pointRows = 1;
  let usedFormulaFallback = false;

  for (const [index, { node, axis, kind, group }] of series.entries()) {
    const name = seriesName(node, maxCells, date1904, resolveFormula);
    const item = seriesFacts(group, node, name, kind);
    facts.push(item);
    if (axis) {
      const labelBase = name || `Series ${index + 1}`;
      const dimensions: [string, string][] = [['xVal', 'X'], ['yVal', 'Y']];
      if (axis === 'bubbleChart') dimensions.push(['bubbleSize', 'Size']);
      for (const [field, label] of dimensions) {
        const res = cachedPoints(child(node, C, field), maxCells, date1904, resolveFormula);
        if (!res) return undefined;
        if (res.fromFormula) usedFormulaFallback = true;
        recordDimension(item, seriesDimension(field, node, res, resolveFormula));
        const points = res.points;
        pointRows = Math.max(pointRows, points.count + 1);
        if (pointRows * (pointColumns.length + catInputs.length + 2) > maxCells) return undefined;
        pointColumns.push({ name: `${labelBase} (${label})`, points });
      }
    } else {
      const catField = child(node, C, 'cat');
      const catRes = catField ? cachedPoints(catField, maxCells, date1904, resolveFormula) : undefined;
      if (catField && !catRes) return undefined;
      if (catRes?.fromFormula) usedFormulaFallback = true;
      const valRes = cachedPoints(child(node, C, 'val'), maxCells, date1904, resolveFormula);
      if (!valRes) return undefined;
      if (valRes.fromFormula) usedFormulaFallback = true;
      if (catRes) recordDimension(item, seriesDimension('cat', node, catRes, resolveFormula));
      recordDimension(item, seriesDimension('val', node, valRes, resolveFormula));
      catInputs.push({ name, cat: catRes?.points, val: valRes.points });
    }
  }

  if (catInputs.length && !pointColumns.length) {
    const columns = alignCategorySeries(catInputs, maxCells);
    return columns ? { columns, hasCategoryAxis: true, usedFormulaFallback } : undefined;
  }
  if (!catInputs.length && pointColumns.length) {
    return { columns: pointColumns, hasCategoryAxis: false, usedFormulaFallback };
  }
  if (catInputs.length && pointColumns.length) {
    const catCols = alignCategorySeries(catInputs, maxCells);
    if (!catCols) return undefined;
    const totalCols = catCols.length + pointColumns.length;
    const maxRows = Math.max(
      pointRows,
      ...catCols.map(c => c.points.count + 1),
    );
    if (maxRows * totalCols > maxCells) return undefined;
    return { columns: [...catCols, ...pointColumns], hasCategoryAxis: true, usedFormulaFallback };
  }
  return undefined;
}

function extractChartExDimension(
  dim: XmlNode,
  maxCells: number,
  date1904: boolean,
  resolveFormula?: OoxmlChartFormulaResolver,
): PointsResolution | undefined {
  const levels = children(dim, CX, 'lvl');
  if (!levels.length) {
    const f = child(dim, CX, 'f')?.text?.trim();
    if (!f || !resolveFormula) return undefined;
    const resolved = resolveFormula(f, maxCells);
    if (!resolved || !resolved.values.length || resolved.values.length > maxCells) return undefined;
    const values = new Map<number, string>();
    const original = new Map<number, string>();
    for (let i = 0; i < resolved.values.length; i++) {
      const raw = resolved.values[i]!;
      if (raw !== '') original.set(i, raw);
      if (raw !== '') values.set(i, formatCachedValue(raw, resolved.formatCode, date1904));
    }
    return { points: { count: resolved.values.length, raw: original, values }, fromFormula: true };
  }
  if (levels.length === 1) {
    const level = levels[0]!;
    const count = xmlInteger(get(level, 'ptCount'));
    if (count !== undefined && (count < 0 || count > maxCells)) return undefined;
    const formatCode = get(level, 'formatCode') || undefined;
    const pts = indexedPoints(level, count, maxCells, formatCode, date1904, CX);
    return pts ? { points: pts } : undefined;
  }
  let maxCount = 0;
  for (const level of levels) {
    const c = xmlInteger(get(level, 'ptCount')) ?? children(level, CX, 'pt').length;
    if (c < 0 || c > maxCells) return undefined;
    maxCount = Math.max(maxCount, c);
  }
  if (maxCount * levels.length > maxCells) return undefined;
  const paths = new Map<number, string>();
  for (const [depth, level] of levels.slice().reverse().entries()) {
    const formatCode = get(level, 'formatCode') || undefined;
    const indexed = indexedPoints(level, maxCount, maxCells, formatCode, date1904, CX);
    if (!indexed) return undefined;
    let group = '';
    for (let row = 0; row < maxCount; row++) {
      group = indexed.values.get(row) ?? (depth < levels.length - 1 ? group : '');
      const prior = paths.get(row);
      if (group) paths.set(row, prior ? prior + ' / ' + group : group);
    }
  }
  return { points: { count: maxCount, values: paths } };
}

function extractChartExData(
  root: XmlNode,
  maxCells: number,
  date1904: boolean,
  resolveFormula?: OoxmlChartFormulaResolver,
): OoxmlChartData | undefined {
  const dataById = new Map<string, { cat?: Points; val?: Points; size?: Points; dimensions: ChartDimension[] }>();
  let usedFormulaFallback = false;
  const chartData = child(root, CX, 'chartData');
  for (const dataNode of children(chartData, CX, 'data')) {
    const id = get(dataNode, 'id');
    if (!id) continue;
    let cat: Points | undefined;
    let val: Points | undefined;
    let size: Points | undefined;
    const dimensions: ChartDimension[] = [];
    for (const dim of dataNode.children) {
      if (!isNamespace(dim.ns, CX)) continue;
      const type = get(dim, 'type');
      if (dim.local === 'strDim' && (type === 'cat' || !type)) {
        const res = extractChartExDimension(dim, maxCells, date1904, resolveFormula);
        if (res) {
          cat = res.points;
          dimensions.push(dimension('cat', res.points, res.fromFormula ? 'cells' : 'cache', child(dim, CX, 'f')?.text, resolveFormula));
          if (res.fromFormula) usedFormulaFallback = true;
        }
      } else if (dim.local === 'numDim') {
        const res = extractChartExDimension(dim, maxCells, date1904, resolveFormula);
        if (!res) continue;
        if (res.fromFormula) usedFormulaFallback = true;
        dimensions.push(dimension(type || 'val', res.points, res.fromFormula ? 'cells' : 'cache', child(dim, CX, 'f')?.text, resolveFormula));
        if (type === 'cat' && !cat) cat = res.points;
        else if (type === 'size') size = res.points;
        else if (type === 'val' || !type || !val) val = res.points;
      }
    }
    dataById.set(id, { dimensions, ...(cat ? { cat } : {}), ...(val ? { val } : {}), ...(size ? { size } : {}) });
  }

  const plot = child(child(root, CX, 'chart'), CX, 'plotArea');
  const region = child(plot, CX, 'plotAreaRegion');
  const chartTypes: string[] = [];
  const facts: ChartSeriesFacts[] = [];
  const catSeries: { name: string; cat?: Points; val: Points }[] = [];

  for (const [index, series] of children(region, CX, 'series').entries()) {
    const layoutId = get(series, 'layoutId');
    if (layoutId && !chartTypes.includes(layoutId)) chartTypes.push(layoutId);
    const dataId = get(child(series, CX, 'dataId'), 'val');
    const dataset = dataId ? dataById.get(dataId) : undefined;
    if (!dataset?.val) continue;
    const name = extractTxTitle(child(series, CX, 'tx'), CX, plainRichParagraph, resolveFormula) || `Series ${index + 1}`;
    const subtotals = chartExSubtotals(series);
    const item: ChartSeriesFacts = { name, kind: layoutId ?? 'chartEx', index: get(series, 'uniqueId') ?? dataId,
      axes: children(series, CX, 'axisId').flatMap(axis => get(axis, 'val') ?? axis.text ?? []),
      ...(subtotals.length && { subtotals }) };
    for (const field of dataset.dimensions) recordDimension(item, field);
    facts.push(item);
    catSeries.push({ name, cat: dataset.cat, val: dataset.val });
    if (dataset.size) {
      catSeries.push({ name: `${name} (Size)`, cat: dataset.cat, val: dataset.size });
    }
  }
  if (!catSeries.length) return undefined;
  const columns = alignCategorySeries(catSeries, maxCells);
  if (!columns) return undefined;

  let rowCount = 0;
  for (const column of columns) rowCount = Math.max(rowCount, column.points.count);
  if (!rowCount || (rowCount + 1) * columns.length > maxCells || !columns.some(column => column.points.values.size)) {
    return undefined;
  }
  const rows: string[][] = [];
  for (let row = 0; row < rowCount; row++) {
    rows.push(columns.map(column => column.points.values.get(row) ?? ''));
  }
  const axes = extractChartExAxes(plot);
  const formulas = collectOoxmlChartFormulas(root);
  return {
    columns: columns.map(column => column.name),
    rows,
    hasCategoryAxis: true,
    analysis: { series: facts, date1904 },
    chartTypes: chartTypes.length ? chartTypes : ['chartEx'],
    ...(axes.length ? { axes } : {}),
    ...(usedFormulaFallback ? { valueSource: 'formula-fallback' as const } : {}),
    ...(formulas.length ? { formulas } : {}),
  };
}

export function ooxmlChartTitle(
  root: XmlNode,
  formatParagraph: (paragraph: XmlNode) => string = plainRichParagraph,
  resolveFormula?: OoxmlChartFormulaResolver,
): string {
  const ns = root.ns === CX ? CX : C;
  const title = child(child(root, ns, 'chart'), ns, 'title');
  return extractTxTitle(child(title, ns, 'tx'), ns, formatParagraph, resolveFormula);
}

export function formatOoxmlChartSummary(
  data: Pick<OoxmlChartData, 'chartTypes' | 'grouping' | 'axes' | 'analysis'> | undefined,
): string {
  if (!data) return '';
  const parts: string[] = [];
  if (data.chartTypes?.length) {
    const typeText = data.chartTypes.join('+');
    const groupPrefix = data.chartTypes.length === 1 && (data.grouping === 'stacked' || data.grouping === 'percentStacked')
      ? `${data.grouping} `
      : '';
    parts.push(`${groupPrefix}${typeText}`);
  }
  const axes = data.axes ?? [];
  const valueAxes = axes.filter(axis => axis.role === 'value');
  const bound = new Set(data.analysis?.series.flatMap(item => item.axes));
  const ids = new Set<string>(), repeated = new Set<string>();
  for (const axis of axes) if (axis.id) (ids.has(axis.id) ? repeated : ids).add(axis.id);
  for (const axis of axes) {
    if (axis.role === 'value' && axis.id && bound.has(axis.id) && !repeated.has(axis.id)
      && (!axis.cross || (bound.has(axis.cross) && ids.has(axis.cross) && !repeated.has(axis.cross)))) continue;
    const prefix = axis.role === 'category' || axis.role === 'date' ? 'X'
      : axis.role === 'series' ? 'Z' : valueAxes.length === 1 ? 'Y'
      : [axis.id && '#' + axis.id, axisPosition(axis)].filter(Boolean).join(' ') || 'value';
    if (axis.title && axis.unit) parts.push(`${prefix}: ${axis.title} (${axis.unit})`);
    else if (axis.title) parts.push(`${prefix}: ${axis.title}`);
    else if (axis.unit) parts.push(`${prefix}: ${axis.unit}`);
  }
  return parts.join('; ');
}

export function ooxmlChartData(root: XmlNode, options: OoxmlChartOptions = {}): OoxmlChartData | undefined {
  const maxCells = positiveConfigValue(options.maxChartCells, DEFAULT_CONFIG.maxRangeCells);
  const date1904 = options.date1904 === true;
  const resolveFormula = options.resolveFormula;

  if (root.ns === CX) {
    return extractChartExData(root, maxCells, date1904, resolveFormula);
  }

  const plot = child(child(root, C, 'chart'), C, 'plotArea');
  const series: Series[] = [];
  const chartTypes: string[] = [];
  let grouping: string | undefined;

  for (const chart of plot?.children ?? []) {
    if (!isNamespace(chart.ns, C) || !SERIES_CHARTS.has(chart.local)) continue;
    let label = CHART_TYPE_LABELS[chart.local] ?? chart.local;
    if ((chart.local === 'barChart' || chart.local === 'bar3DChart') && get(child(chart, C, 'barDir'), 'val') === 'col') {
      label = 'column';
    }
    if (!chartTypes.includes(label)) chartTypes.push(label);
    const groupVal = get(child(chart, C, 'grouping'), 'val');
    if (!grouping && (groupVal === 'stacked' || groupVal === 'percentStacked')) {
      grouping = groupVal;
    }
    for (const node of children(chart, C, 'ser')) {
      if (series.length >= maxCells) return;
      series.push({ node, group: chart, kind: label, axis: POINT_CHARTS.has(chart.local) ? chart.local : undefined });
    }
  }
  if (!series.length) return;
  const facts: ChartSeriesFacts[] = [];
  const resolved = chartColumns(series, facts, maxCells, date1904, resolveFormula);
  if (!resolved) return;
  const { columns, hasCategoryAxis, usedFormulaFallback } = resolved;
  let rowCount = 0;
  for (const column of columns) rowCount = Math.max(rowCount, column.points.count);
  if (!rowCount || (rowCount + 1) * columns.length > maxCells || !columns.some(column => column.points.values.size)) return;
  const rows: string[][] = [];
  for (let row = 0; row < rowCount; row++) {
    rows.push(columns.map(column => column.points.values.get(row) ?? ''));
  }
  const axes = extractChartAxes(plot);
  const formulas = collectOoxmlChartFormulas(root);
  return {
    columns: columns.map(column => column.name),
    rows,
    hasCategoryAxis,
    analysis: { ...analysisFor(child(root, C, 'chart'), new Set(series.map(item => item.group)), facts), date1904 },
    chartTypes,
    ...(grouping ? { grouping } : {}),
    ...(axes.length ? { axes } : {}),
    ...(usedFormulaFallback ? { valueSource: 'formula-fallback' as const } : {}),
    ...(formulas.length ? { formulas } : {}),
  };
}
