import type { ChartColumn, ChartDimension, ChartSeriesFacts } from './chart-analysis.js';
import type { OoxmlChartFormulaResolver, ResolvedChartFormulaValues } from './ooxml-charts.js';

const NUMERIC_TEXT = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/u;

export interface Points {
  raw?: Map<number, string>;
  count: number;
  values: Map<number, string>;
  formatCode?: string;
}

export interface CategorySeries {
  name: string;
  cat?: Points;
  val: Points;
  binding: ChartColumn;
}

export interface Column {
  binding: ChartColumn;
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

export function isPercentFormat(formatCode: string | undefined): boolean {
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

// Move the decimal point in the saved number. Formatting a small ratio to
// the axis tick precision would turn meaningful nonzero points into zero.
export function percentMagnitude(value: string): string | undefined {
  const raw = value.trim();
  if (!NUMERIC_TEXT.test(raw) || !Number.isFinite(Number(raw))) return;
  const [mantissa, exponent] = raw.replace(/^[+-]/u, '').split(/[eE]/u);
  const [whole, fraction = ''] = mantissa!.split('.');
  const digits = whole! + fraction;
  const shift = Number(exponent ?? '0');
  if (!Number.isInteger(shift) || Math.abs(shift) > 324) return;
  const position = whole!.length + shift + 2;
  const integral = (position <= 0 ? '0' : digits.slice(0, position).padEnd(position, '0')).replace(/^0+(?=\d)/u, '');
  const fractionDigits = (position < 0 ? '0'.repeat(-position) : '') + digits.slice(Math.max(position, 0));
  let end = fractionDigits.length;
  while (end && fractionDigits[end - 1] === '0') end--;
  const tail = fractionDigits.slice(0, end);
  return (raw.startsWith('-') ? '-' : '') + integral + (tail ? '.' + tail : '');
}

export function formatCachedValue(raw: string, formatCode: string | undefined, date1904: boolean): string {
  if (!formatCode || !raw || !NUMERIC_TEXT.test(raw.trim())) return raw;
  const num = Number(raw.trim());
  if (!Number.isFinite(num)) return raw;
  if (isPercentFormat(formatCode)) {
    const percent = percentMagnitude(raw);
    return percent === undefined ? raw : percent + '%';
  }
  if (isDateFormat(formatCode)) return formatExcelDate(num, formatCode, date1904) ?? raw;
  return raw;
}

function samePoints(a: Points, b: Points): boolean {
  if (a.count !== b.count || a.values.size !== b.values.size) return false;
  for (const [index, value] of a.values) if (b.values.get(index) !== value) return false;
  return true;
}

export function alignCategorySeries(
  catSeries: CategorySeries[],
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
    const columns: Column[] = [{ name: '', binding: { field: sharedCat ? 'cat' : 'ordinal' }, points: sharedCat ?? { count: 0, values: new Map() } }];
    let rows = (sharedCat?.count ?? 0) + 1;
    for (const item of catSeries) {
      rows = Math.max(rows, item.val.count + 1);
      if (rows * (columns.length + 1) > maxCells) return undefined;
      columns.push({ name: item.name, binding: item.binding, points: item.val });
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
    columns.push({ name: item.name, binding: item.binding, points: { count: rows, values: aligned } });
  }
  for (const column of columns) column.points.count = rows;
  return [{ name: '', binding: { field: 'cat' }, points: { count: rows, values: captions } }, ...columns];
}

export function dimension(field: string, points: Points, source: ChartDimension['source'],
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

export function recordDimension(item: ChartSeriesFacts, data: ChartDimension) {
  (item.dimensions ??= []).push(data);
  if (data.field !== 'val' && data.field !== 'yVal') return;
  item.source = data.source;
  const missing = data.count - data.points.length;
  if (missing) item.missing = missing;
  const empty = data.points.reduce((count, [, value]) => count + Number(value === ''), 0);
  if (empty) item.empty = empty;
}

export function cellPoints(resolved: ResolvedChartFormulaValues, date1904: boolean): Points {
  const values = new Map<number, string>(), original = new Map<number, string>();
  for (const [index, raw] of resolved.values.entries()) {
    if (raw === '') continue;
    original.set(index, raw);
    values.set(index, formatCachedValue(raw, resolved.formatCode, date1904));
  }
  return { count: resolved.values.length, raw: original, values, formatCode: resolved.formatCode };
}

export function chartTable(columns: readonly Column[], maxCells: number) {
  let rowCount = 0;
  for (const column of columns) rowCount = Math.max(rowCount, column.points.count);
  if (!rowCount || (rowCount + 1) * columns.length > maxCells || !columns.some(column => column.points.values.size)) return;
  const rows: string[][] = [];
  for (let row = 0; row < rowCount; row++) {
    rows.push(columns.map(column => column.points.values.get(row) ?? ''));
  }
  return { columns: columns.map(column => column.name), rows };
}
