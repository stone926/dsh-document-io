import type { ChartSeriesFacts, ChartSettings } from './chart-analysis.js';
import { formatCachedValue, percentMagnitude } from './chart-series.js';

const fields = new Map([['xVal', 'X'], ['yVal', 'Y'], ['cat', 'category'], ['bubbleSize', 'size']]);
const enabled = (value?: string) => value === '1' || value === 'true';
const words = (value: string) => value.replace(/([a-z])([A-Z])/gu, (_, a, b) => a + ' ' + b.toLowerCase());
const trends = new Map([['exp', 'exponential'], ['log', 'logarithmic'], ['poly', 'polynomial'],
  ['movingAvg', 'moving average'], ['power', 'power'], ['linear', 'linear']]);
const positions = new Map([['ctr', 'center'], ['b', 'below'], ['t', 'above'], ['l', 'left'], ['r', 'right'],
  ['inBase', 'inside base'], ['inEnd', 'inside end'], ['outEnd', 'outside end'], ['bestFit', 'best fit']]);
const labels = new Map([['showVal', 'value'], ['showCatName', 'category'], ['showSerName', 'series'],
  ['showPercent', 'percent'], ['showBubbleSize', 'bubble size'], ['showLegendKey', 'legend key']]);

export function trendText(trend: ChartSettings) {
  const { trendlineType, dispEq, dispRSqr, order, period, intercept, forward, backward } = trend;
  const display = [enabled(dispEq) && 'equation', enabled(dispRSqr) && 'R²'].filter(Boolean);
  return [trendlineType && (trends.get(trendlineType) ?? words(trendlineType)), 'trend', order && 'degree ' + order,
    period && 'period ' + period, intercept && 'intercept ' + intercept, forward && 'forward ' + forward,
    backward && 'backward ' + backward, display.length && '(' + display.join(' + ') + ' shown)'].filter(Boolean).join(' ');
}

export function errorText(fields: ChartSettings, percent: boolean) {
  const { errDir, errBarType, errValType, val, minus, plus, noEndCap } = fields;
  const sign = errBarType === 'both' ? '±' : errBarType === 'plus' ? '+' : errBarType === 'minus' ? '−' : '';
  const amount = val && percent && errValType === 'fixedVal' ? percentMagnitude(val) : undefined;
  let quantity: string;
  switch (errValType) {
    case 'fixedVal': quantity = amount ? amount + ' pp' : val ?? 'fixed value unknown'; break;
    case 'percentage': quantity = (val ?? '?') + '%'; break;
    case 'stdDev': quantity = (val ?? '1') + ' SD'; break;
    case 'stdErr': quantity = 'standard error'; break;
    case 'cust': quantity = [minus && '−' + minus, plus && '+' + plus].filter(Boolean).join(' ') || 'custom'; break;
    default: quantity = [errValType && words(errValType), val].filter(Boolean).join(' ') || 'unspecified';
  }
  return [errDir?.toUpperCase(), 'error', (errValType === 'cust' ? '' : sign) + quantity,
    enabled(noEndCap) && 'without caps'].filter(Boolean).join(' ');
}

function labelText(settings: ChartSettings, inherited?: ChartSettings) {
  const label = { ...inherited, ...settings };
  if (enabled(label.delete)) return 'hidden';
  const flags: string[] = [];
  for (const [key, text] of labels) if (enabled(label[key])) flags.push(text);
  const position = label.dLblPos;
  return [label.caption && JSON.stringify(label.caption), flags.join(' + '), position && (positions.get(position) ?? words(position))]
    .filter(Boolean).join(' ');
}

// Chart point references use the original sequence within one series. Aligned
// table row numbers may refer to a different series' categories.
export function pointDetails(item: ChartSeriesFacts, date1904 = false) {
  if (!item.missing && !item.empty && !item.labels && !item.pointLabels?.length && !item.subtotals?.length
      && !item.dimensions?.some(d => d.differences?.length)) return [];
  const captions = item.dimensions?.find(d => d.field === 'cat' || d.field === 'xVal');
  const names = new Map<number, string>();
  const seen = new Set<string>(), repeated = new Set<string>();
  for (const [i, text] of captions?.points ?? []) {
    const label = formatCachedValue(text, captions?.format, date1904);
    if (!label) continue;
    names.set(i, label);
    if (seen.has(label)) repeated.add(label);
    seen.add(label);
  }
  const point = (index: number) => {
    if (!Number.isSafeInteger(index) || index < 0) return 'unknown point';
    const name = names.get(index), position = 'point ' + (index + 1);
    if (!name || name.length > 60) return position;
    const text = /[,·|"\[\]]/u.test(name) ? '“' + name + '”' : name;
    return repeated.has(name) ? text + ' (' + position + ')' : text;
  };
  const parts: string[] = [];
  for (const dimension of item.dimensions ?? []) {
    const diff = dimension.differences;
    if (!diff?.length) continue;
    const field = fields.get(dimension.field);
    parts.push((field ? field + ' ' : '') + 'cache/cell mismatch ' +
      diff.slice(0, 3).map(d => point(d.index) + ' (' + d.cache + ' vs ' + d.cell + ')').join(', ') +
      (diff.length > 3 ? ' (+' + (diff.length - 3) + ')' : ''));
  }
  if (item.labels) {
    const text = labelText(item.labels);
    if (text) parts.push('labels ' + text);
  }
  const overrides = new Map<string, string[]>();
  for (const label of item.pointLabels ?? []) {
    const text = labelText(label, item.labels);
    if (!text || item.labels && text === labelText(item.labels)) continue;
    const values = overrides.get(text) ?? [];
    values.push(point(Number(label.idx)));
    overrides.set(text, values);
  }
  for (const [label, points] of overrides) parts.push('label ' + label + ' at ' + points.join(', '));
  if (item.subtotals?.length) parts.push('subtotals at ' + item.subtotals.map(point).join(', '));
  const values = item.dimensions?.find(d => d.field === 'val' || d.field === 'yVal');
  if (values && (item.missing || item.empty)) {
    const byIndex = new Map(values.points);
    const missing: string[] = [], empty: string[] = [];
    for (let i = 0; i < values.count && (missing.length < Math.min(3, item.missing ?? 0)
      || empty.length < Math.min(3, item.empty ?? 0)); i++) {
      if (!byIndex.has(i) && missing.length < 3) missing.push(point(i));
      else if (byIndex.get(i) === '' && empty.length < 3) empty.push(point(i));
    }
    const report = (count: number, list: string[], kind: string) => count + ' ' + kind
      + (list.length ? ' (' + list.join(', ') + (count > list.length ? ', …' : '') + ')' : '');
    if (item.missing) parts.push(report(item.missing, missing, 'missing'));
    if (item.empty) parts.push(report(item.empty, empty, 'empty'));
  } else {
    if (item.missing) parts.push(item.missing + ' missing');
    if (item.empty) parts.push(item.empty + ' empty');
  }
  return parts;
}
