import type { ChartAnalysis, ChartAxis, ChartSeriesFacts } from './chart-analysis.js';
import { isPercentFormat } from './chart-series.js';

export interface ChartData {
  title?: string;
  embedded?: boolean;
  grouping?: string;
  chartTypes?: string[];
  axes?: ChartAxis[];
  analysis?: ChartAnalysis;
}

const positions = new Map([['l', 'left'], ['r', 'right'], ['t', 'top'], ['b', 'bottom']]);
const horizontal = (axis: ChartAxis) => axis.position === 'b' || axis.position === 't';
const vertical = (axis: ChartAxis) => axis.position === 'l' || axis.position === 'r';

export function axisName(axis: ChartAxis) {
  const free = positions.get(axis.position ?? '');
  const role = axis.role === 'value' ? 'value' : axis.role;
  const caption = [axis.title, axis.unit && '(' + axis.unit + ')'].filter(Boolean).join(' ');
  const format = axis.format && axis.format !== 'General' &&
    (isPercentFormat(axis.format) ? '%' : axis.format);
  return [(free || role) + ' axis', caption, format && '(' + format + ')',
    axis.role === 'date' && free && 'date', axis.logBase && 'log base ' + axis.logBase, axis.reversed && 'reversed']
    .filter(Boolean).join(' ');
}

export function seriesKind(kind: string, grouping?: string) {
  const stacked = grouping === 'percentStacked' ? '100% stacked ' : grouping === 'stacked' ? 'stacked ' : '';
  return stacked + (kind === 'ofPie' ? 'split pie' : kind === 'chartEx' ? 'chart' : kind);
}

// Keep bindings in one plot. A shared category axis can cross the primary
// value axis even when it is also used by a secondary series.
export function chartAxes(data: ChartData) {
  const axes = data.axes ?? [];
  const byId = new Map<string, ChartAxis | null>();
  for (const axis of axes) if (axis.id) byId.set(axis.id, byId.has(axis.id) ? null : axis);
  const bindings = new Map<ChartSeriesFacts, { axes: ChartAxis[]; unresolved: boolean }>();
  const used = new Map<ChartAxis, number>();
  for (const item of data.analysis?.series ?? []) {
    const selected: ChartAxis[] = [];
    const ids = new Set(item.axes);
    let unresolved = false;
    for (const id of ids) {
      const a = byId.get(id);
      if (!a || a.cross && (a.cross === id || !byId.get(a.cross) || a.role === 'value' && !ids.has(a.cross))) {
        unresolved = true;
        continue;
      }
      selected.push(a);
      used.set(a, (used.get(a) ?? 0) + 1);
    }
    bindings.set(item, { axes: selected, unresolved });
  }
  const common = new Set<ChartAxis>();
  for (const [axis, count] of used) if (count > 1 && count === bindings.size) common.add(axis);
  const categories = axes.filter(a => a.role === 'category' || a.role === 'date');
  const values = axes.filter(a => a.role === 'value');
  return { axes, bindings, used, common, categories, values };
}

export type AxisBindings = ReturnType<typeof chartAxes>;

export function dimensionAxis(bindings: AxisBindings, item: ChartSeriesFacts, field: string) {
  const bound = bindings.bindings.get(item);
  if (!bound || bound.unresolved) return;
  const axes = bound.axes.filter(a => {
    if (field === 'cat') return a.role === 'category' || a.role === 'date';
    return a.role === 'value' && (field === 'val' || field === 'yVal' && vertical(a) || field === 'xVal' && horizontal(a));
  });
  if (axes.length === 1) return axes[0];
}

export function formatOoxmlChartSummary(data?: ChartData, bindings?: AxisBindings): string {
  if (!data) return '';
  const parts: string[] = [];
  const types = data.chartTypes ?? [];
  if (types.length) parts.push(types.map(t => seriesKind(t, types.length === 1 ? data.grouping : undefined)).join('+'));
  const { axes, used, values } = bindings ?? chartAxes(data);
  for (const axis of axes) {
    if (axis.role === 'value' && used.has(axis)) continue;
    const prefix = axis.role === 'series' ? 'Z' : axis.role !== 'value' ? vertical(axis) ? 'Y' : 'X'
      : values.length === 1 ? horizontal(axis) ? 'X' : 'Y' : positions.get(axis.position ?? '') ?? 'value';
    if (axis.title && axis.unit) parts.push(`${prefix}: ${axis.title} (${axis.unit})`);
    else if (axis.title || axis.unit) parts.push(prefix + ': ' + (axis.title || axis.unit));
  }
  return parts.join('; ');
}
