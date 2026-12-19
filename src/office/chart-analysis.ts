import { C, CX, child, children, get, xmlInteger } from '../pptx/pptx-xml.js';
import type { XmlNode } from '../word/word-xml.js';

type Settings = Record<string, string>;

export interface ChartAxis {
  id?: string;
  cross?: string;
  position?: string;
  role: 'category' | 'value' | 'date' | 'series';
  title?: string;
  unit?: string;
  format?: string;
  logBase?: string;
  reversed?: true;
}

export interface ChartDimension {
  field: string;
  formula?: string;
  format?: string;
  source: 'cache' | 'literal' | 'cells';
  count: number;
  /** Zero-based indices. An entry with an empty string is an explicit empty point. */
  points: [number, string][];
  differences?: { index: number; cache: string; cell: string }[];
}

export interface ChartSeriesFacts {
  dimensions?: ChartDimension[];
  grouping?: string;
  name: string;
  kind: string;
  index?: string;
  source?: 'cache' | 'literal' | 'cells';
  axes: string[];
  labels?: Settings;
  pointLabels?: Settings[];
  trendlines?: Settings[];
  errors?: Settings[];
  subtotals?: number[];
  missing?: number;
  empty?: number;
}

export interface ChartAnalysis {
  blanks?: string;
  date1904?: boolean;
  features?: string[];
  series: ChartSeriesFacts[];
}

const val = (node: XmlNode | undefined, local: string) => get(child(node, C, local), 'val');

export function axisFacts(node: XmlNode): Partial<ChartAxis> {
  const scaling = child(node, C, 'scaling');
  return {
    id: val(node, 'axId'), cross: val(node, 'crossAx'), position: val(node, 'axPos'),
    format: get(child(node, C, 'numFmt'), 'formatCode'), logBase: val(scaling, 'logBase'),
    ...(val(scaling, 'orientation') === 'maxMin' && { reversed: true }),
  };
}

function settings(node: XmlNode | undefined, names: string[]): Settings | undefined {
  if (!node) return;
  const fields: Settings = {};
  for (const name of names) {
    const field = child(node, C, name);
    if (!field) continue;
    const value = get(field, 'val');
    if (value !== undefined) fields[name] = value;
    else if (/^(?:show|disp|delete)/u.test(name)) fields[name] = '1';
  }
  return Object.keys(fields).length ? fields : undefined;
}

const labelFields = ['delete', 'showVal', 'showCatName', 'showSerName', 'showPercent', 'showBubbleSize', 'showLegendKey', 'dLblPos'];

function errorSettings(node: XmlNode) {
  const result = settings(node, ['errDir', 'errBarType', 'errValType', 'val', 'noEndCap']) ?? {};
  for (const side of ['minus', 'plus']) {
    const field = child(node, C, side);
    const ref = child(child(field, C, 'numRef'), C, 'f')?.text;
    if (ref) result[side] = ref;
    else if (field) result[side] = child(field, C, 'numLit') ? 'literal' : 'unresolved';
  }
  return result;
}

export function seriesFacts(group: XmlNode, series: XmlNode, name: string, kind: string): ChartSeriesFacts {
  const axes = children(group, C, 'axId').flatMap(axis => get(axis, 'val') ?? []);
  const trendlines = children(series, C, 'trendline').map(node => settings(node,
    ['trendlineType', 'order', 'period', 'intercept', 'forward', 'backward', 'dispEq', 'dispRSqr']) ?? {});
  const errors = children(series, C, 'errBars').map(errorSettings);
  const groupLabels = child(group, C, 'dLbls');
  const labels = child(series, C, 'dLbls') ?? groupLabels;
  const pointLabels = children(labels, C, 'dLbl').map(node => settings(node, ['idx', ...labelFields]) ?? {});
  const effective = { ...settings(groupLabels, labelFields), ...settings(labels, labelFields) };
  return { kind, name, index: val(series, 'idx'), grouping: val(group, 'grouping'), axes,
    ...(Object.keys(effective).length && { labels: effective }),
    ...(pointLabels.length && { pointLabels }), ...(trendlines.length && { trendlines }), ...(errors.length && { errors }) };
}

export function chartExSubtotals(series: XmlNode): number[] {
  return children(child(child(series, CX, 'layoutPr'), CX, 'subtotals'), CX, 'idx')
    .flatMap(node => {
      const i = xmlInteger(get(node, 'val') ?? node.text);
      return i !== undefined && i >= 0 ? [i] : [];
    });
}

export function analysisFor(chart: XmlNode | undefined, groups: Iterable<XmlNode>, series: ChartSeriesFacts[]): ChartAnalysis {
  const features = new Set<string>();
  for (const group of groups) {
    for (const name of ['hiLowLines', 'upDownBars', 'dropLines']) if (child(group, C, name)) features.add(name);
  }
  return { series, blanks: val(chart, 'dispBlanksAs'), ...(features.size && { features: [...features] }) };
}

function describe(settings: Settings): string {
  return Object.entries(settings).map(([key, value]) => key + '=' + value).join(' ');
}

const enabled = (value?: string) => value === '1' || value === 'true';

function trendText({ trendlineType, dispEq, dispRSqr, ...rest }: Settings) {
  const display = [enabled(dispEq) && 'equation', enabled(dispRSqr) && 'R²'].filter(Boolean);
  return [trendlineType, 'trend', describe(rest), display.length && 'show ' + display.join(' + ')].filter(Boolean).join(' ');
}

function errorText(fields: Settings, percent: boolean) {
  const { errDir, errBarType, errValType, val } = fields;
  const sign = errBarType === 'both' ? '±' : errBarType === 'plus' ? '+' : errBarType === 'minus' ? '−' : '';
  if (!sign || !val || errValType !== 'fixedVal' || !Number.isFinite(Number(val))) return 'error ' + describe(fields);
  return [errDir?.toUpperCase(), 'error', sign + val,
    percent && '(' + sign + Number((Number(val) * 100).toPrecision(12)) + ' pp)'].filter(Boolean).join(' ');
}

const positionNames: Record<string, string> = { l: 'left', r: 'right', t: 'top', b: 'bottom' };
export function axisPosition(axis: ChartAxis) {
  return axis.position && (Object.hasOwn(positionNames, axis.position) ? positionNames[axis.position] : axis.position);
}
export function axisName(axis: ChartAxis) {
  return [axis.id && '#' + axis.id, axisPosition(axis),
    axis.title, axis.unit, axis.format && axis.format !== 'General' && axis.format,
    axis.role === 'date' && 'date', axis.logBase && 'log ' + axis.logBase, axis.reversed && 'reversed'].filter(Boolean).join(' ');
}

// References are resolved inside the plot, never by axis declaration order.
export function chartDetailLines(data: { analysis?: ChartAnalysis; axes?: ChartAxis[] }): string[] {
  const analysis = data.analysis;
  if (!analysis) return [];
  const byId = new Map<string, ChartAxis | null>();
  for (const axis of data.axes ?? []) if (axis.id) byId.set(axis.id, byId.has(axis.id) ? null : axis);
  const lines: string[] = [];
  const flags = [analysis.blanks && 'blanks=' + analysis.blanks, ...(analysis.features ?? [])].filter(Boolean);
  const multiple = new Set(analysis.series.map(item => item.kind)).size > 1;
  // A shared axis is chart context. Leave multi-axis bindings and broken
  // cross references on their individual series, where the distinction matters.
  const valueAxes = (data.axes ?? []).filter(a => a.role === 'value');
  const axis = valueAxes.length === 1 && !multiple ? valueAxes[0] : undefined;
  const common = axis?.id && byId.get(axis.id) && analysis.series.length > 1 &&
    analysis.series.every(item => item.axes.includes(axis.id!) && (!axis.cross ||
      (axis.cross !== axis.id && byId.get(axis.cross) && item.axes.includes(axis.cross)))) ? axis : undefined;
  if (common) {
    const name = axisName({ ...common, id: undefined });
    if (name) flags.push('value axis ' + name);
  }
  if (flags.length) lines.push('[' + flags.join(' · ') + ']');
  for (const [i, item] of analysis.series.entries()) {
    const parts: string[] = [];
    const ids = new Set(item.axes);
    let percentY = false;
    for (const id of ids) {
      const axis = byId.get(id);
      if (!axis || (axis.cross && (!byId.get(axis.cross) || !ids.has(axis.cross) || axis.cross === axis.id))) {
        parts.push('axis #' + id + ' unresolved');
      } else if (axis.role === 'value' || axis.role === 'date' || axis.reversed || axis.logBase) {
        if (axis !== common) parts.push(axisName(axis));
        if (axis.role === 'value' && (axis.position === 'l' || axis.position === 'r') && /^0(?:\.0+)?%$/u.test(axis.format ?? '')) {
          percentY = true;
        }
      }
    }
    if (!item.axes.length && multiple && !['pie', 'doughnut', 'ofPie'].includes(item.kind)) parts.push('axis unknown');
    for (const dimension of item.dimensions ?? []) {
      const diff = dimension.differences;
      if (!diff?.length) continue;
      parts.push(dimension.field + ' cache/cell mismatch ' + diff.slice(0, 3).map(p => '#' + p.index + ' ' + p.cache + '/' + p.cell).join(', ')
        + (diff.length > 3 ? ' (+' + (diff.length - 3) + ')' : ''));
    }
    if (item.labels) parts.push('labels ' + describe(item.labels));
    for (const label of item.pointLabels ?? []) parts.push('label ' + describe(label));
    for (const trend of item.trendlines ?? []) parts.push(trendText(trend));
    for (const error of item.errors ?? []) parts.push(errorText(error, percentY && error.errDir === 'y'));
    if (item.subtotals?.length) parts.push('subtotal indices ' + item.subtotals.join(','));
    if (item.missing) parts.push(item.missing + ' missing');
    if (item.empty) parts.push(item.empty + ' empty');
    if (!parts.length) continue;
    lines.push('[' + [item.name || 'Series ' + (i + 1), multiple && (item.grouping === 'stacked' || item.grouping === 'percentStacked') && item.grouping, item.kind, item.source, ...parts].filter(Boolean).join(' · ') + ']');
  }
  return lines.map(line => line.replace(/[\u0000-\u001f\u007f-\u009f\u2028\u2029]+/gu, ' '));
}
