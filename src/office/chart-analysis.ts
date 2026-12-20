import { A, C, CX, child, children, descendants, get, xmlInteger } from '../pptx/pptx-xml.js';
import type { XmlNode } from '../word/word-xml.js';

export type ChartSettings = Record<string, string>;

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
  labels?: ChartSettings;
  pointLabels?: ChartSettings[];
  trendlines?: ChartSettings[];
  errors?: ChartSettings[];
  subtotals?: number[];
  missing?: number;
  empty?: number;
}

export interface ChartColumn {
  field: string;
  /** Position in the parsed series list. Category columns can be shared. */
  series?: number;
}

export interface ChartAnalysis {
  columns?: ChartColumn[];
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

function settings(node: XmlNode | undefined, names: string[]): ChartSettings | undefined {
  if (!node) return;
  const fields: ChartSettings = {};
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
  const pointLabels = children(labels, C, 'dLbl').map(node => {
    const point = settings(node, ['idx', ...labelFields]) ?? {};
    const tx = child(node, C, 'tx');
    const rich = child(tx, C, 'rich');
    const text = rich ? Array.from(descendants(rich, A, 't'), element => element.text).join('')
      : child(child(child(child(tx, C, 'strRef'), C, 'strCache'), C, 'pt'), C, 'v')?.text;
    if (text) point.caption = text;
    return point;
  });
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
