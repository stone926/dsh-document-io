import { quoteCell } from '../cell-records.js';
import type { WorksheetConditionalFormatting, WorksheetPivotFilterSummary, WorksheetPivotTableInfo } from '../grid-types.js';

function list(items?: string[], total = items?.length ?? 0): string {
  if (!items?.length) return '';
  const result = items.map(quoteCell).join('|');
  return total > items.length ? result + ' (' + items.length + '/' + total + ')' : result;
}

const operators = new Map([['greaterThan', '>'], ['lessThan', '<'], ['equal', '='], ['notEqual', '≠'],
  ['greaterThanOrEqual', '≥'], ['lessThanOrEqual', '≤']]);
const calculations = new Map([['percentOfTotal', '% of total'], ['percentOfRow', '% of row'], ['percentOfCol', '% of column'],
  ['percent', '% of base'], ['difference', 'difference from base'], ['percentDiff', '% difference from base'],
  ['runTotal', 'running total']]);

export function formatOperator(value?: string) {
  return operators.get(value ?? '') ?? (value ? value.replace(/([a-z])([A-Z])/gu,
    (_, a: string, b: string) => a + ' ' + b.toLowerCase()) : '=');
}

function filterText(f: WorksheetPivotFilterSummary, pivot: WorksheetPivotTableInfo): string {
  if (f.status === 'conflict' || f.status === 'unresolved') {
    const field = pivot.fields?.[f.fieldIndex];
    const entry = f.item === undefined ? undefined : field?.items?.[f.item];
    const shared = f.item === undefined ? undefined : field?.sharedItems[f.item];
    const sharedHidden = shared !== undefined && f.excluded?.length === 1 && f.excludedCount === 1 && f.excluded[0] === shared;
    const alternatives = [f.candidate !== undefined && 'field item ' + quoteCell(entry?.caption || f.candidate),
      f.status === 'conflict' && shared !== undefined && shared !== f.candidate && 'cache position ' + quoteCell(shared) + (sharedHidden ? ' (hidden)' : ''),
      f.excluded?.length && !(sharedHidden && shared !== f.candidate && f.status === 'conflict') && 'hidden ' + list(f.excluded, f.excludedCount)].filter(Boolean);
    return f.field + ' ' + f.status + (alternatives.length ? ' (' + alternatives.join(', ') + ')' : '');
  }
  if (f.status === 'unspecified') return f.field + ' (no saved choice)';
  if (f.selected?.length) return f.field + '=' + list(f.selected, f.selectedCount);
  return f.field + ' excludes ' + list(f.excluded, f.excludedCount);
}

export function pivotLines(pivot: WorksheetPivotTableInfo, stored: number | undefined, auditPath: string): string[] {
  const fields = pivot.fields ?? [];
  const source = [pivot.sourceSheet, pivot.sourceRange].filter(Boolean).join('!') || pivot.sourceType;
  const parts = [`PivotTable ${quoteCell(pivot.name)}${pivot.ref ? ' at ' + pivot.ref : ''}`];
  if (source) parts.push('source ' + source);
  if (pivot.connection && source !== 'external') parts.push('external connection');
  const fresh = pivot.freshness;
  const state = !pivot.cachePart ? 'unavailable' : fresh?.invalid ? 'invalid' : 'freshness unverified';
  parts.push('cache ' + state + (fresh?.refreshOnLoad ? ', refresh on load' : ''));
  if (stored !== undefined) parts.push(stored + ' stored result cells in view');
  if (pivot.rowFields?.length) parts.push('rows ' + pivot.rowFields.join(', '));
  if (pivot.colFields?.length) parts.push('columns ' + pivot.colFields.join(', '));
  if (pivot.dataFields?.length) parts.push('values ' + pivot.dataFields.map(df => {
    const source = df.source ?? (df.fieldIndex === undefined ? undefined : fields[df.fieldIndex]?.name) ?? 'unknown field';
    const aggregate = `${(df.subtotal ?? 'sum').toUpperCase()}(${source})`;
    const alias = df.name !== source ? ' as ' + quoteCell(df.name) : '';
    const mode = df.showDataAs;
    if (!mode || mode === 'normal') return aggregate + alias;
    const field = df.baseField !== undefined && fields[df.baseField] || undefined;
    const item = df.baseItem !== undefined ? field?.items?.[df.baseItem] : undefined;
    const name = item?.caption || (item?.sharedIndex !== undefined && field?.sharedItems[item.sharedIndex]);
    const value = df.baseItem === 1048828 ? 'previous item' : df.baseItem === 1048829 ? 'next item'
      : name ? quoteCell(name) : 'unknown item';
    const base = ['difference', 'percent', 'percentDiff', 'runTotal'].includes(mode)
      ? ' (' + (field?.name ?? 'unknown field') + (mode === 'runTotal' ? '' : ', ' + value) + ')' : '';
    return aggregate + alias + ' · ' + (calculations.get(mode) ?? formatOperator(mode)) + base;
  }).join(', '));
  const filters = pivot.pageFilters ?? [];
  if (filters.length) parts.push('filter ' + filters.map(f => filterText(f, pivot)).join(', '));
  for (const filter of pivot.filters ?? []) {
    const field = (filter.fld && fields[Number(filter.fld)]?.name) || 'unknown field';
    parts.push([field, filter.type && formatOperator(filter.type), filter.stringValue1, filter.stringValue2].filter(Boolean).join(' '));
  }
  for (const control of pivot.controls ?? []) {
    const values = control.selected;
    const selected = values?.slice(0, 16).map(v => v.value ?? 'unresolved item');
    const detail = control.window ? [control.window.start, control.window.end].join('…')
      : values?.length ? list(selected, values.length) : '';
    parts.push([control.kind, control.source || control.name, detail, values && values.length > 16 && auditPath].filter(Boolean).join(' '));
  }
  const sort = fields.flatMap(f => f.sort && f.sort !== 'manual' ? [f.name + ' ' + f.sort] : []);
  if (sort.length) parts.push('sort ' + sort.join(', '));
  const totals = Object.entries(pivot.totals ?? {}).flatMap(([key, value]) => value === undefined ? [] : [key + (value ? ' on' : ' off')]);
  if (totals.length) parts.push('totals ' + totals.join(', '));
  const calculated = fields.filter(f => f.formula).map(f => f.name);
  if (calculated.length) parts.push('calculated ' + calculated.join(', '));
  const incomplete = fields.flatMap(f => {
    if (f.declaredCount !== undefined && f.declaredCount !== f.sharedItems.length) return [f.name + ' cache ' + f.sharedItems.length + '/' + f.declaredCount];
    if (f.itemCount !== undefined && f.itemCount !== f.items?.length) return [f.name + ' items ' + (f.items?.length ?? 0) + '/' + f.itemCount];
    return [];
  });
  if (pivot.declaredFields !== undefined && fields.length !== pivot.declaredFields) incomplete.push('fields ' + fields.length + '/' + pivot.declaredFields);
  if (incomplete.length) parts.push('partial ' + incomplete.join(', '));
  if (incomplete.length || filters.some(f => f.incomplete || f.status === 'unresolved' || f.status === 'conflict'
    || (f.selectedCount ?? 0) > (f.selected?.length ?? 0) || (f.excludedCount ?? 0) > (f.excluded?.length ?? 0))) parts.push(auditPath);
  return ['[' + parts.join(' · ') + ']'];
}

export function conditionalLines(groups: WorksheetConditionalFormatting[], auditPath: string) {
  const rules = groups.flatMap(g => g.rules.map(rule => ({ sqref: g.sqref, rule })));
  rules.sort((a, b) => (a.rule.priority ?? Infinity) - (b.rule.priority ?? Infinity));
  const lines = rules.slice(0, 6).map(({ sqref, rule }) => {
    const operands = rule.formulas ?? [];
    const between = rule.operator === 'between' || rule.operator === 'notBetween';
    const predicate = rule.type === 'cellIs' ? ['value', rule.operator ? formatOperator(rule.operator) : undefined,
      operands.join(between ? ' and ' : ', ')] : [formatOperator(rule.type),
      rule.operator && rule.operator !== rule.type && formatOperator(rule.operator), rule.text && quoteCell(rule.text), ...operands];
    const thresholds = rule.thresholds?.map(t => t.value !== undefined
      ? [formatOperator(t.type), t.inclusive === false ? '>' : '≥', t.value].join(' ') : formatOperator(t.type));
    const labels = ['Conditional format', sqref, rules.length > 1 && rule.priority !== undefined && 'priority ' + rule.priority,
      ...predicate, thresholds?.length && thresholds.join(', '), rule.stopIfTrue && 'stop if true'];
    return { range: sqref, line: '[' + labels.filter(Boolean).join(' ') + ']' };
  });
  if (rules.length > lines.length) lines.push({ range: '', line: '[Conditional formats ' + lines.length + '/' + rules.length + ' · ' + auditPath + ']' });
  return lines;
}

export function annotationLine(text: string, limit: number, auditPath: string) {
  const line = text.replace(/[\u0000-\u001f\u007f-\u009f\u2028\u2029]+/gu, ' ');
  if (line.length <= limit) return line;
  const suffix = auditPath.length + 8 < limit ? '… · ' + auditPath + ']' : '…';
  return line.slice(0, limit - suffix.length).replace(/[\uD800-\uDBFF]$/u, '') + suffix;
}
