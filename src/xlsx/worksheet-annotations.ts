import { quoteCell } from '../cell-records.js';
import type { WorksheetConditionalFormatting, WorksheetPivotFilterSummary, WorksheetPivotTableInfo } from '../grid-types.js';

function list(items?: string[], total = items?.length ?? 0): string {
  if (!items?.length) return '';
  const result = items.map(quoteCell).join('|');
  return total > items.length ? result + ' (' + items.length + '/' + total + ')' : result;
}

function filterText(f: WorksheetPivotFilterSummary): string {
  if (f.status === 'conflict' || f.status === 'unresolved') {
    const chain = f.item === undefined ? '' : ' item #' + f.item + ' → shared #' + (f.sharedIndex ?? '?');
    const hidden = f.excluded?.length ? ', hidden ' + list(f.excluded, f.excludedCount) : '';
    return f.field + ' ' + f.status + chain + (f.candidate ? ' ' + quoteCell(f.candidate) : '') + hidden;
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
  if (pivot.connection) parts.push('connection ' + pivot.connection);
  const fresh = pivot.freshness;
  const state = !pivot.cachePart ? 'unavailable' : fresh?.invalid ? 'invalid' : 'freshness unverified';
  parts.push('cache' + (pivot.cacheId ? ' #' + pivot.cacheId : '') + ' ' + state + (fresh?.refreshOnLoad ? ', refresh on load' : ''));
  if (stored !== undefined) parts.push(stored + ' stored result cells in view');
  if (pivot.rowFields?.length) parts.push('rows ' + pivot.rowFields.join(', '));
  if (pivot.colFields?.length) parts.push('columns ' + pivot.colFields.join(', '));
  if (pivot.dataFields?.length) parts.push('values ' + pivot.dataFields.map(df => {
    const source = df.source ?? (df.fieldIndex === undefined ? '?' : '#' + df.fieldIndex);
    const aggregate = `${(df.subtotal ?? 'sum').toUpperCase()}(${source})`;
    const alias = df.name !== source ? ' as ' + quoteCell(df.name) : '';
    const base = df.baseField === undefined ? '' : ' base ' + (fields[df.baseField]?.name ?? '#' + df.baseField)
      + (df.baseItem !== undefined ? ' item #' + df.baseItem : '');
    return aggregate + alias + (df.showDataAs && df.showDataAs !== 'normal' ? ' ' + df.showDataAs + base : '');
  }).join(', '));
  const filters = pivot.pageFilters ?? [];
  if (filters.length) parts.push('filter ' + filters.map(filterText).join(', '));
  for (const filter of pivot.filters ?? []) {
    const field = filter.fld ? fields[Number(filter.fld)]?.name ?? '#' + filter.fld : '?';
    parts.push([field, filter.type, filter.stringValue1, filter.stringValue2].filter(Boolean).join(' '));
  }
  for (const control of pivot.controls ?? []) {
    const values = control.selected;
    const selected = values?.slice(0, 16).map(v => v.value === undefined ? '#' + v.index : v.value);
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
    const labels = ['Conditional format', sqref, rule.priority !== undefined && '#' + rule.priority, rule.type,
      rule.operator, rule.text && quoteCell(rule.text), ...(rule.formulas ?? []),
      ...((rule.thresholds ?? []).map(t => t.type + (t.value ? (t.inclusive === false ? '>' : '≥') + t.value : ''))),
      rule.stopIfTrue && 'stop if true'];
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
