import { isResourceRoute } from './resource-uri.js';
import { mergeRanges } from './reading-facts.js';
import { formatIntervals, intervalsOf } from './view/intervals.js';
import { sheetReference } from './view/worksheet-reference.js';
import { diagnosticWriter } from './diagnostic-text.js';
import type { AlertImpact, ResourceAlert } from './resource-types.js';

export function impactBucket(alert: ResourceAlert): AlertImpact {
  if (alert.impact) return alert.impact;
  if (['PPTX_COMPAT_NORMALIZED', 'COVERAGE_LAYERS'].includes(alert.code)) return 'none';
  if (alert.severity === 'error') return 'blocking';
  if (alert.severity === 'warning') return 'degraded';
  return 'none';
}

export function issueCounts(alerts: readonly ResourceAlert[]) {
  const counts: Record<AlertImpact, number> = { blocking: 0, degraded: 0, 'deferred-visual': 0, none: 0 };
  for (const item of alerts) counts[impactBucket(item)]++;
  return counts;
}

export const WORD_ISSUE_SOURCE = 'issues.txt#';

// Word projections coalesce identical source issues, including across streaming batches.
export function wordIssueCounts(groups: readonly { impact?: AlertImpact; count?: number }[]) {
  const counts = issueCounts([]);
  for (const group of groups) counts[group.impact ?? 'none'] += group.count ?? 1;
  return counts;
}

export function actionableLabel(counts: ReturnType<typeof issueCounts>) {
  const n = counts.blocking + counts.degraded;
  return n ? `${n} actionable issue${n === 1 ? '' : 's'}${counts.none ? ', ' + counts.none + ' info' : ''}` : '';
}

export function issueLedgerFooter(counts: ReturnType<typeof issueCounts>, prefix: string, extra = '') {
  const totals = [
    actionableLabel(counts) || (counts.none ? counts.none + ' info' : ''),
    counts['deferred-visual'] && counts['deferred-visual'] + ' deferred visual',
  ].filter(Boolean);
  return [
    ...(totals.length || extra ? ['[Summary] ' + totals.join(' · ') + extra] : []),
    '[Machine Evidence] ' + prefix + 'meta/report.json, ' + prefix + 'meta/source-map.json',
  ];
}

export function buildIssuesLedger(alerts: readonly ResourceAlert[], prefix = '', unreadSheets: readonly string[] = [],
  characterDetails: readonly string[] = []) {
  const counts = issueCounts(alerts);
  const lines = ['[Actionable Gaps]'];
  for (const name of unreadSheets) {
    lines.push(`- Worksheet outside the root reading | range=${JSON.stringify(sheetReference(name))}`);
  }
  const add = diagnosticWriter(lines);
  const groups = new Map<string, ResourceAlert[]>();
  for (const alert of alerts) {
    const impact = impactBucket(alert);
    if (impact === 'none') continue;
    const explanation = alert.message.replace(/^(?:Physical page|Slide) \d+: /u, '');
    const condition = Object.entries(alert.params ?? {}).sort(([a], [b]) => a.localeCompare(b));
    const key = JSON.stringify([impact, alert.code, alert.unit?.kind, alert.unit?.kind === 'sheet' || alert.unit?.kind === 'section'
      ? alert.unit.index : undefined, explanation, condition, alert.unit || alert.lines?.length ? 'located' : 'unlocated']);
    const list = groups.get(key) ?? [];
    list.push(alert);
    groups.set(key, list);
  }
  for (const group of groups.values()) {
    const first = group[0]!;
    const pages = [...new Set(group.flatMap(a => a.unit && ['page', 'slide'].includes(a.unit.kind) ? [a.unit.index] : []))];
    const ranges = mergeRanges(group.flatMap(item => item.lines ?? []));
    const example = first.params?.exampleRoute;
    const where = pages.length ? 'pages="' + formatIntervals(intervalsOf(pages.sort((a, b) => a - b))) + '"'
      : first.unit?.kind === 'sheet' ? prefix + 'sheets/' + first.unit.index
      : first.unit?.kind === 'section' ? 'sections/' + first.unit.index
      : ranges.length ? 'lines="' + formatIntervals(ranges) + '"'
      : typeof example === 'string' && isResourceRoute(example) ? 'example ' + example
      : 'scope unverified';
    const occurrences = group.reduce((sum, a) => sum + (a.count ?? 1), 0);
    const count = group.length > 1 ? ` ×${group.length}` : '';
    const details = occurrences > group.length ? `, ${occurrences} occurrences` : '';
    const message = first.message.replace(/^(?:Physical page|Slide) \d+: /u, '');
    const explanation = message.startsWith(first.code + ': ') ? message.slice(first.code.length + 2) : message;
    add(`- ${impactBucket(first)} ${first.code}${count} (${where}${details})`, first.code, explanation);
  }
  if (!groups.size && !unreadSheets.length) lines.push('No actionable gaps recorded');
  if (characterDetails.length) lines.push('[Unresolved characters]', ...characterDetails);
  lines.push(...issueLedgerFooter(counts, prefix));
  return { lines, counts };
}
