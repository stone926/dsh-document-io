import { externalReadingStory } from './word-story-reading.js';
import type { LineBlock, TableContinuationContext } from '../grid-types.js';
import { mergeRanges } from '../reading-facts.js';
import type { ImageResource, LineRange, ResourceAlert, ResourceReference, TextResource } from '../resource-types.js';
import { resourceUri } from '../resource-uri.js';
import { wordAccounting } from './word-export.js';
import { readWordBodyBatches, type WordBuildOptions } from './word-graph-build.js';
import type { WordPackage } from './word-package.js';
import { compareWordIssueGroups, projectWordReadingBatch, WORD_ALERT_LINE_RANGE_CAP } from './word-projector.js';
import type { WordReadingRequest } from './word-reader-types.js';
import { wordImageOnlyAlert, wordReadingHasObjects, wordReadingHasText } from './word-reading-view.js';

export type DocxBodyOptions = Omit<WordBuildOptions, 'origin' | 'original'> & { sourceSha256: string };

export interface WordBodySummary {
  totalLines: number;
  processedUnits: number;
  totalUnits: number;
  semanticQuality: NonNullable<TextResource['semanticQuality']>;
  representation: string;
  references: ResourceReference[];
  alerts: ResourceAlert[];
  accounting: ReturnType<typeof wordAccounting>;
  blocks: LineBlock[];
  tableContexts?: TableContinuationContext[];
  hasOriginalFields: false;
}

const ACCOUNTING_COUNTS = [
  'responsibilityCount', 'represented', 'unresolved', 'knownLossCount', 'reportedKnownLossIssueCount',
  'visualOnlyObjectCount', 'savedPreviewAvailableCount', 'drawingsNotExtracted',
  'externalStoryCharacterCount', 'issueCount', 'hiddenCount', 'formCount',
] as const;

function mergeWordHiddenSummaries(first: string | undefined, second: string | undefined): string | undefined {
  if (!first) return second;
  if (!second) return first;
  const order = ['hidden text', 'hidden drawing', 'deleted revision', 'tracked insertion'] as const;
  const counts = new Map<string, number>();
  for (const summary of [first, second]) {
    for (const part of summary.split(',')) {
      const match = /^\s*(\d+)\s+(hidden text|hidden drawing|deleted revision|tracked insertion)s?\s*$/u.exec(part);
      if (match) counts.set(match[2]!, (counts.get(match[2]!) ?? 0) + Number(match[1]));
    }
  }
  const merged = order.flatMap(key => {
    const n = counts.get(key) ?? 0;
    return n ? [`${n} ${key}${n === 1 ? '' : 's'}`] : [];
  });
  return merged.length ? merged.join(', ') : first;
}

function addAccounting(total: ReturnType<typeof wordAccounting>, batch: ReturnType<typeof wordAccounting>): void {
  for (const key of ACCOUNTING_COUNTS) total[key] = (total[key] ?? 0) + (batch[key] ?? 0);
  const summary = mergeWordHiddenSummaries(total.hiddenSummary, batch.hiddenSummary);
  if (summary) total.hiddenSummary = summary;
  for (const key of Object.keys(batch.readingImpact) as (keyof typeof batch.readingImpact)[]) {
    total.readingImpact[key] += batch.readingImpact[key];
  }
  if (batch.semanticQuality === 'known-loss') total.semanticQuality = batch.semanticQuality;
}

function appendRanges(target: LineRange[], ranges: readonly LineRange[], offset: number): void {
  for (const { start, end } of ranges) {
    const previous = target.at(-1);
    if (previous && start + offset <= previous.end + 1) previous.end = end + offset;
    else target.push({ start: start + offset, end: end + offset });
  }
}

interface CollectedAlert { alert: ResourceAlert; ranges?: LineRange[] }

function addAlerts(known: Map<string, CollectedAlert>, alerts: readonly ResourceAlert[], offset: number, sum: boolean): void {
  for (const { lines, ...alert } of alerts) {
    const key = `${alert.code}:${alert.source ?? ''}:${alert.message}`;
    const previous = known.get(key);
    const ranges = previous ? previous.ranges : [];
    if (ranges && lines) appendRanges(ranges, lines, offset);
    if (sum) {
      alert.count = (previous?.alert.count ?? 0) + (alert.count ?? 0);
      if (previous?.alert.params) alert.params = previous.alert.params;
    }
    known.set(key, { alert, ranges: ranges && ranges.length <= WORD_ALERT_LINE_RANGE_CAP ? ranges : undefined });
  }
}

function storedAlerts(known: Map<string, CollectedAlert>): ResourceAlert[] {
  return [...known.values()].map(({ alert, ranges }) => ranges?.length ? { ...alert, lines: ranges } : alert);
}

function addReferences(known: Map<string, ResourceReference>, references: readonly ResourceReference[], offset: number): void {
  for (const { lines, ...reference } of references) {
    const key = reference.uri ?? reference.label;
    const ranges = known.get(key)?.lines ?? [];
    if (lines) appendRanges(ranges, lines, offset);
    known.set(key, { ...reference, inline: ranges.length > 0, ...(ranges.length ? { lines: ranges } : {}) });
  }
}

function completeReferences(body: Map<string, ResourceReference>, document: Map<string, ResourceReference>,
  stories: ReadonlyMap<string, ResourceReference>): ResourceReference[] {
  for (const [key, reference] of document) {
    const preceding = body.get(key);
    const lines = preceding ? mergeRanges([...(preceding.lines ?? []), ...(reference.lines ?? [])]) : reference.lines;
    body.set(key, lines?.length ? { ...reference, inline: true, lines } : reference);
  }
  for (const [key, reference] of stories) if (!body.has(key)) body.set(key, reference);
  return [...body.values()];
}

export async function projectDocxBody(pkg: WordPackage, request: WordReadingRequest, options: DocxBodyOptions,
  append: (lines: string[]) => void, preview?: (route: string, asset: ImageResource) => void): Promise<WordBodySummary | undefined> {
  const uri = (route: string) => resourceUri(request.alias, route);
  const projection = { ...request.limits, uri, maxLines: Number.MAX_SAFE_INTEGER, maxOutputBytes: Number.MAX_SAFE_INTEGER };
  const bodyReferences = new Map<string, ResourceReference>(), documentReferences = new Map<string, ResourceReference>();
  const storyReferences = new Map<string, ResourceReference>();
  const sourceAlerts = new Map<string, CollectedAlert>(), readingAlerts = new Map<string, CollectedAlert>();
  const documentAlerts = new Map<string, CollectedAlert>();
  const blocks: LineBlock[] = [];
  const tableContexts: TableContinuationContext[] = [];
  const externalStories = new Set<string>();
  let accounting: WordBodySummary['accounting'] | undefined;
  let semanticQuality: WordBodySummary['semanticQuality'] = 'not-verified';
  let hasObjects = false, hasText = false, totalLines = 0, totalUnits = 0;
  const unexplained = await readWordBodyBatches(pkg, { ...options, origin: 'original' }, options.sourceSha256, projection.lineWidth, (graph, plain) => {
    const batch = projectWordReadingBatch(graph, projection, plain.lines);
    if (!hasObjects && wordReadingHasObjects(graph)) hasObjects = true;
    if (!hasText && (plain.hasText || wordReadingHasText(graph))) hasText = true;
    totalUnits += graph.objects.length + plain.paragraphs + plain.texts;
    const counts = wordAccounting(graph, batch.coverage);
    for (const story of batch.coverage.textReadingBoundary.stories) {
      if (externalReadingStory(story)) externalStories.add(story.id);
    }
    counts.responsibilityCount = (counts.responsibilityCount ?? 0) + plain.texts;
    counts.represented = (counts.represented ?? 0) + plain.texts;
    counts.readingImpact.none += plain.texts;
    if (accounting) addAccounting(accounting, counts);
    else accounting = counts;
    if (batch.semanticQuality === 'known-loss') semanticQuality = batch.semanticQuality;
    addReferences(bodyReferences, batch.bodyReferences, totalLines);
    addReferences(documentReferences, batch.documentReferences, totalLines);
    addReferences(storyReferences, batch.storyReferences, totalLines);
    addAlerts(sourceAlerts, batch.sourceAlerts, totalLines, true);
    addAlerts(readingAlerts, batch.readingAlerts, totalLines, false);
    addAlerts(documentAlerts, batch.documentAlerts, totalLines, false);
    if (preview) for (const [route, asset] of batch.assets) {
      if (asset.type === 'image' && asset.wordPreview?.part !== undefined) preview(route, asset);
    }
    for (const block of batch.blocks ?? []) {
      if (!block.heading && !block.knownLoss && !block.mapping?.startsWith('source-table-')) continue;
      blocks.push({ ...block, startLine: block.startLine + totalLines, endLine: block.endLine + totalLines });
    }
    for (const table of batch.tableContexts ?? []) {
      tableContexts.push({
        startLine: table.startLine + totalLines,
        endLine: table.endLine + totalLines,
        ...(table.wrappedCells && { wrappedCells: table.wrappedCells }),
        ...(table.header ? { header: { startLine: table.header.startLine + totalLines, endLine: table.header.endLine + totalLines } } : {}),
        ...(table.rows ? { rows: table.rows.map(run => ({ ...run, startLine: run.startLine + totalLines })) } : {}),
        ...(table.merges ? { merges: table.merges } : {}),
      });
    }
    if (batch.lines.length) append(batch.lines);
    totalLines += batch.lines.length;
  });
  if (unexplained === undefined || !accounting) return undefined;
  accounting.unexplainedPartCount = unexplained;
  accounting.externalStoryCount = externalStories.size;
  accounting.issueKinds = new Set([...sourceAlerts.values()].map(({ alert }) => alert.code)).size;
  const alerts = [
    ...storedAlerts(sourceAlerts).sort(compareWordIssueGroups), ...storedAlerts(readingAlerts), ...storedAlerts(documentAlerts),
  ];
  if (hasObjects && !hasText) alerts.unshift(wordImageOnlyAlert(uri));
  const references = completeReferences(bodyReferences, documentReferences, storyReferences);
  return { totalLines, processedUnits: totalUnits, totalUnits, semanticQuality, representation: 'word-projection',
    references, alerts, accounting, blocks, ...(tableContexts.length ? { tableContexts } : {}), hasOriginalFields: false };
}
