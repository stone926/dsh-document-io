import type { ResourceState, TextResource, TextUnits } from './resource-types.js';
import type {
  ReadingContext, ReadingFacts, ReadingLine, ReadingPart, WindowCandidate,
} from './read-window-types.js';
import type { FrozenReadingSummary } from './reading-navigation.js';
import type { WorkbookIR } from './grid-types.js';
import { extname } from 'node:path';
import { clipUnits, distinctLeafAlerts, lineRange, numberedLineBytes, pdfUnits, referenceInWindow } from './reading-facts.js';
import { isPresentation, isWord, isWorkbook } from './document-formats.js';
import { alert, fail, ref } from './resource-projection-utils.js';
import type { DocumentResources } from './document-resources.js';
import { workbookReadingRoute } from './workbook-routes.js';
import { IMAGE_RESOURCE_LEAF, resourceUri, storedImageRoute, VERSION_HISTORY_ROUTE } from './resource-uri.js';

type ReadingWindow = Pick<DocumentResources, 'config' | 'registry' | 'sourceDto'>;
type ModelAddress = { useStableAlias?: true };

function activeMergesForRow(
  rows: readonly import('./grid-types.js').WorksheetRowRun[] | undefined,
  merges: readonly import('./grid-types.js').WorksheetMergeContext[] | undefined,
  offset: number,
): string[] {
  if (!rows?.length || !merges?.length) return [];
  let left = 0, right = rows.length;
  while (left < right) {
    const middle = Math.floor((left + right) / 2);
    if (rows[middle]!.startLine <= offset) left = middle + 1;
    else right = middle;
  }
  const run = rows[left - 1];
  const row = run && offset < run.startLine + run.rowCount * run.linesPerRow
    ? run.firstRow + Math.floor((offset - run.startLine) / run.linesPerRow) : undefined;
  const active: string[] = [];
  if (row !== undefined) {
    for (const item of merges) {
      if (item.firstRow >= row || active.length >= 8) break;
      if (item.lastRow >= row) active.push(item.token);
    }
  }
  return active;
}

export function tableContinuationPlan(
  resource: TextResource,
  offset: number,
  total: number,
): { lineNumbers: number[]; merges?: string[] } {
  if (offset <= 1 || offset > total) return { lineNumbers: [] };
  const tableCtx = resource.tableContexts?.find(item => item.startLine < offset && item.endLine >= offset);
  if (tableCtx) {
    const lineNumbers: number[] = [tableCtx.startLine];
    if (tableCtx.header && tableCtx.header.endLine < offset) {
      for (let line = tableCtx.header.startLine; line <= tableCtx.header.endLine; line += 1) {
        if (!lineNumbers.includes(line)) lineNumbers.push(line);
      }
    }
    const merges = activeMergesForRow(tableCtx.rows, tableCtx.merges, offset);
    return { lineNumbers, ...(merges.length ? { merges } : {}) };
  }
  const tableNumbers = tableContextNumbers(resource, offset, total);
  if (tableNumbers.length) return { lineNumbers: tableNumbers };
  if (resource.units?.kind === 'slide' || resource.blocks?.some(block => block.contentLayer === 'notes')) {
    const lineNumbers: number[] = [];
    const slideSpan = resource.units?.kind === 'slide'
      ? resource.units.spans.find(span => span.startLine < offset && span.endLine >= offset)
      : undefined;
    if (slideSpan) lineNumbers.push(slideSpan.startLine);
    const notesBlock = resource.blocks?.find(block =>
      block.contentLayer === 'notes' && block.startLine < offset && block.endLine >= offset);
    if (notesBlock && !lineNumbers.includes(notesBlock.startLine)) {
      lineNumbers.push(notesBlock.startLine);
    }
    return { lineNumbers };
  }
  return { lineNumbers: [] };
}

export function tableContextNumbers(resource: TextResource, offset: number, total: number): number[] {
  if (offset <= 1 || offset > total) return [];
  let first = resource.tableFormat ? 1 : 0;
  let end = total;
  let includeHeader = false;
  for (const block of resource.blocks ?? []) {
    if (block.startLine >= offset || block.endLine < offset || !block.mapping?.startsWith('source-table-')) continue;
    if (block.startLine >= first && block.endLine <= end) {
      first = block.startLine;
      end = block.endLine;
      includeHeader = block.mapping === 'source-table-pipe' || block.mapping === 'source-table-markdown';
    }
  }
  if (!first) return [];
  return includeHeader && first + 1 < offset ? [first, first + 1] : [first];
}

function readingContext(resource: TextResource, offset: number): ReadingContext | undefined {
  const sheet = resource.workbookSheets?.find(item => item.startLine < offset && item.endLine >= offset);
  if (!sheet) {
    if (resource.lineWindow) {
      const lines = resource.lineWindow.context ?? [];
      const merges = resource.lineWindow.merges;
      return lines.length ? { lines, ...(merges?.length ? { merges } : {}) } : undefined;
    }
    const plan = tableContinuationPlan(resource, offset, resource.lines.length);
    if (!plan.lineNumbers.length) return undefined;
    const lines: ReadingLine[] = [{ number: plan.lineNumbers[0]!, text: resource.lines[plan.lineNumbers[0]! - 1]! }];
    let bytes = Buffer.byteLength(`${lines[0]!.number}: ${lines[0]!.text}\n`);
    for (const number of plan.lineNumbers.slice(1)) {
      const text = resource.lines[number - 1]!;
      const nextBytes = Buffer.byteLength(`${number}: ${text}\n`);
      if (bytes + nextBytes > 1024) break;
      bytes += nextBytes;
      lines.push({ number, text });
    }
    return { lines, ...(plan.merges?.length ? { merges: plan.merges } : {}) };
  }
  const lines = [{ number: sheet.startLine, text: resource.lines[sheet.startLine - 1]! }];
  if (sheet.header && sheet.header.endLine < offset) {
    const header = resource.lines.slice(sheet.header.startLine - 1, sheet.header.endLine);
    let bytes = 0;
    for (const [index, text] of header.entries()) bytes += Buffer.byteLength(`${sheet.header.startLine + index}: ${text}\n`);
    if (bytes <= 1024 - Buffer.byteLength(`${sheet.startLine}: ${lines[0]!.text}\n`)) {
      for (const [index, text] of header.entries()) lines.push({ number: sheet.header.startLine + index, text });
    }
  }
  const merges = activeMergesForRow(sheet.rows, sheet.merges, offset);
  return { lines, ...(merges.length ? { merges } : {}) };
}

function diagnosticsRoute(format: string, route: string): string {
  if (isWord(format)) {
    if (route.startsWith('binary/')) return 'binary/issues.txt';
    if (route.startsWith('legacy/fields/')) return 'legacy/fields/data.json';
    if (route.startsWith('legacy/')) return 'normalization/report.json';
    return 'issues.txt';
  }
  if (isWorkbook(format) && workbookReadingRoute.test(route)) {
    return route.slice(0, route.lastIndexOf('/') + 1) + 'diagnostics.txt';
  }
  const page = format === 'pdf' && /^pages\/(\d+)\/.+/.exec(route);
  return page ? `pages/${page[1]}/diagnostics.txt` : 'diagnostics.txt';
}

function readingHeaderFacts(
  state: ResourceState,
  route: string,
  resource: TextResource,
  units: TextUnits | undefined,
): ReadingFacts {
  const publishedRoot = state.resources['reading.txt'];
  const root = publishedRoot?.type === 'text' ? publishedRoot : state.journal;
  const isRoot = route === 'reading.txt';
  const accounting = isRoot ? resource.sourceAccounting ?? root.sourceAccounting : resource.sourceAccounting;
  const visualObjects = state.format !== 'pdf' ? accounting?.visualOnlyObjectCount : undefined;
  const pagesWithoutText = state.format === 'pdf' && (isRoot || /^pages\/\d+\/reading\.txt$/.test(route)) ? new Set(
    resource.alerts.flatMap(alert =>
      alert.code === 'PDF_NO_NATIVE_TEXT' && alert.unit?.kind === 'page' ? [alert.unit.index] : []),
  ).size : 0;
  const converted = resource.alerts.some(alert => alert.code === 'WORD_NORMALIZED_SOURCE') ? 'docx'
    : [...root.alerts, ...resource.alerts].some(alert => alert.code === 'LEGACY_NORMALIZATION')
      ? state.format === 'ppt' ? 'pptx' : state.format === 'xls' ? 'xlsx' : undefined
      : undefined;
  const unitTotal = units?.total ?? root.units?.total
    ?? (state.format === 'pdf' || isPresentation(state.format) ? state.sourcePageCount : undefined);
  const quality = resource.semanticQuality ?? resource.sourceAccounting?.semanticQuality;
  const knownLoss = quality === 'known-loss' || resource.alerts.some(alert => alert.code === 'KNOWN_LOSS');
  return {
    quality: knownLoss ? 'known-loss' : 'not-verified',
    ...(unitTotal ? { unitTotal } : {}),
    ...(converted ? { converted } : {}),
    ...(visualObjects ? { visualOnlyObjectCount: visualObjects } : {}),
    ...(pagesWithoutText ? { pagesWithoutText } : {}),
    ...(route.startsWith('recalculated/') ? { recalculated: true } : {}),
  };
}

export function windowCandidate(
  owner: ReadingWindow,
  state: ResourceState,
  route: string,
  resource: TextResource,
  offset: number,
  limit: number,
  version: number,
  modelAddress?: ModelAddress,
): WindowCandidate {
  const { units: fullUnits, ...summary } = readingSummary(owner, state, route, resource, version, modelAddress);
  const { totalLines } = summary;
  if (offset > totalLines + 1) fail('OFFSET_OUT_OF_RANGE', `Offset is beyond the ${totalLines}-line selected view.`);
  const lines: ReadingLine[] = [];
  let bytes = 0;
  const available = resource.lineWindow ? Math.min(limit, resource.lines.length) : limit;
  for (let number = offset; number <= totalLines && lines.length < available; number++) {
    const text = resource.lines[number - (resource.lineWindow?.start ?? 1)]!;
    bytes += numberedLineBytes({ number, text });
    if (lines.length && bytes > owner.config.maxOutputBytes) break;
    lines.push({ number, text });
  }
  const last = offset + lines.length - 1;
  const units = fullUnits && { ...clipUnits(fullUnits, offset, last), exact: fullUnits.exact };
  const references = structuredClone(resource.references.filter(reference => referenceInWindow(reference, offset, last)));
  if (units?.exact && route === 'reading.txt') {
    const seen = new Set(references.map(reference => reference.uri));
    for (const span of units.spans) {
      const path = `pages/${span.unit}/${IMAGE_RESOURCE_LEAF}`;
      const uri = owner.registry.uri(state.mount, path);
      if (!state.resources[storedImageRoute(state.resources, path)] || seen.has(uri)) continue;
      references.push({
        ...ref(uri, `Physical page ${span.unit} image`, 'image'),
        lines: [lineRange(span.startLine, span.endLine)],
      });
      seen.add(uri);
    }
  }
  const context = readingContext(resource, offset);
  return {
    ...summary, offset, lines, references,
    ...(units ? { units } : {}),
    ...(context ? { context } : {}),
  };
}

export function readingSummary(
  owner: Pick<ReadingWindow, 'registry' | 'sourceDto'>,
  state: ResourceState, route: string, resource: TextResource, version: number, modelAddress?: ModelAddress,
): FrozenReadingSummary {
  const pdf = resource.pageSpans
    ? pdfUnits(resource.pageSpans, state.sourcePageCount ?? resource.pageSpans.length)
    : undefined;
  const leafUnits = pdf ?? resource.units;
  const alerts = structuredClone(distinctLeafAlerts(resource.alerts));
  const declaredFormat = extname(state.source.sourcePath).slice(1).toLowerCase();
  if (declaredFormat && declaredFormat !== state.format) {
    alerts.unshift(alert('DOCUMENT_FORMAT_DETECTED', 'The filename suffix differs from the detected format.', 'info',
      { params: { declaredFormat, detectedFormat: state.format } }));
  }
  const part = readingPart(route, resource, leafUnits);
  const history = route === VERSION_HISTORY_ROUTE;
  const useStableAlias = history || modelAddress?.useStableAlias === true;
  const shownVersion = useStableAlias ? undefined : version;
  const mount = state.alias ?? state.mount;
  const root = resourceUri(mount, '', shownVersion);
  return {
    resourceUri: modelAddress && route === 'reading.txt' ? root.slice(0, -1) : resourceUri(mount, route, shownVersion),
    root,
    route,
    source: owner.sourceDto(state, version, useStableAlias),
    totalLines: resource.lineWindow?.total ?? resource.lines.length,
    alerts,
    facts: history ? { quality: 'not-verified' } : readingHeaderFacts(state, route, resource, leafUnits),
    ...(part ? { part } : {}),
    ...(leafUnits ? { units: { ...leafUnits, exact: pdf !== undefined } } : {}),
    ...(history ? {} : { diagnosticsRoute: diagnosticsRoute(state.format, route) }),
  };
}

function readingPart(
  route: string,
  resource: TextResource,
  units: TextUnits | undefined,
): ReadingPart | undefined {
  const span = units?.spans[0];
  if (!units || !span) return undefined;
  const unitLeaf = /^(?:pages|slides|sections)\/\d+\/reading\.txt$/.test(route) || workbookReadingRoute.test(route);
  if (!unitLeaf) return undefined;
  const range = units.kind === 'sheet'
    ? resource.workbookEvidence?.selection?.range ?? (resource.raw as WorkbookIR | undefined)?.selection?.range
    : undefined;
  return {
    kind: units.kind,
    index: span.unit,
    total: units.total,
    ...(span.label === undefined ? {} : { label: span.label }),
    ...(range ? { range } : {}),
  };
}
