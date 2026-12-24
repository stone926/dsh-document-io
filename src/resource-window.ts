import { blockLineMarkers, type LineMarker } from './line-marker.js';
import { actionableLabel, issueCounts, WORD_ISSUE_SOURCE, wordIssueCounts } from './resource-issues.js';
import type { ResourceState, TextResource, TextUnits } from './resource-types.js';
import type {
  ExploreResource, ReadingContext, ReadingFacts, ReadingLine, ReadingPart, WindowCandidate,
} from './read-window-types.js';
import type { FrozenReadingSummary } from './reading-navigation.js';
import type { WorkbookIR } from './grid-types.js';
import { TABLE_COORDINATE_LEGEND } from './table-semantics.js';
import { extname } from 'node:path';
import { clipUnits, distinctLeafAlerts, lineRange, mergeRanges, numberedLineBytes, pdfUnits, referenceInWindow } from './reading-facts.js';
import { isEbook, isPresentation, isWord } from './document-formats.js';
import { alert, fail, ref } from './resource-projection-utils.js';
import type { DocumentResources } from './document-resources.js';
import { parseWorksheetRoute } from './xlsx/workbook-routes.js';
import { contentModeFromRoute, IMAGE_RESOURCE_LEAF, resourceUri, splitRouteBases, storedImageRoute, VERSION_HISTORY_ROUTE } from './resource-uri.js';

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

function includeCellStart(lines: number[], marker: number, offset: number,
  cells: NonNullable<TextResource['tableWindow']>['wrappedCells']) {
  if (!cells) return;
  const local = offset - marker;
  let low = 0, high = cells.length;
  while (low < high) {
    const mid = (low + high) >>> 1;
    if (cells[mid]![0] < local) low = mid + 1;
    else high = mid;
  }
  const cell = cells[low - 1];
  if (cell && cell[1] >= local && !lines.includes(marker + cell[0])) lines.push(marker + cell[0]);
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
    includeCellStart(lineNumbers, tableCtx.startLine, offset, tableCtx.wrappedCells);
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
  let marker = 0, end = total, layout = resource.tableWindow, pipe = resource.tableFormat === 'pipe';
  for (const block of resource.tableFormat ? [] : resource.blocks ?? []) {
    if (block.startLine >= offset || block.endLine < offset || !block.mapping?.startsWith('source-table-')) continue;
    if (block.startLine >= marker && block.endLine <= end) {
      marker = block.startLine;
      end = block.endLine;
      layout = block.tableWindow;
      pipe = block.mapping === 'source-table-pipe' || block.mapping === 'source-table-markdown';
    }
  }
  return tableContextLines(marker, offset, layout, pipe);
}

function tableContextLines(marker: number, offset: number, layout: TextResource['tableWindow'], pipe = false) {
  const result = marker ? [marker] : [];
  if (layout && offset > marker + layout.lastRowLine) return [];
  const first = marker + (layout?.firstRowLine ?? 1);
  const count = layout?.headerLines ?? Number(pipe);
  if (count > 0 && first + count <= offset) {
    // Keep the heading when the chart's detailed preamble is wider than the
    // context budget. Never substitute an arbitrary data row for a header.
    for (let line = first; line < first + count && result.length < 128; line++) result.push(line);
    for (let line = marker + 1; line < first && result.length < 128; line++) result.push(line);
  }
  includeCellStart(result, marker, offset, layout?.wrappedCells);
  return result;
}

function tableRecordRanges(resource: TextResource) {
  const ranges: { start: number; end: number }[] = [];
  if (resource.tableFormat === 'records' && resource.tableWindow) {
    const { firstRowLine: start, lastRowLine: end } = resource.tableWindow;
    if (start && end) ranges.push({ start, end });
  } else if (!resource.tableFormat && !resource.workbookSheets) {
    for (const block of resource.blocks ?? []) {
      if (block.mapping !== 'source-table-records') continue;
      const start = block.startLine + (block.tableWindow?.firstRowLine ?? 1);
      if (start <= block.endLine) ranges.push({ start, end: block.endLine });
    }
  }
  return ranges;
}

function markedLine(number: number, text: string, markers: ReadonlyMap<number, LineMarker>): ReadingLine {
  const marker = markers.get(number);
  return marker ? { number, text, marker } : { number, text };
}

export function readingContext(resource: TextResource, offset: number, markers = blockLineMarkers(resource.blocks)): ReadingContext | undefined {
  const sheet = resource.workbookSheets?.find(item => item.startLine < offset && item.endLine >= offset);
  const chart = sheet?.chartContexts?.find(ctx => ctx.startLine < offset && ctx.endLine >= offset);
  if (!sheet || chart) {
    if (resource.lineWindow) {
      const lines = (resource.lineWindow.context ?? []).map(item => markedLine(item.number, item.text, markers));
      const merges = resource.lineWindow.merges;
      return lines.length ? { lines, ...(merges?.length ? { merges } : {}) } : undefined;
    }
    const plan: ReturnType<typeof tableContinuationPlan> = chart
      ? { lineNumbers: tableContextLines(chart.startLine, offset, chart.tableWindow) }
      : tableContinuationPlan(resource, offset, resource.lines.length);
    if (!plan.lineNumbers.length) return undefined;
    const lines: ReadingLine[] = [markedLine(plan.lineNumbers[0]!, resource.lines[plan.lineNumbers[0]! - 1]!, markers)];
    let bytes = Buffer.byteLength(`${lines[0]!.number}: ${lines[0]!.text}\n`);
    for (const number of plan.lineNumbers.slice(1)) {
      const text = resource.lines[number - 1]!;
      const nextBytes = Buffer.byteLength(`${number}: ${text}\n`);
      if (bytes + nextBytes > 1024) break;
      bytes += nextBytes;
      lines.push(markedLine(number, text, markers));
    }
    lines.sort((a, b) => a.number - b.number);
    return { lines, ...(plan.merges?.length ? { merges: plan.merges } : {}) };
  }
  const lines = [markedLine(sheet.startLine, resource.lines[sheet.startLine - 1]!, markers)];
  if (sheet.header && sheet.header.endLine < offset) {
    const headerLines: ReadingLine[] = [];
    for (let number = sheet.header.startLine; number <= sheet.header.endLine; number += 1) {
      if (number === sheet.startLine) continue;
      headerLines.push(markedLine(number, resource.lines[number - 1]!, markers));
    }
    let bytes = 0;
    for (const item of headerLines) bytes += Buffer.byteLength(`${item.number}: ${item.text}\n`);
    if (bytes <= 1024 - Buffer.byteLength(`${sheet.startLine}: ${lines[0]!.text}\n`)) {
      lines.push(...headerLines);
    }
  }
  const merges = activeMergesForRow(sheet.rows, sheet.merges, offset);
  return { lines, ...(merges.length ? { merges } : {}) };
}

function issueRoute(route: string) {
  return route.startsWith('recalculated/') ? 'recalculated/issues.txt' : 'issues.txt';
}

function buildExploreResources(
  state: ResourceState,
  route: string,
  resource: TextResource,
  mount: string,
  shownVersion: number | undefined,
  units: TextUnits | undefined,
): ExploreResource[] {
  const { sourceBasis, rest } = splitRouteBases(route);
  const unit = /^((?:pages|slides)\/[1-9]\d*\/)reading\.txt$/u.exec(rest)?.[1];
  if (!unit && rest !== 'reading.txt') return [];
  const explore: ExploreResource[] = [];
  const push = (rel: string, summary = '') => {
    if (explore.some(item => item.route === rel)) return;
    explore.push({ route: rel, summary, uri: resourceUri(mount, rel, shownVersion) });
  };
  const prefix = sourceBasis ? `${sourceBasis}/` : '';
  const accounting = resource.sourceAccounting;
  if (!unit) {
    const tags: string[] = [];
    const unread = resource.unreadSheets?.length;
    if (unread) tags.push(`${unread} unread/hidden`);
    if (isPresentation(state.format) && Object.keys(state.resources).some(k => k.endsWith('/notes.txt'))) tags.push('speaker notes');
    if (isWord(state.format) && resource.blocks?.some(block =>
      block.heading || block.label === 'title' || block.label === 'section_header')) tags.push('outline');
    const outside = accounting?.externalStoryCount;
    if (outside) tags.push(`${outside} external ${outside === 1 ? 'story' : 'stories'}`);
    const hiddenOnly = splitRouteBases(route).contentBasis === 'hidden';
    if (!hiddenOnly && !isEbook(state.format) && (tags.length || (units?.total ?? 0) > 1)) {
      push(prefix + 'index.txt', tags.join(', '));
    }
  }
  const add = (leaf: string, label: string, count?: number) => {
    const path = (unit ?? '') + leaf;
    const entry = state.resources[path];
    const reference = resource.references.find(r => r.status === 'available' && r.uri.endsWith('/' + path));
    const total = count || (entry?.type === 'text' && entry.itemCount) || reference?.itemCount;
    if (total || reference || entry) push(path, total ? total + ' ' + (total === 1 ? label.replace(/s$/u, '') : label) : label);
  };
  if (!prefix) {
    add('comments.txt', 'comments', accounting?.commentCount);
    add('forms.txt', 'forms', accounting?.formCount);
    if (unit && state.format === 'pdf' && resource.references.some(r => r.uri?.endsWith('/embedded/index.txt'))) {
      push('embedded/index.txt', 'attachments');
    } else add('embedded/index.txt', 'embedded documents');
    if (accounting?.mediaEntry) push(accounting.mediaEntry, 'export only');
    else if (isWord(state.format)) add('media/index.txt', 'media files', accounting?.mediaCount);
  }
  if (state.format === 'pdf') {
    for (const ref of resource.references) {
      const path = ref.uri?.match(/(?:pages\/\d+\/figures\/index|bookmarks)\.txt$/u)?.[0];
      if (path) push(path);
    }
  }
  const counts = isWord(state.format)
    ? wordIssueCounts(resource.alerts.filter(item => item.source?.startsWith(WORD_ISSUE_SOURCE)))
    : issueCounts(resource.alerts);
  if (!unit && counts.blocking + counts.degraded > 1) push(issueRoute(route), actionableLabel(counts));
  if (unit) {
    add('figures/index.txt', 'images');
    add('links.txt', 'links');
    add('notes.txt', 'speaker notes');
    const notes = explore.find(item => item.route === unit + 'notes.txt');
    if (notes) notes.coveredBy = (resource.blocks ?? []).filter(b => b.contentLayer === 'notes')
      .map(b => ({ start: b.startLine, end: b.endLine }));
  }
  if (isWord(state.format) && accounting?.visualOnlyObjectCount) push('layout/index.txt', 'page images');
  return explore;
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
  const uniqueVisualObjects = state.format !== 'pdf' ? accounting?.uniqueVisualObjectCount : undefined;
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
  const hiddenSummary = contentModeFromRoute(route) === 'visible'
    ? (accounting?.hiddenSummary ?? (accounting?.hiddenCount ? `${accounting.hiddenCount} hidden item${accounting.hiddenCount === 1 ? '' : 's'}` : undefined))
    : undefined;
  return {
    quality: knownLoss ? 'known-loss' : 'not-verified',
    ...(unitTotal ? { unitTotal } : {}),
    ...(converted ? { converted } : {}),
    ...(visualObjects ? { visualOnlyObjectCount: visualObjects } : {}),
    ...(uniqueVisualObjects && visualObjects && uniqueVisualObjects < visualObjects ? { uniqueVisualObjectCount: uniqueVisualObjects } : {}),
    ...(pagesWithoutText ? { pagesWithoutText } : {}),
    ...(route.startsWith('recalculated/') ? { recalculated: true } : {}),
    ...(hiddenSummary ? { hiddenSummary } : {}),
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
  maxBytes = owner.config.readMaxBytes,
): WindowCandidate {
  const { units: fullUnits, ...summary } = readingSummary(owner, state, route, resource, version, modelAddress);
  const { totalLines } = summary;
  if (offset > totalLines + 1) fail('OFFSET_OUT_OF_RANGE', `Line offset ${offset} exceeds the ${totalLines}-line selected view.`);
  const markers = blockLineMarkers(resource.blocks);
  const lines: ReadingLine[] = [];
  let bytes = 0;
  const available = resource.lineWindow ? Math.min(limit, resource.lines.length) : limit;
  for (let number = offset; number <= totalLines && lines.length < available; number++) {
    const text = resource.lines[number - (resource.lineWindow?.start ?? 1)]!;
    bytes += numberedLineBytes({ number, text });
    if (lines.length && bytes > maxBytes) break;
    lines.push(markedLine(number, text, markers));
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
  const context = readingContext(resource, offset, markers);
  const speakerNotes = units?.kind === 'slide' && route === 'reading.txt' && offset === 1
    ? mergeRanges((resource.blocks ?? []).filter(block => block.contentLayer === 'notes' && block.startLine <= last + 1)
      .map(block => lineRange(block.startLine, block.endLine))).filter(span => span.end <= last)
      .map(({ start, end }) => ({ startLine: start, endLine: end })) : undefined;
  return {
    ...summary, offset, lines, references,
    ...(speakerNotes?.length && { speakerNotes }),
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
  const layout = /^layout\/pages\/(\d+)\/reading\.txt$/.exec(route);
  const layoutUnits = layout && state.word?.layout ? {
    kind: 'page' as const, total: state.word.layout.pageCount,
    spans: [{ unit: Number(layout[1]), startLine: 1, endLine: resource.lines.length }],
  } : undefined;
  const leafUnits = pdf ?? resource.units ?? layoutUnits;
  const alerts = structuredClone(distinctLeafAlerts(resource.alerts));
  const records = tableRecordRanges(resource);
  if (records.length) alerts.push(alert('TABLE_COORDINATE_LEGEND', TABLE_COORDINATE_LEGEND, 'info', { lines: records }));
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
  const explore = history
    ? []
    : buildExploreResources(state, route, resource, mount, shownVersion, leafUnits);
  const facts = history ? { quality: 'not-verified' as const } : readingHeaderFacts(state, route, resource, leafUnits);
  return {
    resourceUri: modelAddress && route === 'reading.txt' ? root : resourceUri(mount, route, shownVersion),
    root,
    route,
    source: owner.sourceDto(state, version, useStableAlias),
    totalLines: resource.lineWindow?.total ?? resource.lines.length,
    alerts,
    facts,
    ...(explore.length ? { explore } : {}),
    ...(part ? { part } : {}),
    ...(leafUnits ? { units: { ...leafUnits, exact: pdf !== undefined } } : {}),
    ...(history ? {} : { diagnosticsRoute: issueRoute(route) }),
  };
}

function readingPart(
  route: string,
  resource: TextResource,
  units: TextUnits | undefined,
): ReadingPart | undefined {
  const span = units?.spans[0];
  if (!units || !span) return undefined;
  const { rest } = splitRouteBases(route);
  const unitLeaf = /^(?:layout\/pages|pages|slides|sections)\/\d+\/reading\.txt$/.test(rest) || parseWorksheetRoute(route)?.kind === 'reading';
  if (!unitLeaf) return undefined;
  const range = units.kind === 'sheet'
    ? resource.workbookEvidence?.selection?.range ?? (resource.raw as WorkbookIR | undefined)?.selection?.range
    : undefined;
  const visibility = units.kind === 'sheet' ? resource.workbookSheets?.[0]?.visibility : undefined;
  return {
    kind: units.kind,
    index: span.unit,
    total: units.total,
    ...(span.label === undefined ? {} : { label: span.label }),
    ...(range ? { range } : {}),
    ...(visibility ? { visibility } : {}),
  };
}
