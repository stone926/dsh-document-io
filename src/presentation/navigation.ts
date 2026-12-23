import { setImmediate } from 'node:timers/promises';
import { cellLocation, type CellLocation } from '../view/cell-matches.js';
import { DocumentError } from '../errors.js';
import type { DocioNavigationValue, NavigationUnit, ReadingLine, ReadingNavigation } from '../read-window-types.js';
import type { FrozenReading, NavigationLine } from '../reading-navigation.js';
import { contentModeFromRoute, readingContinuationUri } from '../resource-uri.js';
import { resourceWindow, type ReadWindow } from '../view/plan.js';
import { codePointLength, quote } from './escape.js';
import { fitReadingExcerpt } from './excerpt.js';
import { footerLimit, nextHint, resumeArguments } from './footer.js';
import { hiddenNotice, isDocumentReading, renderHeader } from './header.js';
import { isQueryScopedNote, notesInWindow, readingNotes, renderNotes, selectNotes, type NotePool } from './notes.js';
import { renderExplore, selectExplore, undisclosedExplore } from './related.js';
import {
  assertEnvelope, envelopeBytes, escapeReadingLine, fitPrefix, numberedLineBytes, readingPreamble,
  renderEnvelope, renderGroupedEnvelope, type Envelope,
} from './text.js';
import type { DocumentDisclosureFlags } from './window.js';
import { headerDisclosure } from './disclosed.js';

export interface NavigationOptions {
  maxLines?: number;
  offset: number;
  explicitLimit?: number;
  targetBytes: number;
  maxBytes: number;
  cells?: boolean;
  signal?: AbortSignal;
  discloseDocument?: boolean;
  disclosure?: DocumentDisclosureFlags;
}

export interface NavigationHit extends ReadingLine, CellLocation {
  shorter?: (fits: (text: string) => boolean) => string | undefined;
}

export type NavigationScan = Iterable<NavigationHit | undefined>;
type NavigationSelection = ReadingNavigation & { hits: NavigationScan };
type NavigationNotes = ReturnType<typeof selectNotes>;

function unitHeading(unit: NavigationUnit): string {
  if (unit.kind === 'sheet' && unit.label) {
    return `(sheet ${unit.index} ${quote(unit.label, 60)})`;
  }
  return `(${unit.kind} ${unit.index})`;
}

function sameUnitRef(a: NavigationUnit | undefined, b: NavigationUnit | undefined): boolean {
  return Boolean(a && b && a.kind === b.kind && a.index === b.index);
}

function groupedSearchEntries(
  lines: readonly NavigationLine[],
): ({ kind: 'heading'; text: string } | { kind: 'line'; line: ReadingLine })[] {
  const entries: ({ kind: 'heading'; text: string } | { kind: 'line'; line: ReadingLine })[] = [];
  let currentUnit: NavigationUnit | undefined;
  for (const line of lines) {
    if (line.unit && !sameUnitRef(currentUnit, line.unit)) {
      entries.push({ kind: 'heading', text: unitHeading(line.unit) });
      currentUnit = line.unit;
    } else if (!line.unit) {
      currentUnit = undefined;
    }
    entries.push({ kind: 'line', line });
  }
  return entries;
}

function usesSearchUnitHeadings(kind: DocioNavigationValue['kind'], part: DocioNavigationValue['part']): boolean {
  return kind === 'docio-search' && !part;
}

function navigationPart(value: ReadingNavigation): string {
  return value.kind === 'docio-outline' ? 'outline' : 'literal';
}

function footer(value: DocioNavigationValue): string {
  const { kind, scanned, lines, window: { next }, totalLines } = value;
  const resourceUri = readingContinuationUri(value);
  const range = `lines ${scanned.from}-${scanned.to}`;
  const start = lines[0]?.number;
  if (kind === 'docio-outline') {
    if (scanned.to < scanned.from) {
      return '(Outline: 0 entries in this empty reading range)';
    }
    const noun = lines.length === 1 ? 'entry' : 'entries';
    if (next) {
      return `(Outline: ${lines.length} ${noun} through line ${scanned.to}. ${nextHint(next)})`;
    }
    return start === undefined ? '(No headings in ' + range + ')' : '';
  }
  const matchNoun = lines.length === 1 ? 'matching line' : 'matching lines';
  if (next) {
    return `(${lines.length} ${matchNoun} through line ${scanned.to}. ${nextHint(next)})`;
  }
  if (start !== undefined) return scanned.from > 1 || scanned.to < totalLines ? '(Searched ' + range + ')' : '';
  const hints: string[] = [];
  const restart = scanned.from > 1 && scanned.from <= scanned.to;
  if (restart) {
    hints.push(`started at line ${scanned.from}; use ${resumeArguments(resourceUri, '1-')} to search from start`);
  }
  if (value.facts.pagesWithoutText && value.documentDisclosure === 'compact'
    && !value.notes.some(note => note.code === 'PDF_NO_NATIVE_TEXT')) {
    hints.push(`${value.facts.pagesWithoutText} page${value.facts.pagesWithoutText === 1 ? '' : 's'} without text layer`);
  }
  if (value.facts.visualOnlyObjectCount) {
    hints.push(`${value.facts.visualOnlyObjectCount} visual-only object${value.facts.visualOnlyObjectCount === 1 ? '' : 's'} not searched`);
  }
  if (value.facts.hiddenSummary && contentModeFromRoute(value.route) === 'visible'
    && !value.notes.some(note => note.code === 'SEARCH_SCANNED_SHEETS' || note.code === 'SEARCH_UNREAD_SHEET_MATCH')) {
    hints.push('hidden content excluded · content="hidden"');
  }
  const scopeLabel = value.part?.kind === 'page' ? `page ${value.part.index} text (${range})`
    : value.part?.kind === 'slide' ? `slide ${value.part.index} text (${range})`
    : value.part?.kind === 'sheet' && value.part.label ? `sheet ${quote(value.part.label, 40)} (${range})`
    : value.part?.kind === 'section' ? `section ${value.part.index} (${range})`
    : range;
  const location = scanned.from <= scanned.to ? `in ${scopeLabel}` : 'in this empty reading range';
  let suffix = hints.length ? `; ${hints.join('; ')}` : '';
  const baseCost = codePointLength(`(No match ${location}${suffix})`);
  const limit = footerLimit(restart ? resourceUri : undefined);
  if (baseCost > limit) {
    suffix = '';
  }
  return `(No match ${location}${suffix})`;
}

export function navigationEnvelope(value: DocioNavigationValue): Envelope {
  const { changes, limit } = readingPreamble(value);
  const showDocument = isDocumentReading(value) && value.documentDisclosure !== 'compact';
  const part = navigationPart(value);
  const explore = renderExplore(value.explore);
  const hidden = showDocument && value.kind === 'docio-outline' ? hiddenNotice(value) : undefined;
  return {
    preamble: [
      ...changes,
      renderHeader(value, value.notes, part),
      ...(explore ? [explore] : []),
      ...(hidden ? [hidden] : []),
      ...renderNotes(value.notes, value.omitted, showDocument && value.kind !== 'docio-search'),
    ],
    preambleLimit: limit,
    context: [],
    footer: footer(value),
    footerResourceUri: readingContinuationUri(value),
    footerFind: value.window.next?.find,
  };
}

export function renderNavigation(value: DocioNavigationValue): string {
  const envelope = navigationEnvelope(value);
  if (usesSearchUnitHeadings(value.kind, value.part) && value.lines.some(line => line.unit)) {
    return renderGroupedEnvelope(envelope, groupedSearchEntries(value.lines), value.scanned.from, value.scanned.to);
  }
  return renderEnvelope(envelope, value.lines, value.scanned.from, value.scanned.to);
}

function navigationNotes(
  frozen: FrozenReading,
  selection: NavigationSelection,
  pool: NotePool,
  compact: boolean,
  disclosure: DocumentDisclosureFlags,
  shown: readonly NavigationLine[] = [],
  zeroMatches = false,
): { notes: NavigationNotes; explore: import('../read-window-types.js').ExploreResource[] } {
  const eligible = notesInWindow(pool, {
    first: 1, last: frozen.totalLines, part: frozen.part, units: frozen.units,
    showDocument: disclosure.notes, showFormulaLegend: disclosure.formulaLegend, showTableLegend: disclosure.tableLegend,
    selected: range => shown.some(line => line.number >= range.start && line.number <= range.end),
    visibleImageRoutes: disclosure.visibleImageRoutes,
    visibleImageUnits: disclosure.visibleImageUnits,
    imageLimit: disclosure.imageLimit,
    allowImageGuidance: disclosure.allowImageGuidance,
  }).filter(note => {
    if (note.code === 'TABLE_COORDINATE_LEGEND') return !zeroMatches && selection.kind === 'docio-search';
    if (note.code === 'WORKBOOK_FORMULA_LEGEND' || note.code === 'WORKBOOK_FORMULA_ORIGIN') return !zeroMatches;
    if (note.code === 'SEARCH_UNREAD_SHEET_MATCH') return true;
    if (note.code === 'SEARCH_SCANNED_SHEETS') return true;
    if (note.code === 'SEARCH_WORKBOOK_PROJECTION') return zeroMatches;
    if (isQueryScopedNote(note.code)) return false;
    return (disclosure.notes && note.scope === 'document')
      || (frozen.part !== undefined && note.unit?.kind === frozen.part.kind && note.unit.index === frozen.part.index)
      || (zeroMatches && (note.code === 'PDF_VISUAL_GRAPHICS_PRESENT' || note.code === 'PDF_SPARSE_TEXT_OVER_IMAGE'
        || note.code === 'PDF_NO_NATIVE_TEXT'));
  });
  const { changeLength, limit } = readingPreamble(frozen);
  const available = limit - changeLength;
  const header = renderHeader({ ...frozen, lines: shown }, [], navigationPart(selection));
  const afterHeader = available - 1 - codePointLength(header);
  const explore = compact || selection.kind === 'docio-search' || !disclosure.explore ? []
    : selectExplore(undisclosedExplore(frozen, disclosure.seenNotice, undefined, disclosure.allowImageGuidance), Math.max(0, afterHeader));
  const exploreLine = renderExplore(explore);
  const exploreCost = exploreLine ? 1 + codePointLength(exploreLine) : 0;
  const compactEligible = compact ? eligible.filter(note => note.code === 'SEARCH_UNREAD_SHEET_MATCH' || note.code.startsWith('WORKBOOK_FORMULA_')) : eligible;
  return {
    explore,
    notes: selectNotes(
      compact ? compactEligible : eligible,
      pool.diagnostics,
      frozen.diagnosticsRoute,
      compact ? (compactEligible.length ? Math.max(0, afterHeader) : 0) : Math.max(0, afterHeader - exploreCost),
      disclosure.notes && selection.kind !== 'docio-search', explore,
    ),
  };
}

function shortEntry(hit: NavigationHit, line: NavigationLine, bytes: number): NavigationLine | undefined {
  const { marker: _dropped, ...plain } = line;
  if (!hit.shorter) {
    const clipped = fitReadingExcerpt(line, bytes);
    return clipped && { ...plain, text: clipped.text };
  }
  const escaped = (text: string) => escapeReadingLine({ number: hit.number, text });
  const text = hit.shorter(candidate => numberedLineBytes(escaped(candidate)) <= bytes);
  return text === undefined ? undefined : { ...plain, text: escaped(text).text };
}

export async function planNavigation(
  frozen: FrozenReading,
  selection: NavigationSelection,
  options: NavigationOptions,
): Promise<DocioNavigationValue> {
  options.signal?.throwIfAborted();
  const { offset, explicitLimit, targetBytes, maxBytes } = options;
  const { resourceUri, root, route, source, part, facts, totalLines, sourceChanged, versionHistoryHelp } = frozen;
  const groupUnits = usesSearchUnitHeadings(selection.kind, part);
  const hits: NavigationHit[] = [];
  const lines: NavigationLine[] = [];
  const prefixBytes = [0];
  const spans = frozen.units?.spans ?? [];
  let spanIndex = 0;
  let lastUnit: NavigationUnit | undefined;
  let stopped: ReadWindow['stop'] = 'end';
  const limit = explicitLimit ?? options.maxLines ?? Infinity;
  for (const hit of selection.hits) {
    if (hit === undefined) {
      await setImmediate();
      options.signal?.throwIfAborted();
      continue;
    }
    while (spans[spanIndex] && spans[spanIndex]!.endLine < hit.number) {
      spanIndex += 1;
    }
    const span = spans[spanIndex];
    const unit: NavigationUnit | undefined = part
      ? { kind: part.kind, index: part.index, ...(part.label !== undefined && { label: part.label }) }
      : span && span.startLine <= hit.number
        ? {
            kind: frozen.units!.kind,
            index: span.unit,
            ...(span.label !== undefined ? { label: span.label } : {}),
          }
        : undefined;
    const line: NavigationLine = { ...escapeReadingLine(hit), ...cellLocation(hit), role: selection.kind === 'docio-search' ? 'hit' : 'outline' };
    const headingBytes = groupUnits && unit && !sameUnitRef(lastUnit, unit)
      ? Buffer.byteLength(unitHeading(unit)) + 1
      : 0;
    const bytes = prefixBytes.at(-1)! + headingBytes + numberedLineBytes(line);
    if (lines.length > 0 && (lines.length >= limit || bytes > maxBytes
      || (explicitLimit === undefined && bytes > targetBytes))) {
      stopped = lines.length >= limit ? 'limit' : bytes > maxBytes ? 'cap' : 'window';
      break;
    }
    lastUnit = unit;
    hits.push(hit);
    lines.push(unit ? { ...line, unit } : line);
    prefixBytes.push(bytes);
  }

  const { hits: _scan, ...navigation } = selection;
  const documentReading = isDocumentReading(frozen);
  const baseDisclose = options.discloseDocument ?? true;
  const disclosure = {
    header: documentReading && (options.disclosure ? options.disclosure.header : baseDisclose),
    explore: documentReading && (options.disclosure ? options.disclosure.explore || !!options.disclosure.seenNotice : baseDisclose),
    notes: documentReading && (options.disclosure ? options.disclosure.notes : baseDisclose),
    visibleImageRoutes: options.disclosure?.visibleImageRoutes,
    visibleImageUnits: options.disclosure?.visibleImageUnits,
    imageLimit: options.disclosure?.imageLimit,
    allowImageGuidance: options.disclosure?.allowImageGuidance,
    seenNotice: options.disclosure?.seenNotice,
    formulaLegend: options.disclosure?.formulaLegend,
    tableLegend: options.disclosure?.tableLegend,
  };
  const headerState = headerDisclosure(documentReading && !disclosure.header && !disclosure.notes);
  const headerValue = { ...frozen, ...headerState };
  const pool = readingNotes(frozen, options.disclosure?.seenNotice);

  function result(
    shown: NavigationLine[],
    details: { notes: NavigationNotes; explore: import('../read-window-types.js').ExploreResource[] },
  ): DocioNavigationValue {
    const stop = shown.length < lines.length ? 'cap' : stopped;
    const to = stop === 'end' ? totalLines : shown.at(-1)!.number;
    return {
      ...navigation, path: source.displayPath, resourceUri, root, route, source, facts, totalLines,
      ...(sourceChanged && { sourceChanged }),
      ...(versionHistoryHelp && { versionHistoryHelp }),
      ...(frozen.sheetReorderedNote && { sheetReorderedNote: frozen.sheetReorderedNote }),
      ...headerState,
      ...(details.explore.length ? { explore: details.explore } : {}),
      ...(part ? { part } : {}),
      scanned: { from: offset, to }, lines: shown, notes: details.notes.notes, omitted: { ...details.notes.omitted, related: 0 },
      window: resourceWindow(frozen, stop, to, explicitLimit,
        selection.kind === 'docio-search'
          ? { find: selection.find, ...(options.cells ? { cells: true as const } : {}) }
          : { view: 'outline' }),
    };
  }

  function attempt(
    shown: NavigationLine[],
    details: { notes: NavigationNotes; explore: import('../read-window-types.js').ExploreResource[] },
    body: number,
  ) {
    const value = result(shown, details);
    const envelope = navigationEnvelope(value);
    const room = maxBytes - envelopeBytes(envelope, shown.length > 0);
    if (body > room) {
      return { room };
    }
    assertEnvelope(envelope, offset);
    return { value, room };
  }

  const attachCells = async (nav: DocioNavigationValue): Promise<DocioNavigationValue> => {
    if (!options.cells || !frozen.resolveCells || !nav.lines.length) return nav;
    const byLine = await frozen.resolveCells(nav.lines, options.signal);
    if (!byLine.size) return nav;
    return {
      ...nav,
      lines: nav.lines.map(row => {
        const cells = byLine.get(row.number);
        return cells ? { ...row, cells } : row;
      }),
    };
  };

  const zeroMatches = selection.kind === 'docio-search' && lines.length === 0;
  let count = lines.length;
  for (;;) {
    const shown = lines.slice(0, count);
    const notes = navigationNotes(headerValue, selection, pool, false, disclosure, shown, zeroMatches);
    const fitted = attempt(shown, notes, prefixBytes[count]!);
    if (fitted.value) {
      return attachCells(fitted.value);
    }
    if (count <= 1) {
      break;
    }
    count = Math.max(1, Math.min(count - 1, fitPrefix(prefixBytes, fitted.room)));
  }

  const deferred = navigationNotes(headerValue, selection, pool, true, disclosure, lines.slice(0, count), zeroMatches);
  const compact = attempt(lines.slice(0, count), deferred, prefixBytes[count]!);
  if (compact.value) {
    return attachCells(compact.value);
  }
  const firstHeadingBytes = count && groupUnits && lines[0]!.unit
    ? Buffer.byteLength(unitHeading(lines[0]!.unit)) + 1
    : 0;
  const short = count ? shortEntry(hits[0]!, lines[0]!, compact.room - firstHeadingBytes) : undefined;
  const shortened = short && attempt([short], deferred, firstHeadingBytes + numberedLineBytes(short)).value;
  if (!shortened) {
    throw new DocumentError('DOCUMENT_TOO_LARGE', 'The output byte limit cannot hold the document navigation envelope.');
  }
  return attachCells(shortened);
}
