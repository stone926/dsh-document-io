import { setImmediate } from 'node:timers/promises';
import { DocumentError } from '../errors.js';
import type { DocioNavigationValue, ReadingLine, ReadingNavigation } from '../read-window-types.js';
import type { FrozenReading, NavigationLine } from '../reading-navigation.js';
import { readingContinuationUri } from '../resource-uri.js';
import { codePointLength, quote } from './escape.js';
import { fitReadingExcerpt } from './excerpt.js';
import { footerLimit, resumeArguments } from './footer.js';
import { isDocumentReading, renderHeader } from './header.js';
import { notesInWindow, prepareNotes, renderNotes, selectNotes, type NotePool } from './notes.js';
import { renderExplore, selectExplore } from './related.js';
import {
  assertEnvelope, envelopeBytes, escapeReadingLine, fitPrefix, numberedLineBytes, readingPreamble, renderEnvelope,
  type Envelope,
} from './text.js';

export interface NavigationOptions {
  offset: number;
  explicitLimit?: number;
  targetBytes: number;
  maxBytes: number;
  signal?: AbortSignal;
  discloseDocument?: boolean;
}

export interface NavigationHit extends ReadingLine {
  shorter?: (fits: (text: string) => boolean) => string | undefined;
}

export const SCAN_CHUNK_LINES = 128;
export type NavigationScan = Iterable<NavigationHit | undefined>;
type NavigationSelection = ReadingNavigation & { hits: NavigationScan };
type NavigationNotes = ReturnType<typeof selectNotes>;

function patternQuote(pattern: string, cap: number): string {
  let rawLimit = Math.min(200, codePointLength(pattern));
  let rendered = quote(pattern, rawLimit);
  while (rawLimit > 0 && codePointLength(rendered) > cap) {
    rawLimit -= 1;
    rendered = quote(pattern, rawLimit);
  }
  return rendered;
}

function navigationPart(value: ReadingNavigation, header: string, available: number): string {
  const cap = Math.max(20, available - codePointLength(header) - 80);
  return value.kind === 'docio-outline' ? 'outline' : `search ${patternQuote(value.pattern, Math.min(205, cap))}`;
}

function footer(value: DocioNavigationValue): string {
  const { kind, scanned, lines, more, totalLines } = value;
  const resourceUri = readingContinuationUri(value);
  const range = `lines ${scanned.from}-${scanned.to}`;
  const start = lines[0]?.number;
  if (kind === 'docio-outline') {
    if (scanned.to < scanned.from) {
      return '(Outline: 0 entries in this empty reading range.)';
    }
    const noun = lines.length === 1 ? 'entry' : 'entries';
    if (more) {
      return `(Outline: ${lines.length} ${noun} through line ${scanned.to}. `
        + `Use ${resumeArguments(resourceUri, more.offset)} with view="outline" to continue.)`;
    }
    const listed = `(Outline: ${lines.length} ${noun} for ${range} of ${totalLines}.`;
    return start === undefined ? `${listed})`
      : `${listed} Read from an entry with ${resumeArguments(resourceUri, start)}.)`;
  }
  const matchNoun = lines.length === 1 ? 'matching line' : 'matching lines';
  if (more) {
    return `(Showing ${lines.length} ${matchNoun}; more after line ${scanned.to}. `
      + `Use ${resumeArguments(resourceUri, more.offset)} with the same pattern to continue; omit pattern to read body.)`;
  }
  if (start !== undefined) {
    return `(Found ${lines.length} ${matchNoun} in ${range} of ${totalLines}. `
      + `Omit pattern and read around a match with ${resumeArguments(resourceUri, start)}.)`;
  }
  const hints: string[] = [];
  const restart = scanned.from > 1 && scanned.from <= scanned.to;
  if (restart) {
    hints.push(`started at line ${scanned.from}; use ${resumeArguments(resourceUri, 1)} to search from start`);
  }
  if (value.facts.pagesWithoutText) {
    hints.push(`${value.facts.pagesWithoutText} page${value.facts.pagesWithoutText === 1 ? '' : 's'} without text layer`);
  }
  if (value.facts.visualOnlyObjectCount) {
    hints.push(`${value.facts.visualOnlyObjectCount} visual-only object${value.facts.visualOnlyObjectCount === 1 ? '' : 's'} not searched`);
  }
  const scopeLabel = value.part?.kind === 'page' ? `page ${value.part.index} text (${range})`
    : value.part?.kind === 'slide' ? `slide ${value.part.index} text (${range})`
    : value.part?.kind === 'sheet' && value.part.label ? `sheet ${quote(value.part.label, 40)} (${range})`
    : value.part?.kind === 'section' ? `section ${value.part.index} (${range})`
    : range;
  const location = scanned.from <= scanned.to ? `in ${scopeLabel}` : 'in this empty reading range';
  let suffix = hints.length ? `; ${hints.join('; ')}.` : '.';
  const baseCost = codePointLength(`(No match for  ${location}${suffix})`);
  const limit = footerLimit(restart ? resourceUri : undefined);
  if (baseCost > limit - 20) {
    suffix = '.';
  }
  const pattern = patternQuote(value.pattern, Math.max(10, limit - codePointLength(`(No match for  ${location}${suffix})`)));
  return `(No match for ${pattern} ${location}${suffix})`;
}

function navigationEnvelope(value: DocioNavigationValue): Envelope {
  const { changes, changeLength, limit } = readingPreamble(value);
  const showDocument = isDocumentReading(value) && value.documentDisclosure !== 'compact';
  const part = navigationPart(value, renderHeader(value, false), limit - changeLength);
  const explore = showDocument ? renderExplore(value.explore) : undefined;
  return {
    path: value.source.displayPath,
    preamble: [
      ...changes,
      renderHeader(value, value.notes.length > 0, part),
      ...(explore ? [explore] : []),
      ...renderNotes(value.notes, value.omitted, showDocument),
    ],
    preambleLimit: limit,
    context: [],
    footer: footer(value),
    footerResourceUri: value.resourceUri,
  };
}

export function renderNavigation(value: DocioNavigationValue): string {
  return renderEnvelope(navigationEnvelope(value), value.lines, value.scanned.from, value.scanned.to);
}

function navigationNotes(
  frozen: FrozenReading, selection: NavigationSelection, pool: NotePool, compact: boolean, showDocument: boolean, zeroMatches = false,
): { notes: NavigationNotes; explore: import('../read-window-types.js').ExploreResource[] } {
  const eligible = notesInWindow(pool, {
    first: 1, last: frozen.totalLines, part: frozen.part, units: frozen.units, showDocument,
  }).filter(note => (showDocument && note.scope === 'document')
    || (frozen.part !== undefined && note.unit?.kind === frozen.part.kind && note.unit.index === frozen.part.index)
    || (zeroMatches && (note.code === 'PDF_VISUAL_GRAPHICS_PRESENT' || note.code === 'PDF_SPARSE_TEXT_OVER_IMAGE'
      || note.code === 'PDF_NO_NATIVE_TEXT')));
  const { changeLength, limit } = readingPreamble(frozen);
  const available = limit - changeLength;
  const headerValue = isDocumentReading(frozen) && !showDocument
    ? { ...frozen, documentDisclosure: 'compact' as const } : frozen;
  const header = renderHeader(headerValue, false, navigationPart(selection, renderHeader(headerValue, false), available));
  const afterHeader = available - 1 - codePointLength(header);
  const explore = compact || !showDocument ? [] : selectExplore(frozen.explore, Math.max(0, afterHeader));
  const exploreLine = renderExplore(explore);
  const exploreCost = exploreLine ? 1 + codePointLength(exploreLine) : 0;
  return {
    explore,
    notes: selectNotes(eligible, pool.diagnostics, frozen.diagnosticsRoute,
      compact ? 0 : Math.max(0, afterHeader - exploreCost), showDocument),
  };
}

function shortEntry(hit: NavigationHit, line: NavigationLine, bytes: number): NavigationLine | undefined {
  if (!hit.shorter) {
    const clipped = fitReadingExcerpt(line, bytes);
    return clipped && { ...line, text: clipped.text };
  }
  const escaped = (text: string) => escapeReadingLine({ number: hit.number, text });
  const text = hit.shorter(candidate => numberedLineBytes(escaped(candidate)) <= bytes);
  return text === undefined ? undefined : { ...line, text: escaped(text).text };
}

export async function planNavigation(
  frozen: FrozenReading,
  selection: NavigationSelection,
  options: NavigationOptions,
): Promise<DocioNavigationValue> {
  options.signal?.throwIfAborted();
  const { offset, explicitLimit, targetBytes, maxBytes } = options;
  const { resourceUri, root, route, source, part, facts, totalLines, sourceChanged, versionHistoryHelp } = frozen;
  const hits: NavigationHit[] = [];
  const lines: NavigationLine[] = [];
  const prefixBytes = [0];
  const spans = frozen.units?.spans ?? [];
  let spanIndex = 0;
  let stopped = false;
  for (const hit of selection.hits) {
    if (hit === undefined) {
      await setImmediate();
      options.signal?.throwIfAborted();
      continue;
    }
    const line = escapeReadingLine(hit);
    const bytes = prefixBytes.at(-1)! + numberedLineBytes(line);
    if (lines.length > 0 && (lines.length >= (explicitLimit ?? Infinity) || bytes > maxBytes
      || (explicitLimit === undefined && bytes > targetBytes))) {
      stopped = true;
      break;
    }
    while (spans[spanIndex] && spans[spanIndex]!.endLine < hit.number) {
      spanIndex += 1;
    }
    const span = spans[spanIndex];
    const unit = span && span.startLine <= hit.number ? { kind: frozen.units!.kind, index: span.unit } : undefined;
    hits.push(hit);
    lines.push(unit ? { ...line, unit } : line);
    prefixBytes.push(bytes);
  }

  const navigation: ReadingNavigation = selection.kind === 'docio-search'
    ? { kind: selection.kind, pattern: selection.pattern }
    : { kind: selection.kind };
  const documentReading = isDocumentReading(frozen);
  const showDocument = documentReading && (options.discloseDocument ?? true);
  const compactDisclosure = documentReading && !showDocument;
  const pool = prepareNotes(frozen.alerts, { format: source.format, part, unitTotal: facts.unitTotal });

  function result(
    shown: NavigationLine[],
    details: { notes: NavigationNotes; explore: import('../read-window-types.js').ExploreResource[] },
  ): DocioNavigationValue {
    const more = stopped || shown.length < lines.length;
    const to = more ? shown.at(-1)!.number : totalLines;
    return {
      ...navigation, schemaVersion: 5, resourceUri, root, route, source, facts, totalLines,
      ...(sourceChanged && { sourceChanged }),
      ...(versionHistoryHelp && { versionHistoryHelp }),
      ...(frozen.sheetReorderedNote && { sheetReorderedNote: frozen.sheetReorderedNote }),
      ...(compactDisclosure ? { documentDisclosure: 'compact' as const } : {}),
      ...(details.explore.length ? { explore: details.explore } : {}),
      ...(part ? { part } : {}),
      scanned: { from: offset, to }, lines: shown, notes: details.notes.notes, omitted: { ...details.notes.omitted, related: 0 },
      more: more ? { offset: to + 1 } : null,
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

  const zeroMatches = selection.kind === 'docio-search' && lines.length === 0;
  const notes = navigationNotes(frozen, selection, pool, false, showDocument, zeroMatches);
  let count = lines.length;
  for (;;) {
    const fitted = attempt(lines.slice(0, count), notes, prefixBytes[count]!);
    if (fitted.value) {
      return fitted.value;
    }
    if (count <= 1) {
      break;
    }
    count = Math.max(1, Math.min(count - 1, fitPrefix(prefixBytes, fitted.room)));
  }

  const deferred = navigationNotes(frozen, selection, pool, true, showDocument, zeroMatches);
  const compact = attempt(lines.slice(0, count), deferred, prefixBytes[count]!);
  if (compact.value) {
    return compact.value;
  }
  const short = count ? shortEntry(hits[0]!, lines[0]!, compact.room) : undefined;
  const shortened = short && attempt([short], deferred, numberedLineBytes(short)).value;
  if (!shortened) {
    throw new DocumentError('DOCUMENT_TOO_LARGE', 'The output byte limit cannot hold the document navigation envelope.');
  }
  return shortened;
}
