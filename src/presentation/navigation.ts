import { setImmediate } from 'node:timers/promises';
import { DocumentError } from '../errors.js';
import type { DocioNavigationValue, ReadingLine, ReadingNavigation } from '../read-window-types.js';
import type { FrozenReading, NavigationLine } from '../reading-navigation.js';
import { codePointLength, quote } from './escape.js';
import { fitReadingExcerpt } from './excerpt.js';
import { FOOTER_LIMIT, resumeArguments, withSelectors, type ReadSelectors } from './footer.js';
import { renderHeader } from './header.js';
import { notesInWindow, prepareNotes, renderNotes, selectNotes, type NotePool } from './notes.js';
import {
  assertEnvelope, envelopeBytes, escapeReadingLine, fitPrefix, numberedLineBytes, PREAMBLE_LIMIT, renderEnvelope,
  type Envelope,
} from './text.js';

export interface NavigationOptions {
  offset: number;
  explicitLimit?: number;
  targetBytes: number;
  maxBytes: number;
  args: ReadSelectors;
  signal?: AbortSignal;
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

function navigationPart(value: ReadingNavigation, header: string): string {
  const cap = Math.max(20, PREAMBLE_LIMIT - codePointLength(header) - 80);
  return value.kind === 'docio-outline' ? 'outline' : `search ${patternQuote(value.pattern, Math.min(205, cap))}`;
}

function footer(args: ReadSelectors, value: DocioNavigationValue): string {
  const { kind, scanned, lines, more, totalLines, cursor } = value;
  const range = `lines ${scanned.from}-${scanned.to}`;
  const start = lines[0]?.number;
  if (kind === 'docio-outline') {
    if (scanned.to < scanned.from) {
      return '(Outline: 0 entries in this empty reading range.)';
    }
    const noun = lines.length === 1 ? 'entry' : 'entries';
    if (more) {
      return withSelectors(args, `(Outline: ${lines.length} ${noun} through line ${scanned.to}. `
        + `Use ${resumeArguments(more.offset, cursor)} with view="outline"`, ' to continue.)');
    }
    const listed = `(Outline: ${lines.length} ${noun} for ${range} of ${totalLines}.`;
    return start === undefined ? `${listed})`
      : withSelectors(args, `${listed} Read from an entry with ${resumeArguments(start, cursor)}`, '.)');
  }
  if (more) {
    return withSelectors(args, `(Showing ${lines.length} matching lines; more after line ${scanned.to}. `
      + `Use ${resumeArguments(more.offset, cursor)} with the same pattern`, ' to continue.)');
  }
  if (start !== undefined) {
    return withSelectors(args, `(Found ${lines.length} matching lines in ${range} of ${totalLines}. `
      + `Read around a match with ${resumeArguments(start, cursor)}`, '.)');
  }
  const location = scanned.from <= scanned.to ? `in ${range}.` : 'in this empty reading range.';
  const pattern = patternQuote(value.pattern, FOOTER_LIMIT - codePointLength(`(No match for  ${location})`));
  return `(No match for ${pattern} ${location})`;
}

function navigationEnvelope(args: ReadSelectors, value: DocioNavigationValue): Envelope {
  const part = navigationPart(value, renderHeader(value, false));
  return {
    path: value.source.displayPath,
    preamble: [renderHeader(value, value.notes.length > 0, part),
      ...renderNotes(value.notes, value.omitted)],
    context: [],
    footer: footer(args, value),
  };
}

export function renderNavigation(args: ReadSelectors, value: DocioNavigationValue): string {
  return renderEnvelope(navigationEnvelope(args, value), value.lines, value.scanned.from, value.scanned.to);
}

function navigationNotes(
  frozen: FrozenReading, selection: NavigationSelection, pool: NotePool, compact: boolean,
): NavigationNotes {
  const eligible = notesInWindow(pool, { first: 1, last: frozen.totalLines, showDocument: true })
    .filter(note => note.scope === 'document');
  const header = renderHeader(frozen, false, navigationPart(selection, renderHeader(frozen, false)));
  return selectNotes(eligible, pool.diagnostics, frozen.diagnosticsRoute,
    compact ? 0 : PREAMBLE_LIMIT - 1 - codePointLength(header));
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
  const { offset, explicitLimit, targetBytes, maxBytes, args } = options;
  const { resourceUri, root, route, source, part, facts, totalLines, cursor } = frozen;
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
  const pool = prepareNotes(frozen.alerts, { format: source.format, unitTotal: facts.unitTotal });

  function result(shown: NavigationLine[], details: NavigationNotes): DocioNavigationValue {
    const more = stopped || shown.length < lines.length;
    const to = more ? shown.at(-1)!.number : totalLines;
    return {
      ...navigation, schemaVersion: 5, resourceUri, root, route, source, cursor, facts, totalLines,
      ...(part ? { part } : {}),
      scanned: { from: offset, to }, lines: shown, notes: details.notes, omitted: { ...details.omitted, related: 0 },
      more: more ? { offset: to + 1 } : null,
    };
  }

  function attempt(shown: NavigationLine[], details: NavigationNotes, body: number) {
    const value = result(shown, details);
    const envelope = navigationEnvelope(args, value);
    const room = maxBytes - envelopeBytes(envelope, shown.length > 0);
    if (body > room) {
      return { room };
    }
    assertEnvelope(envelope, offset);
    return { value, room };
  }

  const notes = navigationNotes(frozen, selection, pool, false);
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

  const deferred = navigationNotes(frozen, selection, pool, true);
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
