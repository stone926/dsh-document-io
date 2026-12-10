import { DocumentError } from '../errors.js';
import { clipUnits } from '../reading-facts.js';
import type { DocioTextValue, ReadingContext, ReadingLine, WindowCandidate } from '../read-window-types.js';
import { readingContinuationUri } from '../resource-uri.js';
import { codePointLength } from './escape.js';
import { fitReadingExcerpt } from './excerpt.js';
import { isDocumentReading, renderHeader } from './header.js';
import { notesInWindow, prepareNotes, renderNotes, selectNotes } from './notes.js';
import { relatedInWindow, renderExplore, renderRelated, selectExplore, selectRelated } from './related.js';
import {
  assertEnvelope, contextIntro, envelopeBytes, escapeReadingLine, fitPrefix, linePrefixBytes, numberedLineBytes,
  readingPreamble, selectMerges, textEnvelope, type Envelope,
} from './text.js';

export interface WindowOptions {
  explicitLimit?: number;
  targetBytes: number;
  maxBytes: number;
  discloseDocument?: boolean;
}

const CONTEXT_BYTES = 1024;

function snapToUnit(candidate: WindowCandidate, count: number): number {
  const { offset, units, totalLines } = candidate;
  if (offset + count - 1 >= totalLines) {
    return count;
  }
  const keepAtLeast = Math.ceil(count * 2 / 3);
  let boundary = 0;
  for (const span of units?.spans ?? []) {
    const keep = span.startLine - offset;
    if (keep >= keepAtLeast && keep <= count) {
      boundary = Math.max(boundary, keep);
    }
  }
  return boundary || count;
}

function takeContext(context: ReadingContext | undefined, offset: number): ReadingContext | undefined {
  if (!context) {
    return undefined;
  }
  const lines: ReadingLine[] = [];
  let bytes = 0;
  for (const source of context.lines) {
    if (source.number >= offset) {
      continue;
    }
    const line = escapeReadingLine(source);
    const size = numberedLineBytes(line);
    if (bytes + size <= CONTEXT_BYTES) {
      lines.push(line);
      bytes += size;
    }
  }
  const merges = selectMerges(context.merges);
  return lines.length || merges.length ? { lines, ...(merges.length ? { merges } : {}) } : undefined;
}

function cannotFit(): never {
  throw new DocumentError('DOCUMENT_TOO_LARGE', 'The output byte limit cannot hold the document reading envelope.');
}

export function planWindow(candidate: WindowCandidate, options: WindowOptions): DocioTextValue {
  const { root, route, resourceUri, source, part, offset, totalLines, diagnosticsRoute } = candidate;
  const { explicitLimit, targetBytes, maxBytes } = options;
  const lines = candidate.lines.map(escapeReadingLine);
  const prefix = linePrefixBytes(lines);
  const { changeLength, limit: preambleLimit } = readingPreamble(candidate);
  const documentReading = isDocumentReading(candidate);
  const showDocument = documentReading && (options.discloseDocument ?? true);
  const compactDisclosure = documentReading && !showDocument;
  const pool = prepareNotes(candidate.alerts, { format: source.format, part,
    unitTotal: candidate.facts.unitTotal ?? candidate.units?.total });

  const facts = { ...candidate.facts };
  const context = takeContext(candidate.context, offset);
  const defaultCount = lines.length ? Math.max(1, fitPrefix(prefix, targetBytes)) : 0;
  const proposed = explicitLimit === undefined ? snapToUnit(candidate, defaultCount)
    : Math.min(lines.length, explicitLimit);

  function selection(
    count: number,
    tableContext: ReadingContext | undefined,
    clipped = false,
    compact = false,
  ): DocioTextValue {
    const last = offset + count - 1;
    const units = candidate.units
      ? { ...clipUnits(candidate.units, offset, last), exact: candidate.units.exact }
      : undefined;
    const eligibleNotes = notesInWindow(pool, { first: offset, last, units, part, showDocument });
    const eligibleRelated = relatedInWindow(candidate.references, offset, last);
    const bare = {
      kind: 'docio-text' as const,
      schemaVersion: 5 as const,
      root, route, resourceUri, source, facts, offset, totalLines,
      ...(candidate.sourceChanged && { sourceChanged: candidate.sourceChanged }),
      ...(candidate.versionHistoryHelp && { versionHistoryHelp: candidate.versionHistoryHelp }),
      ...(candidate.sheetReorderedNote && { sheetReorderedNote: candidate.sheetReorderedNote }),
      ...(compactDisclosure ? { documentDisclosure: 'compact' as const } : {}),
      ...(part ? { part } : {}),
      ...(units ? { units } : {}),
      ...(tableContext ? { context: tableContext } : {}),
    };

    const header = renderHeader(bare, false);
    const intro = contextIntro(tableContext);
    const relatedOverflow = renderRelated(root, [], eligibleRelated.length);
    const reservedCharacters = [header, intro, relatedOverflow]
      .reduce((sum, line) => sum + (line ? 1 + codePointLength(line) : 0), changeLength);
    const pickedExplore = showDocument && !compact
      ? selectExplore(candidate.explore, Math.max(0, preambleLimit - reservedCharacters))
      : [];
    const exploreLine = renderExplore(pickedExplore);
    const exploreCharacters = exploreLine ? 1 + codePointLength(exploreLine) : 0;
    const pickedNotes = selectNotes(
      eligibleNotes, pool.diagnostics, diagnosticsRoute,
      compact ? 0 : preambleLimit - reservedCharacters - exploreCharacters, showDocument,
    );
    const noteCharacters = renderNotes(pickedNotes.notes, pickedNotes.omitted, showDocument)
      .reduce((sum, line) => sum + 1 + codePointLength(line), 0);
    const relatedReserve = relatedOverflow ? 1 + codePointLength(relatedOverflow) : 0;
    const related = selectRelated(
      root, eligibleRelated, compact ? 0 : preambleLimit - exploreCharacters - noteCharacters - reservedCharacters + relatedReserve,
    );

    const end = last >= totalLines;
    const stop = end ? 'end' : explicitLimit === undefined ? 'window'
      : count === explicitLimit && !clipped ? 'limit' : 'cap';
    return {
      ...bare,
      ...(pickedExplore.length ? { explore: pickedExplore } : {}),
      lines: [],
      window: { stop, next: end ? null : { file_path: readingContinuationUri(candidate), offset: last + 1 } },
      notes: pickedNotes.notes,
      related: related.related,
      omitted: { ...pickedNotes.omitted, related: related.omitted },
    };
  }

  function finish(value: DocioTextValue, envelope: Envelope, selected: ReadingLine[]): DocioTextValue {
    assertEnvelope(envelope, offset);
    return { ...value, lines: selected };
  }

  function attempt(count: number, tableContext: ReadingContext | undefined, compact: boolean) {
    const value = selection(count, tableContext, false, compact);
    const envelope = textEnvelope(value);
    const room = maxBytes - envelopeBytes(envelope, count > 0);
    if (prefix[count]! <= room) {
      return { value: finish(value, envelope, lines.slice(0, count)), room };
    }
    if (count === 1) {
      const capped = selection(count, tableContext, true, compact);
      const cappedEnvelope = textEnvelope(capped);
      const line = fitReadingExcerpt(lines[0]!, maxBytes - envelopeBytes(cappedEnvelope, true));
      if (line) {
        return { value: finish(capped, cappedEnvelope, [line]), room };
      }
    }
    return { room };
  }

  const minimum = lines.length > 0 ? 1 : 0;
  let count = Math.max(minimum, Math.min(proposed, fitPrefix(prefix, maxBytes)));
  for (;;) {
    const fitted = attempt(count, context, false);
    if (fitted.value) {
      return fitted.value;
    }
    if (count <= minimum) {
      break;
    }
    count = Math.max(minimum, Math.min(count - 1, fitPrefix(prefix, fitted.room)));
  }
  return (context && attempt(minimum, undefined, false).value) ?? attempt(minimum, undefined, true).value
    ?? cannotFit();
}
