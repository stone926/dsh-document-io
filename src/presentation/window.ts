import { DocumentError } from '../errors.js';
import { clipUnits } from '../reading-facts.js';
import type { DocioTextValue, NavigationUnit, ReadingContext, ReadingLine, WindowCandidate } from '../read-window-types.js';
import { resourceWindow } from '../view/plan.js';
import { codePointLength } from './escape.js';
import { fitReadingExcerpt } from './excerpt.js';
import { isDocumentReading, renderHeader } from './header.js';
import { notesInWindow, readingNotes, renderNotes, selectNotes } from './notes.js';
import { headerDisclosure, type SeenNotice } from './disclosed.js';
import { planRepetitions } from './repetitions.js';
import type { ImageGuidance } from './image-guidance.js';
import { compactSeenFigures, relatedInWindow, renderExplore, renderRelated, selectExplore, selectRelated, undisclosedExplore } from './related.js';
import {
  assertEnvelope, envelopeBytes, escapeReadingLine, fitPrefix, linePrefixBytes, numberedLineBytes,
  readingPreamble, selectMerges, shouldOmitHeader, textEnvelope, type Envelope,
} from './text.js';

export interface DocumentDisclosureFlags extends ImageGuidance {
  header: boolean;
  explore: boolean;
  notes: boolean;
  formulaLegend?: boolean;
  tableLegend?: boolean;
  allowOffice?: boolean;
  coveredLines?: (route: string, start: number, end: number) => boolean;
  coveredContext?: (route: string, offset: number, lines: readonly ReadingLine[]) => boolean;
  visibleImageRoutes?: ReadonlySet<string>;
  seenNotice?: SeenNotice;
}

export interface WindowOptions {
  summarizeRepetitions?: boolean;
  explicitLimit?: number;
  targetBytes: number;
  maxBytes: number;
  cells?: boolean;
  discloseDocument?: boolean;
  disclosure?: DocumentDisclosureFlags;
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

export function takeContext(
  context: ReadingContext | undefined,
  offset: number,
  adjacent = false,
): ReadingContext | undefined {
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
  if (adjacent) {
    lines.length = lines[0]?.marker === 'sheet' ? 1 : 0;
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
  const spans = candidate.units?.spans ?? [];
  let spanCursor = 0;
  const partUnit: NavigationUnit | undefined = part
    ? { kind: part.kind, index: part.index, ...(part.label !== undefined && { label: part.label }) }
    : undefined;
  const lines = compactSeenFigures(candidate.lines, candidate.references, options.disclosure?.visibleImageRoutes, source)
    .map(raw => {
      const escaped = escapeReadingLine(raw);
      let unit = partUnit;
      if (!unit && candidate.units) {
        while (spans[spanCursor] && spans[spanCursor]!.endLine < escaped.number) spanCursor++;
        const span = spans[spanCursor];
        if (span && span.startLine <= escaped.number) {
          unit = { kind: candidate.units.kind, index: span.unit, ...(span.label !== undefined && { label: span.label }) };
        }
      }
      return { ...escaped, role: 'body' as const, ...(unit ? { unit } : {}) };
    });
  const prefix = linePrefixBytes(lines);
  const { changeLength, limit: preambleLimit } = readingPreamble(candidate);
  const documentReading = isDocumentReading(candidate);
  const baseDisclose = options.discloseDocument ?? true;
  const showHeader = documentReading && (options.disclosure ? options.disclosure.header : baseDisclose);
  const showExplore = documentReading ? (options.disclosure ? options.disclosure.explore || !!options.disclosure.seenNotice : baseDisclose)
    : offset === 1 && !!candidate.explore?.length;
  const showNotes = documentReading && (options.disclosure ? options.disclosure.notes : baseDisclose);
  const showFormulaLegend = options.disclosure?.formulaLegend ?? (documentReading ? showNotes : true);
  const headerState = headerDisclosure(documentReading && !showHeader && !showNotes);
  const pool = readingNotes(candidate, options.disclosure?.seenNotice);

  const facts = { ...candidate.facts };
  if (part?.kind === 'page' && options.disclosure?.coveredLines?.(route, 1, 1)) delete facts.hiddenSummary;
  const adjacent = options.disclosure?.coveredContext?.(route, offset, candidate.context?.lines ?? []);
  const context = takeContext(candidate.context, offset, adjacent);
  const defaultCount = lines.length ? Math.max(1, fitPrefix(prefix, targetBytes)) : 0;
  let proposed = explicitLimit === undefined ? snapToUnit(candidate, defaultCount)
    : Math.min(lines.length, explicitLimit);
  if (explicitLimit === undefined && targetBytes < maxBytes && proposed < lines.length
    && offset + lines.length - 1 >= totalLines) {
    const remainingBytes = prefix[lines.length]! - prefix[proposed]!;
    if (remainingBytes <= Math.floor(targetBytes * 0.4) && prefix[lines.length]! <= maxBytes) {
      proposed = lines.length;
    }
  }

  function selection(
    count: number,
    tableContext: ReadingContext | undefined,
    clipped = false,
    compact = false,
  ): DocioTextValue {
    const last = offset + count - 1;
    const explore = showExplore ? undisclosedExplore(candidate, options.disclosure?.seenNotice,
      (start, end) => (offset <= start && end <= last && !clipped) || !!options.disclosure?.coveredLines?.(route, start, end),
      options.disclosure?.allowImageGuidance !== false && options.disclosure?.allowOffice !== false) : [];
    const units = candidate.units
      ? { ...clipUnits(candidate.units, offset, last), exact: candidate.units.exact }
      : undefined;
    const eligibleNotes = notesInWindow(pool, {
      first: offset, last, units, part, showDocument: showNotes, showFormulaLegend,
      showTableLegend: options.disclosure?.tableLegend,
      visibleImageRoutes: options.disclosure?.visibleImageRoutes,
      visibleImageUnits: options.disclosure?.visibleImageUnits,
      imageLimit: options.disclosure?.imageLimit,
      allowImageGuidance: options.disclosure?.allowImageGuidance,
    });
    const eligibleRelated = relatedInWindow(
      candidate.references, offset, last, options.disclosure?.visibleImageRoutes,
    );
    const bare = {
      kind: 'docio-text' as const, path: source.displayPath, mode: 'text' as const,
      root, route, resourceUri, source, facts, offset, totalLines,
      ...(candidate.sourceChanged && { sourceChanged: candidate.sourceChanged }),
      ...(candidate.versionHistoryHelp && { versionHistoryHelp: candidate.versionHistoryHelp }),
      ...(!adjacent && candidate.sheetReorderedNote && { sheetReorderedNote: candidate.sheetReorderedNote }),
      ...headerState,
      ...(part ? { part } : {}),
      ...(units ? { units } : {}),
      ...(tableContext ? { context: tableContext } : {}),
    };

    const selectedSlice = lines.slice(0, count);
    const relatedOverflow = renderRelated(root, [], eligibleRelated.length);
    const mayOmitHeader = shouldOmitHeader({
      ...bare,
      explore: showExplore && !compact ? explore : undefined,
      notes: eligibleNotes,
      related: eligibleRelated,
      omitted: { notes: 0, related: 0, diagnostics: showNotes ? pool.diagnostics : 0, diagnosticsRoute },
      lines: selectedSlice,
    }, showNotes);
    const header = mayOmitHeader ? undefined : renderHeader({ ...bare, lines: selectedSlice });
    const reservedCharacters = [header, relatedOverflow]
      .reduce((sum, line) => sum + (line ? 1 + codePointLength(line) : 0), changeLength);
    const pickedExplore = showExplore && !compact
      ? selectExplore(explore, Math.max(0, preambleLimit - reservedCharacters))
      : [];
    const exploreLine = renderExplore(pickedExplore);
    const exploreCharacters = exploreLine ? 1 + codePointLength(exploreLine) : 0;
    const pickedNotes = selectNotes(
      eligibleNotes, showNotes ? pool.diagnostics : 0, diagnosticsRoute,
      compact ? 0 : preambleLimit - reservedCharacters - exploreCharacters, showNotes, pickedExplore,
    );
    const noteCharacters = renderNotes(pickedNotes.notes, pickedNotes.omitted, showNotes)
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
      window: resourceWindow(candidate, stop, last, explicitLimit, options.cells ? { cells: true } : undefined),
      notes: pickedNotes.notes,
      related: related.related,
      omitted: { ...pickedNotes.omitted, related: related.omitted },
    };
  }

  function finish(value: DocioTextValue, envelope: Envelope, selected: DocioTextValue['lines']): DocioTextValue {
    assertEnvelope(envelope, offset);
    const result = { ...value, lines: selected };
    if (options.summarizeRepetitions && explicitLimit === undefined && offset === 1) {
      const repeats = planRepetitions(result, candidate);
      if (repeats.length) result.repetitions = repeats;
    }
    return result;
  }

  function attempt(count: number, tableContext: ReadingContext | undefined, compact: boolean) {
    const selected = lines.slice(0, count);
    const value = { ...selection(count, tableContext, false, compact), lines: selected };
    const envelope = textEnvelope(value);
    const room = maxBytes - envelopeBytes(envelope, count > 0);
    if (prefix[count]! <= room) {
      return { value: finish(value, envelope, selected), room };
    }
    if (count === 1) {
      const capped = selection(count, tableContext, true, compact);
      const cappedEnvelope = textEnvelope({ ...capped, lines: [lines[0]!] });
      const line = fitReadingExcerpt(lines[0]!, maxBytes - envelopeBytes(cappedEnvelope, true));
      if (line) {
        const firstUnit = lines[0]!.unit;
        const finalValue = { ...capped, lines: [{ ...line, role: 'body' as const, ...(firstUnit ? { unit: firstUnit } : {}) }] };
        const finalEnvelope = textEnvelope(finalValue);
        if (numberedLineBytes(line) + envelopeBytes(finalEnvelope, true) <= maxBytes) {
          return { value: finish(finalValue, finalEnvelope, finalValue.lines), room };
        }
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
