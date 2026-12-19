import type { SourceChangeNotice } from '../resource-types.js';
import type { BoundView } from '../view/reading.js';
import type { TextResult } from '../presentation/reading.js';
import type { DocumentDisclosureFlags } from '../presentation/window.js';
import type { PendingDelivery, SessionDisclosureTracker } from './session-disclosure.js';
import { isDocumentReading } from '../presentation/header.js';
import { numberedLine, textEnvelope } from '../presentation/text.js';
import { navigationEnvelope } from '../presentation/navigation.js';
import { groupLines } from '../view/result.js';
import { renderNotes } from '../presentation/notes.js';
import type { ReadingLine } from '../read-window-types.js';
import { parseResourceUri } from '../resource-uri.js';

export function disclosureFor(binding: BoundView, notice: SourceChangeNotice, tracker: SessionDisclosureTracker | undefined,
  agent: unknown, dpi: number): DocumentDisclosureFlags {
  const { source, view } = binding;
  const reading = view.kind === 'sequence' ? undefined : view.reading;
  const context = view.kind === 'body' ? view.reading.context : undefined;
  const document = reading ? isDocumentReading(reading) : false;
  if (!tracker || !agent) return { header: document, explore: document, notes: document, formulaLegend: true };
  const sheetHeaderLines = context && context.lines.length > 1 && /^\[Sheet \d+\/\d+ /u.test(context.lines[0]!.text)
    ? { start: context.lines[1]!.number, end: context.lines.at(-1)!.number } : undefined;
  return tracker.planDisclosure(agent, source.mount, source.version, reading?.route ?? 'reading.txt', {
    isDocumentReading: document, hasExploreCandidates: !!reading?.explore?.length,
    recalculated: !!(reading?.facts.recalculated ?? view.plan.recalculate),
    hasFormulaLegend: reading?.alerts.some(alert => alert.code === 'WORKBOOK_FORMULA_LEGEND') ?? true,
    sheetHeaderLines, forceHeader: !!notice.sourceChanged, targetDpi: dpi,
  });
}

export function pendingReading(value: TextResult, flags: DocumentDisclosureFlags | undefined,
  agent: unknown, onDelivered?: () => void): PendingDelivery {
  if (!value.source) throw new TypeError('Missing document source.');
  // Keep a bounded receipt for the actual body rows, independent of heading,
  // search and repeated-context rows that happen to carry the same numbers.
  const rows = new Map<string, Set<string>>();
  const hints = new Set<string>();
  const addRows = (route: string, lines: readonly ReadingLine[]) => {
    const expected = rows.get(route) ?? new Set<string>();
    for (const line of lines) expected.add(numberedLine(line));
    rows.set(route, expected);
  };
  const pending = {
    agent, mount: value.source.mount, version: value.source.version, receipt: { hints, rows },
    hasSourceChanged: !!value.sourceChanged, hasVersionHistoryHelp: !!value.versionHistoryHelp, onDelivered,
  };
  if (value.kind === 'docio-view') {
    for (const line of value.hints ?? []) hints.add(line);
    for (const group of groupLines(value)) {
      for (const line of group.hints) hints.add(line);
      if (value.mode === 'text') addRows(parseResourceUri(group.file_path).route, group.lines);
    }
    return { ...pending, route: parseResourceUri(value.groups[0]!.file_path).route, isDocumentReading: false, view: true };
  }
  const envelope = value.kind === 'docio-text' ? textEnvelope(value) : navigationEnvelope(value);
  for (const line of envelope.preamble) hints.add(line);
  if (value.kind === 'docio-text') addRows(value.route, value.lines);
  const document = isDocumentReading(value);
  const headerText = envelope.preamble.find(line => line.startsWith('(Base '));
  const disclosedHeader = !!headerText && document && !!flags?.header && value.documentDisclosure !== 'compact';
  const documentNotes = document && flags?.notes && !value.omitted.notes
    ? renderNotes(value.notes, value.omitted, value.documentDisclosure !== 'compact') : undefined;
  return {
    ...pending, route: value.route, isDocumentReading: document, disclosedHeader, headerText,
    hasExplore: !!value.explore?.length,
    documentNotes,
    lineSpan: value.kind === 'docio-text' && value.lines.length
      ? { start: value.lines[0]!.number, end: value.lines.at(-1)!.number } : undefined,
  };
}
