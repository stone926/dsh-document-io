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
  // Sequence views keep the root document identity when they select the whole
  // resource; pages, sheets, ranges and hidden layers are sub-leaf views.
  const sequenceDocument = view.kind === 'sequence'
    && view.plan.selector.kind === 'resource'
    && (!view.plan.content || view.plan.content === 'visible');
  const document = reading ? isDocumentReading(reading) : sequenceDocument;
  if (!tracker || !agent) {
    return {
      header: document, explore: document, notes: document, formulaLegend: true,
      ...(document ? { documentReading: true } : {}),
    };
  }
  const flags = tracker.planDisclosure(agent, source.mount, source.version, reading?.route ?? 'reading.txt', {
    isDocumentReading: document,
    recalculated: !!(reading?.facts.recalculated ?? view.plan.recalculate),
    hasFormulaLegend: reading?.alerts.some(alert => alert.code === 'WORKBOOK_FORMULA_LEGEND') ?? true,
    forceHeader: !!notice.sourceChanged, targetDpi: dpi,
  });
  return document ? { ...flags, documentReading: true } : flags;
}

export function pendingReading(value: TextResult, flags: DocumentDisclosureFlags | undefined,
  agent: unknown, onDelivered?: () => void): PendingDelivery {
  const viewGroups = value.kind === 'docio-view' ? groupLines(value) : undefined;
  const source = value.source ?? viewGroups?.find(group => group.source)?.source;
  if (!source) throw new TypeError('Missing document source.');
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
    agent, mount: source.mount, version: source.version, receipt: { hints, rows },
    hasSourceChanged: !!value.sourceChanged, hasVersionHistoryHelp: !!value.versionHistoryHelp, onDelivered,
  };
  if (value.kind === 'docio-view') {
    for (const line of value.hints ?? []) hints.add(line);
    for (const group of viewGroups!) {
      for (const line of group.hints) hints.add(line);
      if (value.mode === 'text') addRows(parseResourceUri(group.file_path).route, group.lines);
    }
    const document = flags?.documentReading === true;
    const hintLines = [...(value.hints ?? []), ...viewGroups!.flatMap(group => group.hints)];
    const exploreLine = document ? hintLines.find(line => line.startsWith('(Explore: ')) : undefined;
    const documentNotes = document && flags?.notes !== false
      ? hintLines.filter(line => line.startsWith('(Note: ')) : undefined;
    return {
      ...pending, route: parseResourceUri(value.groups[0]!.file_path).route,
      isDocumentReading: document, view: true,
      ...(document && flags?.header ? { disclosedHeader: true } : {}),
      ...(exploreLine ? { exploreLine } : {}),
      ...(documentNotes?.length ? { documentNotes } : {}),
    };
  }
  const envelope = value.kind === 'docio-text' ? textEnvelope(value) : navigationEnvelope(value);
  for (const line of envelope.preamble) hints.add(line);
  if (value.kind === 'docio-text') addRows(value.route, value.lines);
  const document = isDocumentReading(value);
  const headerText = envelope.preamble.find(line => line.startsWith('(Base '));
  const disclosedHeader = !!headerText && document && !!flags?.header && value.documentDisclosure !== 'compact';
  const documentNotes = document && flags?.notes && !value.omitted.notes
    ? renderNotes(value.notes, value.omitted, value.kind !== 'docio-search' && value.documentDisclosure !== 'compact') : undefined;
  return {
    ...pending, route: value.route, isDocumentReading: document, disclosedHeader, headerText,
    exploreLine: envelope.preamble.find(line => line.startsWith('(Explore: ')),
    documentNotes,
    lineSpan: value.kind === 'docio-text' && value.lines.length
      ? { start: value.lines[0]!.number, end: value.lines.at(-1)!.number } : undefined,
  };
}
