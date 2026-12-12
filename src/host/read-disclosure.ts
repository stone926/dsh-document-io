import type { SourceChangeNotice } from '../resource-types.js';
import type { BoundView } from '../view/reading.js';
import type { TextResult } from '../presentation/reading.js';
import type { DocumentDisclosureFlags } from '../presentation/window.js';
import type { PendingDelivery, SessionDisclosureTracker } from './session-disclosure.js';
import { isDocumentReading, renderHeader } from '../presentation/header.js';
import { shouldOmitHeader } from '../presentation/text.js';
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
  const pending = {
    agent, mount: value.source.mount, version: value.source.version,
    hasSourceChanged: !!value.sourceChanged, hasVersionHistoryHelp: !!value.versionHistoryHelp, onDelivered,
  };
  if (value.kind === 'docio-view') {
    return { ...pending, route: parseResourceUri(value.groups[0]!.file_path).route, isDocumentReading: false, view: true };
  }
  const document = isDocumentReading(value);
  const disclosedHeader = document && !!flags?.header && value.documentDisclosure !== 'compact';
  const headerText = disclosedHeader && value.kind === 'docio-text' && !shouldOmitHeader(value, !!flags?.notes)
    ? renderHeader(value, value.notes.length > 0) : undefined;
  const hasLegend = (recalculated: boolean, text: string) =>
    value.notes.some(note => note.code === 'WORKBOOK_FORMULA_LEGEND' && (note.params?.recalculated === true) === recalculated)
    || (value.kind === 'docio-text' && value.lines.some(line => line.text.includes(text)));
  return {
    ...pending, route: value.route, isDocumentReading: document, disclosedHeader, headerText,
    hasExplore: !!value.explore?.length,
    disclosedNotes: document && !!flags?.notes && !value.omitted.notes,
    hasDocNotesOrDiagnostics: value.notes.some(note => note.scope === 'document')
      || !!(value.omitted.diagnostics && value.omitted.diagnosticsRoute),
    hasFormulaLegend: hasLegend(false, 'cachedValue{=FORMULA}'),
    hasRecalcFormulaLegend: hasLegend(true, 'recalculatedValue{=FORMULA}'),
    lineSpan: value.kind === 'docio-text' && value.lines.length
      ? { start: value.lines[0]!.number, end: value.lines.at(-1)!.number } : undefined,
  };
}
