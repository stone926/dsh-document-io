import { imageGuidance, pageRanges, type ImageGuidance } from './image-guidance.js';
import type { ReadingNote, ReadingPart, ReadingUnits, ReadingOmissions, WindowCandidate } from '../read-window-types.js';
import type { SeenNotice } from './disclosed.js';
import type { ResourceAlert, UnitKind } from '../resource-types.js';
import { mergeRanges, rangeInWindow } from '../reading-facts.js';
import { readingAlertPriority } from '../reading-semantics.js';
import { codePointLength } from './escape.js';
import { resourceRoute } from './header.js';
import { isWord } from '../document-formats.js';
import { FORMULA_ORIGIN_NOTE_CODE } from '../formula-legend.js';
import { asNote, partialFormulaAlert, FORMULA_LEGEND_NOTE_CODE, isQueryScopedNote, PDF_DECODING_NOTES, POLICIES, wordMaterial, type NoteContext } from './note-policy.js';
import { formatNoteLines, noteLine, noteText, type NoteOutput } from './note-lines.js';

export { FORMULA_LEGEND_NOTE_CODE, isQueryScopedNote, hasNotePolicy, type NoteContext } from './note-policy.js';
export { noteText, type NoteOutput } from './note-lines.js';

const NOTES_LIMIT = 6;
const NOTES_CHARACTERS = 900;
const AGGREGATABLE_UNIT_KINDS = new Set<UnitKind>(['page', 'slide', 'section']);

function withImageHint(note: ReadingNote, options: ImageGuidance, noTextPages?: readonly number[]): ReadingNote {
  const rendered = POLICIES.get(note.code)?.text?.(note);
  if (rendered && typeof rendered !== 'string' && rendered.action === 'image') {
    return imageGuidance(note, options, noTextPages);
  }
  return note;
}

export interface NoteWindows extends ImageGuidance {
  visibleImageRoutes?: ReadonlySet<string>;
  selected?: (range: { start: number; end: number }) => boolean;
  first: number;
  last: number;
  units?: ReadingUnits;
  part?: ReadingPart;
  showDocument: boolean;
  showFormulaLegend?: boolean;
  showTableLegend?: boolean;
}

function matchesWindow(alert: ResourceAlert, window: NoteWindows, visibleUnits: ReadonlySet<number>): boolean {
  const { part, units } = window;
  if (part && alert.unit) {
    if (part.kind !== alert.unit.kind || part.index !== alert.unit.index) {
      return false;
    }
    if (alert.lines?.length) {
      return alert.lines.some(range => window.selected?.(range) ?? rangeInWindow(range, window.first, window.last));
    }
    return true;
  }
  if (alert.lines?.length) {
    return alert.lines.some(range => window.selected?.(range) ?? rangeInWindow(range, window.first, window.last));
  }
  return !!alert.unit && alert.unit.kind === units?.kind && visibleUnits.has(alert.unit.index);
}

function located(alert: ResourceAlert): boolean {
  return Boolean(alert.unit || alert.lines?.length);
}

function condition(alert: ResourceAlert): string {
  const identity = [alert.code, alert.impact ?? null, alert.params?.condition ?? null];
  return alert.code.startsWith('EBOOK_')
    ? JSON.stringify([...identity, alert.source ?? null, alert.params?.elements ?? null])
    : JSON.stringify(identity);
}

function groupKey(alert: ResourceAlert): string {
  if (alert.unit) {
    return JSON.stringify([condition(alert), alert.unit.kind, alert.unit.index]);
  }
  return JSON.stringify([condition(alert), alert.lines ?? null, alert.params ?? null]);
}

function mergeAlerts(first: ResourceAlert, next: ResourceAlert): ResourceAlert {
  const count = first.count !== undefined || next.count !== undefined
    ? (first.count ?? 0) + (next.count ?? 0)
    : undefined;
  const lines = mergeRanges([...(first.lines ?? []), ...(next.lines ?? [])]);
  const severity = [first.severity, next.severity].includes('error') ? 'error'
    : [first.severity, next.severity].includes('warning') ? 'warning'
    : first.severity;
  return {
    ...first, severity,
    ...(count !== undefined ? { count } : {}),
    ...(lines.length ? { lines } : {}),
  };
}

function pageNote(alerts: readonly ResourceAlert[], pages: number[], context: NoteContext): ResourceAlert | undefined {
  const first = alerts[0];
  if (!first) {
    return undefined;
  }
  if (context.part?.kind === 'page') {
    return alerts.find(alert => alert.unit?.index === context.part!.index);
  }
  return {
    ...first,
    unit: undefined,
    count: pages.length || undefined,
    params: {
      ...(pages.length ? { pages: pageRanges(pages) } : {}),
      ...(context.unitTotal !== undefined ? { pageTotal: context.unitTotal } : {}),
    },
  };
}

interface ScopedAlert {
  alert: ResourceAlert;
  scope: ReadingNote['scope'];
}

export interface NotePool {
  groups: ScopedAlert[];
  diagnostics: number;
  noTextPages?: number[];
}

function prepareNotes(alerts: readonly ResourceAlert[], context: NoteContext): NotePool {
  const groups = new Map<string, ScopedAlert>();
  const noTextPages: ResourceAlert[] = [];
  const word = isWord(context.format);
  const applicable = (alert: ResourceAlert) => {
    const policy = POLICIES.get(alert.code);
    return policy?.audience === 'reader' && (!policy.applies || policy.applies(alert, context))
      && !(word && alert.impact === 'none') ? policy : undefined;
  };
  const withLocation = new Set(alerts.filter(alert => located(alert) && applicable(alert)).map(condition));
  let diagnosticsCount = 0;
  for (const alert of alerts) {
    if (alert.code === 'PDF_NO_NATIVE_TEXT') {
      noTextPages.push(alert);
      continue;
    }
    const hasLocation = located(alert);
    if (POLICIES.get(alert.code)?.audience === 'header') {
      continue;
    }
    const policy = applicable(alert);
    if (!policy || (!hasLocation && (policy.scope === 'unit' || withLocation.has(condition(alert))))) {
      diagnosticsCount += 1;
      continue;
    }
    // Group document-level counts by their reader-visible meaning. Two
    // decoders may contribute separate counts with the same wording.
    const wordGroup = word && wordMaterial(alert) && !alert.unit && !!alert.count;
    const key = wordGroup && partialFormulaAlert(alert.code) ? 'word-partial-formulas' : groupKey(alert);
    const existing = groups.get(key);
    if (existing) {
      existing.alert = mergeAlerts(existing.alert, alert);
      continue;
    }
    const scope = policy.scope === 'unit' || (policy.scope === 'located' && hasLocation && !wordGroup)
      ? 'unit' : 'document';
    groups.set(key, { alert, scope });
  }
  const pages = [...new Set(noTextPages.flatMap(alert => alert.unit?.kind === 'page' ? [alert.unit.index] : []))]
    .sort((a, b) => a - b);
  const aggregated = pageNote(noTextPages, pages, context);
  if (aggregated) {
    groups.set('PDF_NO_NATIVE_TEXT', { alert: aggregated, scope: context.part?.kind === 'page' ? 'unit' : 'document' });
  }
  const entries = [...groups.values()].sort((a, b) => readingAlertPriority(a.alert) - readingAlertPriority(b.alert));
  return {
    groups: entries,
    ...(pages.length && { noTextPages: pages }),
    diagnostics: diagnosticsCount,
  };
}

type NoteSource = Pick<WindowCandidate, 'source' | 'part' | 'facts' | 'units' | 'route' | 'diagnosticsRoute' | 'alerts'>;

export function readingNotes(reading: NoteSource, seen?: SeenNotice): NotePool {
  const { source, part, route, diagnosticsRoute } = reading;
  const pool = prepareNotes(reading.alerts, { format: source.format, part,
    unitTotal: reading.facts.unitTotal ?? reading.units?.total });
  if (!seen) return pool;
  const diagnostics = omittedLine({ notes: 0, diagnostics: pool.diagnostics, diagnosticsRoute }, true);
  if (diagnostics && seen(route, diagnostics)) pool.diagnostics = 0;
  pool.groups = pool.groups.filter(({ alert, scope }) => {
    if (scope !== 'document' || alert.code !== 'WORD_EXTERNAL_STORIES') return true;
    const text = noteLine(asNote(alert, scope));
    return !text || !seen(route, text);
  });
  return pool;
}

function higherSeverity(first: string, next: string): string {
  if (first === 'error' || next === 'error') return 'error';
  if (first === 'warning' || next === 'warning') return 'warning';
  return first;
}

function aggregateCrossUnitNotes(notes: readonly ReadingNote[]): ReadingNote[] {
  const decodingByPage = new Map<number, string[]>();
  for (const note of notes) {
    if (note.unit?.kind === 'page' && PDF_DECODING_NOTES.has(note.code)) {
      const codes = decodingByPage.get(note.unit.index) ?? [];
      codes.push(note.code);
      decodingByPage.set(note.unit.index, codes);
    }
  }
  const keyFor = (note: ReadingNote): string | undefined => {
    if (note.scope !== 'unit' || !note.unit || !AGGREGATABLE_UNIT_KINDS.has(note.unit.kind)) return;
    // Keep related decoding failures together. Coverage is a measurement,
    // so different percentages still describe the same reading limitation.
    const params = note.code === 'PDF_SPARSE_TEXT_OVER_IMAGE' ? undefined : note.params;
    const decoding = note.unit.kind === 'page' && PDF_DECODING_NOTES.has(note.code)
      ? decodingByPage.get(note.unit.index)?.sort() : undefined;
    return JSON.stringify([note.code, note.unit.kind, note.impact, params, decoding]);
  };
  const grouped = new Map<string, ReadingNote[]>();
  for (const note of notes) {
    const key = keyFor(note);
    if (!key) continue;
    const list = grouped.get(key) ?? [];
    list.push(note);
    grouped.set(key, list);
  }
  const emitted = new Set<string>();
  const result: ReadingNote[] = [];
  for (const note of notes) {
    const key = keyFor(note);
    if (!key) {
      result.push(note);
      continue;
    }
    if (emitted.has(key)) continue;
    const members = grouped.get(key)!;
    const indices = [...new Set(members.map(member => member.unit!.index))].sort((a, b) => a - b);
    if (indices.length < 2) {
      result.push(note);
      continue;
    }
    emitted.add(key);
    let count: number | undefined;
    let severity = members[0]!.severity;
    for (const member of members) {
      if (member.count !== undefined) count = (count ?? 0) + member.count;
      severity = higherSeverity(severity, member.severity);
    }
    const { unit: _unit, ...rest } = members[0]!;
    if (note.code === 'PDF_SPARSE_TEXT_OVER_IMAGE') {
      let minPercent = Infinity, maxPercent = -Infinity;
      for (const member of members) {
        const value = member.params?.percent;
        if (typeof value !== 'number') { minPercent = NaN; break; }
        minPercent = Math.min(minPercent, value);
        maxPercent = Math.max(maxPercent, value);
      }
      if (!Number.isFinite(minPercent)) delete rest.params;
      else if (minPercent !== maxPercent) rest.params = { minPercent, maxPercent };
    }
    result.push({
      ...rest,
      severity,
      units: { kind: members[0]!.unit!.kind, indices },
      ...(count !== undefined ? { count } : {}),
    });
  }
  return result;
}

// Scope and budget each leaf before combining unit notes.
export function sharedPageNotes(selections: ReadingNote[][], options: ImageGuidance): string[] {
  const lifted: ReadingNote[] = [];
  for (const selection of selections) {
    const local: ReadingNote[] = [];
    for (const note of selection) {
      if (note.unit?.kind !== 'page' && note.unit?.kind !== 'slide') local.push(note);
      else if (selections.length === 1) local.push(withImageHint(note, options));
      else lifted.push(note);
    }
    selection.splice(0, selection.length, ...local);
  }
  lifted.sort((a, b) => readingAlertPriority(a) - readingAlertPriority(b));
  return formatNoteLines(aggregateCrossUnitNotes(lifted).map(note => withImageHint(note, options)));
}

export function notesInWindow(pool: NotePool, window: NoteWindows): ReadingNote[] {
  const visibleUnits = new Set(window.units?.spans.map(span => span.unit));
  const merged = new Map<string, ReadingNote>();
  const ordered: ReadingNote[] = [];
  for (const { alert, scope } of pool.groups) {
    if (alert.code === 'TABLE_COORDINATE_LEGEND' && window.showTableLegend === false) continue;
    let visible: boolean;
    if (isQueryScopedNote(alert.code)) {
      visible = true;
    } else if (alert.code === FORMULA_LEGEND_NOTE_CODE) {
      visible = !alert.lines?.length || matchesWindow(alert, window, visibleUnits);
    } else {
      visible = scope === 'document' ? window.showDocument
        : matchesWindow(alert, window, visibleUnits);
    }
    if (!visible) continue;
    if (alert.code === 'WORKSHEET_DRAWING_PREVIEW' || alert.code === 'WORD_DRAWING_PREVIEW') {
      const route = alert.params?.route;
      if (window.allowImageGuidance === false || typeof route !== 'string' || window.visibleImageRoutes?.has(route)) continue;
    }
    const note = asNote(alert, scope);
    if (note.code === FORMULA_LEGEND_NOTE_CODE && window.showFormulaLegend === false) note.code = FORMULA_ORIGIN_NOTE_CODE;
    const key = JSON.stringify([note.code, note.scope, note.unit ?? null, note.impact ?? null, note.params ?? null]);
    const existing = merged.get(key);
    if (existing) {
      if (existing.count !== undefined || note.count !== undefined) {
        existing.count = (existing.count ?? 0) + (note.count ?? 0);
      }
      existing.severity = higherSeverity(existing.severity, note.severity);
      continue;
    }
    merged.set(key, note);
    ordered.push(note);
  }
  const result = window.part ? ordered : aggregateCrossUnitNotes(ordered);
  return result.map(note => withImageHint(note, window, pool.noTextPages));
}

type OmittedNotes = Pick<ReadingOmissions, 'notes' | 'diagnostics' | 'diagnosticsRoute'>;

export function omittedLine(omitted: OmittedNotes, includeDiagnostics: boolean): string | undefined {
  const counts = [];
  if (omitted.notes) counts.push(`${omitted.notes} more note${omitted.notes === 1 ? '' : 's'}`);
  if (includeDiagnostics && omitted.diagnosticsRoute && omitted.diagnostics) {
    counts.push(`${omitted.diagnostics} diagnostic${omitted.diagnostics === 1 ? '' : 's'}`);
  }
  if (!counts.length) {
    return undefined;
  }
  const route = omitted.diagnosticsRoute ? `: ${resourceRoute(omitted.diagnosticsRoute)}` : '';
  return `(+${counts.join(', ')}${route})`;
}

export function renderNotes(notes: readonly ReadingNote[], omitted: OmittedNotes, includeDiagnostics = true): string[] {
  const result = formatNoteLines(notes);
  const rest = omittedLine(omitted, includeDiagnostics);
  return rest ? [...result, rest] : result;
}

function withNoteMessage(note: ReadingNote, output?: NoteOutput): ReadingNote {
  const message = noteText(note, output);
  return message ? { ...note, message } : note;
}

export function selectNotes(
  eligible: readonly ReadingNote[],
  diagnosticsCount: number,
  diagnosticsRoute: string | undefined,
  characters: number = NOTES_CHARACTERS,
  includeDiagnostics = true,
  explore?: readonly { route: string }[],
  noteOutput?: NoteOutput,
): { notes: ReadingNote[]; omitted: Omit<ReadingOmissions, 'related'> } {
  const cap = Math.min(characters, NOTES_CHARACTERS);
  const notes: ReadingNote[] = [];
  const listed = explore?.some(item => item.route === diagnosticsRoute ||
    (diagnosticsRoute?.endsWith('issues.txt') && item.route === diagnosticsRoute.replace(/issues\.txt$/u, 'index.txt')));
  const omitted = { notes: eligible.length, diagnostics: diagnosticsCount,
    ...(diagnosticsRoute && !listed ? { diagnosticsRoute } : {}) };
  for (const note of eligible) {
    if (notes.length === NOTES_LIMIT) {
      break;
    }
    const enriched = withNoteMessage(note, noteOutput);
    const candidate = [...notes, enriched];
    const rendered = renderNotes(candidate, { ...omitted, notes: omitted.notes - 1 }, includeDiagnostics);
    const total = codePointLength(rendered.join('\n'));
    if (total <= cap) {
      notes.push(enriched);
      omitted.notes -= 1;
    }
  }
  return { notes, omitted };
}


export function resultNotes(
  alerts: readonly ResourceAlert[],
  format: string,
  options: ImageGuidance = {},
  noteOutput?: NoteOutput,
): ReadingNote[] {
  const pool = prepareNotes(alerts, { format });
  const notes = aggregateCrossUnitNotes(pool.groups.map(({ alert, scope }) => asNote(alert, scope)));
  return selectNotes(
    notes.map(note => withImageHint(note, options, pool.noTextPages)),
    0,
    undefined,
    NOTES_CHARACTERS,
    true,
    undefined,
    noteOutput,
  ).notes;
}
