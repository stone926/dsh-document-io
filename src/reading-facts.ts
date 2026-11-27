import { createHash } from 'node:crypto';
import type { ReadingLine } from './read-window-types.js';
import type {
  AlertDto,
  LineRange,
  PdfPageSpan,
  ReferenceDto,
  ResourceAlert,
  ResourceReference,
  TextUnits,
  UnitKind,
  UnitSpan,
} from './resource-types.js';

const CURSOR_PREFIX = 'c_';

export function numberedLineBytes(line: ReadingLine): number {
  return Buffer.byteLength(line.text) + String(line.number).length + 3;
}
const CURSOR_HEX_LENGTH = 16;
const CURSOR_SHAPE = new RegExp(`^${CURSOR_PREFIX}[0-9a-f]{${CURSOR_HEX_LENGTH}}$`, 'u');

export interface LineExtent {
  startLine: number;
  endLine: number;
}

export function publicReference(reference: ReferenceDto): ReferenceDto {
  const { label, kind } = reference;
  if (reference.status === 'available') {
    return { label, kind, status: 'available', uri: reference.uri, reason: null };
  }
  if (reference.status === 'unavailable') {
    return { label, kind, status: 'unavailable', uri: null, reason: reference.reason };
  }
  return { label, kind, status: 'blocked', uri: reference.uri, reason: reference.reason };
}

export function publicAlert(alert: AlertDto): AlertDto {
  return { code: alert.code, message: alert.message, severity: alert.severity };
}

export function publicAlerts(alerts: readonly AlertDto[] | undefined): AlertDto[] {
  return (alerts ?? []).map(publicAlert);
}

export function lineRange(start: number, end: number = start): LineRange {
  return { start, end };
}

export function rangeInWindow(range: LineRange, first: number, last: number): boolean {
  return range.start <= last && range.end >= first;
}

export function referenceInWindow(reference: ResourceReference, first: number, last: number): boolean {
  if (reference.scope === 'document') {
    return true;
  }
  return (reference.lines ?? []).some(range => rangeInWindow(range, first, last));
}

export function shiftRanges(ranges: readonly LineRange[], delta: number): LineRange[] {
  return ranges.map(range => ({ start: range.start + delta, end: range.end + delta }));
}

export function rebaseRanges(
  ranges: readonly LineRange[],
  parentStart: number,
  parentEnd: number,
  childStart: number,
): LineRange[] {
  const result: LineRange[] = [];
  for (const range of ranges) {
    const start = Math.max(range.start, parentStart);
    const end = Math.min(range.end, parentEnd);
    if (start <= end) {
      result.push({ start: start - parentStart + childStart, end: end - parentStart + childStart });
    }
  }
  return result;
}

export function mergeRanges(ranges: readonly LineRange[]): LineRange[] {
  const sorted = [...ranges].sort((a, b) => a.start - b.start || a.end - b.end);
  const result: LineRange[] = [];
  for (const range of sorted) {
    const previous = result.at(-1);
    if (previous && range.start <= previous.end + 1) {
      previous.end = Math.max(previous.end, range.end);
    } else {
      result.push({ start: range.start, end: range.end });
    }
  }
  return result;
}

export interface CopiedLines {
  parentStart: number;
  parentEnd: number;
  childStart: number;
}

export function rebaseOverParts(ranges: readonly LineRange[], parts: readonly CopiedLines[]): LineRange[] {
  const rebased = parts.flatMap(part => rebaseRanges(ranges, part.parentStart, part.parentEnd, part.childStart));
  return mergeRanges(rebased);
}

const UNLOCATED_ALERT = JSON.stringify([null, null]);

function alertOrigin(alert: ResourceAlert): string {
  const unit = alert.unit ? `${alert.unit.kind}:${alert.unit.index}` : null;
  return JSON.stringify([unit, alert.source ?? null]);
}

export function distinctLeafAlerts(alerts: readonly ResourceAlert[]): ResourceAlert[] {
  const groups = new Map<string, Map<string, ResourceAlert>>();
  for (const alert of alerts) {
    const key = `${alert.code}:${alert.message}`;
    const group = groups.get(key) ?? new Map<string, ResourceAlert>();
    const origin = alertOrigin(alert);
    const previous = group.get(origin);
    const lines = previous?.lines && alert.lines ? mergeRanges([...previous.lines, ...alert.lines]) : alert.lines ?? previous?.lines;
    group.set(origin, lines ? { ...alert, lines } : alert);
    groups.set(key, group);
  }
  const result: ResourceAlert[] = [];
  for (const group of groups.values()) {
    const located = [...group.entries()].filter(([origin]) => origin !== UNLOCATED_ALERT).map(([, alert]) => alert);
    result.push(...(located.length ? located : group.values()));
  }
  return result;
}

export function foldUnitSpans(
  entries: Iterable<{ unit: number | undefined; startLine: number; endLine: number; label?: string }>,
): UnitSpan[] {
  const spans: UnitSpan[] = [];
  for (const entry of entries) {
    if (entry.unit === undefined || entry.endLine < entry.startLine) {
      continue;
    }
    const previous = spans.at(-1);
    if (previous && previous.unit === entry.unit) {
      previous.endLine = Math.max(previous.endLine, entry.endLine);
      continue;
    }
    if (previous && entry.startLine <= previous.endLine) {
      continue;
    }
    spans.push({
      unit: entry.unit,
      startLine: entry.startLine,
      endLine: entry.endLine,
      ...(entry.label !== undefined ? { label: entry.label } : {}),
    });
  }
  return spans;
}

export function pdfUnits(pageSpans: readonly PdfPageSpan[], total: number): TextUnits {
  return {
    kind: 'page',
    total,
    spans: pageSpans.map(span => ({ unit: span.page, startLine: span.startLine, endLine: span.endLine })),
  };
}

export function clipUnits(units: TextUnits, first: number, last: number): TextUnits {
  const spans: UnitSpan[] = [];
  for (const span of units.spans) {
    if (span.startLine > last || span.endLine < first) {
      continue;
    }
    spans.push({ ...span, startLine: Math.max(span.startLine, first), endLine: Math.min(span.endLine, last) });
  }
  return { kind: units.kind, total: units.total, spans };
}

export function singleUnit(kind: UnitKind, unit: number, total: number, lineCount: number, label?: string): TextUnits {
  const span: UnitSpan = { unit, startLine: 1, endLine: lineCount, ...(label !== undefined ? { label } : {}) };
  return { kind, total, spans: lineCount > 0 ? [span] : [] };
}

export function revisionCursor(stateKey: string, route: string, revision: string | null | undefined): string {
  const identity = JSON.stringify([stateKey, route, revision ?? null]);
  const digest = createHash('sha256').update(identity).digest('hex');
  return `${CURSOR_PREFIX}${digest.slice(0, CURSOR_HEX_LENGTH)}`;
}

export function cursorSupplied(cursor: string | undefined): cursor is string {
  return cursor !== undefined;
}

export function isRevisionCursor(cursor: string): boolean {
  return CURSOR_SHAPE.test(cursor);
}

export function staleCursorMessage(name: string): string {
  return `${name} changed after the earlier lines were read, so their line numbers no longer apply. `
    + 'Read it again from offset=1 without cursor.';
}

export function foreignCursorMessage(name: string): string {
  return `The cursor does not belong to the current reading of ${name}. Either ${name} changed after the earlier `
    + 'lines were read, or the cursor comes from another document, page, sheet or resource. '
    + 'Read again from offset=1 without cursor.';
}

export const MALFORMED_CURSOR_MESSAGE =
  'cursor must be the c_ token printed in the footer of the previous result, copied unchanged; omit it to start a reading';
