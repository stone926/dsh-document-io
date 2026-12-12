import { setImmediate } from 'node:timers/promises';
import type { ReadingLine, NavigationUnit } from '../read-window-types.js';
import { SCAN_CHUNK_LINES, type FrozenReading } from '../reading-navigation.js';
import { ContextExpansion } from './context.js';
import { DocumentError } from '../errors.js';
import { createOutline } from './outline.js';
import { searchKey, utf16OffsetInSource } from './search-projection.js';
import { MAX_JOIN_LINES, createSearch, searchScopeAlerts } from './search.js';
import type { DocumentLeaf, FileLeaf, TextLeaf } from './resources.js';
import type { ViewPlan } from './plan.js';
import type { Interval } from './intervals.js';

export interface ViewLine extends ReadingLine {
  role: 'body' | 'outline' | 'hit' | 'context';
  unit?: NavigationUnit;
  cell?: string;
  field?: string;
  forHit?: number;
  matchStart?: number;
  matchEnd?: number;
}

// Windows may start inside an expanded hit. Replay only the possible contributing starts.
function scanStart(plan: ViewPlan, from: number, lo: number): number {
  const extra = plan.operation.kind === 'literal' ? MAX_JOIN_LINES - 1 : 0;
  return Math.max(lo, from - plan.after - extra);
}

// Search emits ordered hit spans. Expand against the original lines, never an excerpt.
// No gap, page boundary or unselected line is crossed. Each line has exactly one final role.
async function* matches(reading: FrozenReading, scan: ReturnType<typeof createSearch>, plan: ViewPlan, from: number, range: Interval,
  signal: AbortSignal): AsyncGenerator<ViewLine> {
  const lo = Math.max(range.start, from);
  const context = new ContextExpansion(plan, lo);
  const line = (number: number) => reading.lines[number - 1]!;
  for (let start = scanStart(plan, lo, range.start); start <= range.end; start += SCAN_CHUNK_LINES) {
    const last = Math.min(range.end, start + SCAN_CHUNK_LINES - 1);
    for (const hit of scan(start, range.end, last)) {
      if (!hit) {
        await setImmediate(undefined, { signal });
        continue;
      }
      for (const row of context.hit(hit.number, hit.endNumber)) {
        yield { ...row, text: line(row.number),
          ...(row.role === 'hit' && hit.cell && { cell: hit.cell, field: hit.field }) };
      }
    }
    for (const row of context.advance(last)) yield { ...row, text: line(row.number) };
  }
}

function* segments(reading: FrozenReading, ranges: readonly Interval[]) {
  const cuts = new Set<number>([1, reading.totalLines + 1]);
  for (const span of reading.units?.spans ?? []) {
    cuts.add(span.startLine);
    cuts.add(span.endLine + 1);
  }
  for (const block of reading.searchContext?.blocks ?? []) {
    if (block.contentLayer === 'notes') {
      cuts.add(block.startLine);
      cuts.add(block.endLine + 1);
    }
  }
  const sorted = [...cuts].sort((a, b) => a - b);
  let cursor = 0;
  for (const range of ranges) {
    let start = range.start;
    const last = Math.min(range.end, reading.totalLines);
    while (start <= last) {
      while (cursor < sorted.length && sorted[cursor]! <= start) cursor++;
      const end = Math.min(last, sorted[cursor]! - 1);
      yield { start, end };
      start = end + 1;
    }
  }
}

async function* documentRows(leaf: DocumentLeaf, plan: ViewPlan, from: number, limit: number,
  signal: AbortSignal): AsyncGenerator<ViewLine> {
  const reading = leaf.reading;
  if ('offset' in reading) {
    let batch = reading;
    for (const range of plan.lines) {
      let n = Math.max(from, range.start);
      const last = Math.min(range.end, leaf.totalLines);
      while (n <= last) {
        signal.throwIfAborted();
        if (n !== batch.offset) {
          batch = await leaf.slice(n, Math.min(limit, last - n + 1));
          if (batch.route !== reading.route || batch.totalLines !== reading.totalLines) {
            throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Reading changed while selecting line ranges.');
          }
          reading.references.push(...batch.references);
          if (reading.units && batch.units) reading.units.spans.push(...batch.units.spans);
        }
        if (!batch.lines.length) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Reading made no line progress.');
        for (const line of batch.lines) {
          if (line.number > last) break;
          if (line.number !== n) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Unexpected reading line number.');
          yield { number: n++, text: line.text, role: 'body' };
        }
      }
    }
    return;
  }
  if (plan.operation.kind === 'outline') {
    const entries = createOutline(reading);
    for (const range of plan.lines) {
      const start = Math.max(from, range.start), end = Math.min(range.end, leaf.totalLines);
      if (start > end) continue;
      for (const entry of entries(start, end, range.start)) {
        if (!entry) await setImmediate(undefined, { signal });
        else yield { number: entry.number, text: entry.text, role: 'outline' };
      }
    }
    return;
  }
  if (!('pattern' in plan.operation)) throw new TypeError('Text reads require a line resource.');
  const scan = createSearch(reading, plan.operation.pattern, plan);
  const alerts = searchScopeAlerts(reading, plan.operation.kind === 'literal' ? plan.operation.pattern : undefined);
  if (alerts.length) reading.alerts = [...reading.alerts, ...alerts];
  for (const range of segments(reading, plan.lines)) {
    if (from <= range.end) yield* matches(reading, scan, plan, from, range, signal);
  }
}

function hitPreview(text: string, previewLength: number, at: number, width: number): string {
  let shown = text;
  if (text.length > previewLength) {
    const lead = Math.floor(Math.max(0, previewLength - width) / 2);
    let start = Math.min(text.length - previewLength, Math.max(0, at - lead));
    if (start > 0 && /[\uDC00-\uDFFF]/u.test(text[start]!)) start--;
    let end = Math.min(text.length, start + previewLength);
    if (end < text.length && /[\uD800-\uDBFF]/u.test(text[end - 1]!)) end--;
    shown = (start ? '…' : '') + text.slice(start, end) + (end < text.length ? '…' : '')
      + ' (excerpt: UTF-16 units ' + (start + 1) + '-' + end + ' of ' + text.length + ')';
  }
  return shown;
}

async function* fileRows(leaf: FileLeaf, plan: ViewPlan, from: number): AsyncGenerator<ViewLine> {
  const { operation, before, after, lines } = plan;
  const literal = operation.kind === 'literal' ? searchKey(operation.pattern) : undefined;
  const previous: string[] = [];
  let range = 0;
  let context: ContextExpansion | undefined;
  for await (const row of leaf.stream) {
    const { number, text } = row;
    while (lines[range] && number > lines[range]!.end) {
      range++;
      context = undefined;
    }
    const selected = lines[range];
    if (!selected) break;
    if (number < selected.start || number < from - after) continue;
    if (operation.kind === 'text') {
      if (number >= from) yield { ...row, role: 'body' };
      continue;
    }
    if (operation.kind === 'outline') {
      if (number >= from && /^ {0,3}#{1,6}(?:\s|$)/u.test(text)) yield { ...row, role: 'outline' };
      continue;
    }
    if (text.length > leaf.maxSearchBytes / 3 && Buffer.byteLength(text) > leaf.maxSearchBytes) {
      throw new DocumentError('DOCUMENT_TOO_LARGE', 'A selected text line exceeds the search input budget.');
    }
    context ??= new ContextExpansion(plan, Math.max(from, selected.start));
    const match = operation.kind === 'regex' ? operation.compiled.matcher(text) : undefined;
    const folded = match ? '' : searchKey(text);
    const position = match ? (match.find() ? match.start() : -1) : folded.indexOf(literal!);
    for (const item of position >= 0 ? context.hit(number) : context.advance(number)) {
      let shown = item.number === number ? text : previous[item.number % before]!;
      if (item.role === 'hit' && text.length > leaf.previewLength) {
        const at = match || folded.length === text.length ? position : utf16OffsetInSource(text, position);
        shown = hitPreview(text, leaf.previewLength, at, match ? match.end() - position : literal!.length);
      }
      yield { ...item, text: shown };
    }
    if (before) previous[number % before] = text.slice(0, leaf.previewLength + 1);
  }
}

export async function* project(leaf: TextLeaf, plan: ViewPlan, from: number, limit: number,
  signal: AbortSignal): AsyncGenerator<ViewLine> {
  if (leaf.kind === 'file') {
    yield* fileRows(leaf, plan, from);
    return;
  }
  let cursor = 0;
  for await (const row of documentRows(leaf, plan, from, limit, signal)) {
    const units = leaf.reading.units;
    if (units && !leaf.reading.part) {
      while (units.spans[cursor] && units.spans[cursor]!.endLine < row.number) cursor++;
      const span = units.spans[cursor];
      if (span && span.startLine <= row.number) {
        row.unit = { kind: units.kind, index: span.unit, ...(span.label && { label: span.label }) };
      }
    }
    yield row;
  }
}
