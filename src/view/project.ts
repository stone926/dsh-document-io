import { setImmediate } from 'node:timers/promises';
import type { ReadingLine, NavigationUnit } from '../read-window-types.js';
import type { StructuredCell } from '../structured-cells.js';
import { SCAN_CHUNK_LINES, type FrozenReading } from '../reading-navigation.js';
import { ContextExpansion } from './context.js';
import { DocumentError } from '../errors.js';
import { createOutline } from './outline.js';
import { acrossRegex, canProbe, literalMatcher, matchRegex, maySpanLines, probeJoined } from './search-window.js';
import { MAX_JOIN_LINES, createSearch, searchScopeAlerts } from './search.js';
import { cellLocation, type CellLocation } from './cell-matches.js';
import type { DocumentLeaf, FileLeaf, TextLeaf } from './resources.js';
import type { ViewPlan } from './plan.js';
import type { Interval } from './intervals.js';

export interface ViewLine extends ReadingLine, CellLocation {
  role: 'body' | 'outline' | 'hit' | 'context';
  unit?: NavigationUnit;
  cells?: StructuredCell[];
  forHit?: number;
  matchStart?: number;
  matchEnd?: number;
}

// Windows may start inside an expanded hit. Replay only the possible contributing starts.
function scanStart(plan: ViewPlan, from: number, lo: number): number {
  const extra = plan.operation.kind === 'literal' || plan.operation.kind === 'regex' && maySpanLines(plan.operation)
    ? MAX_JOIN_LINES - 1 : 0;
  return Math.max(lo, from - plan.after - extra);
}

// Search emits ordered hit spans. Expand against the original lines, never an excerpt.
// No gap, page boundary or unselected line is crossed. Each line has exactly one final role.
async function* matches(reading: FrozenReading, scan: ReturnType<typeof createSearch>, plan: ViewPlan, from: number, range: Interval,
  signal: AbortSignal): AsyncGenerator<ViewLine> {
  const lo = Math.max(range.start, from);
  const context = new ContextExpansion(plan, lo);
  const line = (number: number) => reading.lines[number - 1]!;
  const marker = (number: number) => reading.lineMarkers?.get(number);
  for (let start = scanStart(plan, lo, range.start); start <= range.end; start += SCAN_CHUNK_LINES) {
    const last = Math.min(range.end, start + SCAN_CHUNK_LINES - 1);
    for (const hit of scan(start, range.end, last)) {
      if (!hit) {
        await setImmediate(undefined, { signal });
        continue;
      }
      for (const row of context.hit(hit.number, hit.endNumber)) {
        const tag = marker(row.number);
        yield { ...row, text: line(row.number), ...(tag && { marker: tag }),
          ...(row.role === 'hit' && cellLocation(hit)) };
      }
    }
    for (const row of context.advance(last)) {
      const tag = marker(row.number);
      yield { ...row, text: line(row.number), ...(tag && { marker: tag }) };
    }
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
  signal: AbortSignal, allowImageGuidance = true): AsyncGenerator<ViewLine> {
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
          yield { number: n++, text: line.text, ...(line.marker && { marker: line.marker }), role: 'body' };
        }
      }
    }
    return;
  }
  if (plan.operation.kind === 'outline') {
    const entries = createOutline(reading, { allowImageGuidance });
    for (const range of plan.lines) {
      const start = Math.max(from, range.start), end = Math.min(range.end, leaf.totalLines);
      if (start > end) continue;
      for (const entry of entries(start, end, range.start)) {
        if (!entry) await setImmediate(undefined, { signal });
        else yield { ...entry, role: 'outline' };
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

// Buffer only the possible match span and a bounded ring of context previews.
// The head of the queue advances by one so that overlapping matches survive.
async function* fileRows(leaf: FileLeaf, plan: ViewPlan, from: number): AsyncGenerator<ViewLine> {
  const { operation, before, lines } = plan;
  const literal = operation.kind === 'literal' ? literalMatcher(operation.pattern) : undefined;
  const regex = operation.kind === 'regex' ? operation : undefined;
  const lookahead = regex && maySpanLines(regex) ? MAX_JOIN_LINES : 1;
  const batch = regex && lookahead > 1 && canProbe(regex) ? lookahead : 1;
  const previous: string[] = [];
  const queue: (ReadingLine & { bytes: number })[] = [];
  let bytes = 0, range = 0;
  let context: ContextExpansion | undefined;

  function* scan(checkJoined = true): Generator<ViewLine> {
    const { number, text, bytes: size } = queue[0]!;
    let spans = regex && checkJoined && queue.length > 1 ? acrossRegex(regex, queue.slice(0, lookahead)) : undefined;
    if (!spans) {
      const single = regex ? matchRegex(regex, text) : literal!(text);
      if (single) spans = [single];
    }
    const rows = spans ? context!.hit(number, number + spans.length - 1) : context!.advance(number);
    for (const item of rows) {
      const index = item.number - number;
      const raw = index < 0 ? previous[item.number % before]! : queue[index]!.text;
      const span = item.role === 'hit' && spans?.[index];
      yield { ...item, text: span ? hitPreview(raw, leaf.previewLength, span.start, span.end - span.start) : raw };
    }
    if (before) previous[number % before] = text.slice(0, leaf.previewLength + 1);
    bytes -= size;
    queue.shift();
  }

  for await (const row of leaf.stream) {
    const { number, text } = row;
    while (lines[range] && number > lines[range]!.end) {
      while (queue.length) yield* scan();
      range++;
      context = undefined;
    }
    const selected = lines[range];
    if (!selected) break;
    if (number < scanStart(plan, from, selected.start)) continue;
    if (operation.kind === 'text') {
      if (number >= from) yield { ...row, role: 'body' };
      continue;
    }
    if (operation.kind === 'outline') {
      if (number >= from && /^ {0,3}#{1,6}(?:\s|$)/u.test(text)) yield { ...row, role: 'outline' };
      continue;
    }
    const size = Buffer.byteLength(text);
    if (size > leaf.maxSearchBytes) {
      throw new DocumentError('DOCUMENT_TOO_LARGE', 'A selected text line exceeds the search input budget.');
    }
    while (queue.length && bytes + size + queue.length > leaf.maxSearchBytes) yield* scan();
    context ??= new ContextExpansion(plan, Math.max(from, selected.start));
    queue.push({ ...row, bytes: size });
    bytes += size;
    if (queue.length === lookahead + batch - 1) {
      const checkJoined = batch === 1 || probeJoined(regex!, queue);
      for (let i = 0; i < batch; i++) yield* scan(checkJoined);
    }
  }
  while (queue.length) yield* scan();
}

export async function* project(leaf: TextLeaf, plan: ViewPlan, from: number, limit: number,
  signal: AbortSignal, allowImageGuidance = true): AsyncGenerator<ViewLine> {
  if (leaf.kind === 'file') {
    yield* fileRows(leaf, plan, from);
    return;
  }
  let cursor = 0;
  for await (const row of documentRows(leaf, plan, from, limit, signal, allowImageGuidance)) {
    const part = leaf.reading.part;
    const units = leaf.reading.units;
    if (part) {
      row.unit ??= { kind: part.kind, index: part.index, ...(part.label !== undefined && { label: part.label }) };
    } else if (units) {
      while (units.spans[cursor] && units.spans[cursor]!.endLine < row.number) cursor++;
      const span = units.spans[cursor];
      if (span && span.startLine <= row.number) {
        row.unit = { kind: units.kind, index: span.unit, ...(span.label && { label: span.label }) };
      }
    }
    yield row;
  }
}
