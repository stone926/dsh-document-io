import { effectiveDocumentReadBytes, type AdapterCaps } from '../config.js';
import { DocumentError } from '../errors.js';
import { parseResourceUri, sourceRootUri, VERSION_HISTORY_ROUTE } from '../resource-uri.js';
import type { SourceChangeNotice } from '../resource-types.js';
import type { ReadingNote, WindowCandidate } from '../read-window-types.js';
import type { CellResolver } from '../structured-cells.js';
import { continuation, type Position, type ViewPlan, type WindowRequest } from '../view/plan.js';
import { project, type ViewLine } from '../view/project.js';
import type { ViewResources, TextLeaf } from '../view/resources.js';
import { flattenGroups, type ViewGroup, type ViewResult } from '../view/result.js';
import { FORMULA_LEGEND_NOTE_CODE, readingNotes, notesInWindow, selectNotes } from './notes.js';
import { isUnitBannerMarker } from '../line-marker.js';
import { renderViewHints, type ViewHints } from './view-hints.js';
import { hiddenNotice, isDocumentReading, WORD_LAYOUT_FIELD } from './header.js';
import { needsWordLayoutNote } from '../word/word-image-routes.js';
import { compactSeenFigures, selectRelated, relatedInWindow, renderRelated, selectExplore, undisclosedExplore } from './related.js';
import { fitReadingExcerpt } from './excerpt.js';
import { escapeReadingLine, numberedLineBytes } from './text.js';
import { unitAddress } from './view-address.js';
import { renderView } from './view.js';
import { takeContext, type DocumentDisclosureFlags } from './window.js';

type Evidence = Pick<WindowCandidate, 'source' | 'route' | 'root' | 'alerts' | 'facts' | 'part' | 'units' | 'diagnosticsRoute'>
  & Partial<Pick<WindowCandidate, 'references' | 'explore'>>;

interface Draft {
  path: string;
  index: number;
  total: number;
  lines: ViewLine[];
  evidence?: Evidence;
  context?: WindowCandidate['context'];
  resolveCells?: CellResolver;
}

function groupOf(leaf: TextLeaf, lines: ViewLine[]): Draft {
  const result: Draft = { path: leaf.path, index: leaf.index, total: leaf.totalLines, lines };
  if (leaf.kind === 'document') {
    const { source, route, root, alerts, facts, part, units, diagnosticsRoute, references, explore, resolveCells } = leaf.reading;
    const first = lines[0];
    if (first?.role === 'body' && first.number > 1) result.context = 'lines' in leaf.reading && 'offset' in leaf.reading
      ? leaf.reading.context : leaf.reading.contextAt?.(first.number);
    result.evidence = { source, route, root, alerts, facts, part, units, diagnosticsRoute, references, explore };
    if (resolveCells) result.resolveCells = resolveCells;
  }
  return result;
}

// Sparse windows use membership, never the bounding box of the delivered lines.
function intersects(lines: readonly ViewLine[], { start, end }: { start: number; end: number }): boolean {
  let lo = 0, hi = lines.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (lines[mid]!.number < start) lo = mid + 1;
    else hi = mid;
  }
  return lo < lines.length && lines[lo]!.number <= end;
}

function sharedKey({ code, params }: Pick<ReadingNote, 'code' | 'params'>): string {
  return code === 'SEARCH_UNREAD_SHEET_MATCH' ? code + ':' + params?.sheet : code;
}

function present(draft: Draft, lines: ViewLine[], plan: ViewPlan, shown: Set<string>, hints: ViewHints,
  disclosure?: DocumentDisclosureFlags): ViewGroup {
  const { evidence } = draft;
  const group: ViewGroup = { file_path: draft.path, totalLines: draft.total, lines, hints: [] };
  if (!lines.length && plan.lines[0]!.start > draft.total) group.outside = true;
  if (!evidence) return group;
  const { part, units, facts, route, root, references } = evidence;
  const docRoot = isDocumentReading(evidence);
  const showDocument = docRoot ? (disclosure ? disclosure.notes : true) : true;
  const showExplore = docRoot ? (disclosure ? disclosure.explore || !!disclosure.seenNotice : true) : true;
  if (plan.operation.kind === 'text') {
    group.lines = compactSeenFigures(lines, references, disclosure?.visibleImageRoutes, evidence.source);
    if (docRoot && showDocument && facts.unitTotal && !disclosure?.coveredLines?.(route, 1, 1)) {
      group.showExtent = true;
    } else if (!part && route === 'reading.txt' && lines[0]?.number === 1 && lines[0].unit?.kind === 'section'
      && facts.unitTotal && !disclosure?.coveredLines?.(route, 1, 1)) {
      group.showExtent = true;
    }
  }
  if (part) group.part = part;
  group.facts = facts;
  const explore = plan.operation.kind === 'text' && showExplore
    && (docRoot || lines[0]?.number === 1) && !shown.has(route + ':explore')
    ? selectExplore(undisclosedExplore(evidence, disclosure?.seenNotice,
      (start, end) => !!disclosure?.coveredLines?.(route, start, end)
        || lines.filter(line => line.role === 'body' && line.number >= start && line.number <= end).length === end - start + 1,
      disclosure?.allowImageGuidance !== false && disclosure?.allowOffice !== false).filter(item => !shown.has(item.route))) : [];
  for (const item of explore) shown.add(item.route);
  if (explore.length) shown.add(route + ':explore');
  if (needsWordLayoutNote(route, lines[0])) shown.add('layout');

  const first = lines[0]?.number ?? 1, last = lines.at(-1)?.number ?? 0;
  const selected = (range: { start: number; end: number }) => lines.length ? intersects(lines, range)
    : !group.outside && plan.lines.some(part => part.end >= range.start && part.start <= range.end);
  // Scope alerts before aggregation: page-level text-layer warnings become a
  // single document note during preparation and lose their individual units.
  const visible = units && { ...units, spans: units.spans.filter(s => selected({ start: s.startLine, end: s.endLine })) };
  const indices = new Set(visible?.spans.map(span => span.unit));
  const alerts = evidence.alerts.filter(alert => (lines.length || !['WORKSHEET_HIDDEN_CONTENT', FORMULA_LEGEND_NOTE_CODE].includes(alert.code))
    && !shown.has(sharedKey(alert)) && (!alert.lines?.length || alert.lines.some(selected))
    && (!alert.unit || alert.unit.kind !== visible?.kind || indices.has(alert.unit.index)));
  const pool = readingNotes({ ...evidence, alerts }, disclosure?.seenNotice);
  if (plan.operation.kind === 'text' && lines.length && !shown.has(route + ':hidden')
    && ((part?.kind === 'page' && first === 1 && !disclosure?.coveredLines?.(route, 1, 1))
      || (docRoot && showDocument))) {
    const hidden = hiddenNotice(evidence);
    if (hidden) {
      group.hints.push(hidden);
      shown.add(route + ':hidden');
    }
  }
  const page = part?.kind === 'page' || part?.kind === 'slide';
  const notes = notesInWindow(pool, { first, last, part, selected, showDocument,
    showTableLegend: disclosure?.tableLegend,
    showFormulaLegend: disclosure?.formulaLegend !== false && !shown.has(FORMULA_LEGEND_NOTE_CODE),
    visibleImageRoutes: disclosure?.visibleImageRoutes,
    visibleImageUnits: page ? undefined : disclosure?.visibleImageUnits,
    imageLimit: page ? undefined : disclosure?.imageLimit,
    allowImageGuidance: page ? undefined : disclosure?.allowImageGuidance,
    units: visible });
  const includeDiagnostics = docRoot && showDocument && plan.operation.kind === 'text';
  const picked = selectNotes(notes, showDocument ? pool.diagnostics : 0, evidence.diagnosticsRoute, undefined, includeDiagnostics, explore);
  for (const note of picked.notes) {
    if (note.code === 'TABLE_COORDINATE_LEGEND' || note.code === FORMULA_LEGEND_NOTE_CODE || note.code === 'SEARCH_SCANNED_SHEETS'
      || note.code === 'SEARCH_UNREAD_SHEET_MATCH') shown.add(sharedKey(note));
  }
  group.omitted = { ...picked.omitted, related: 0 };
  if (explore.length) group.explore = explore;
  hints.set(group, { ...picked, explore, includeDiagnostics });
  if (references?.length) {
    const related = selectRelated(root, relatedInWindow(references, first, last, disclosure?.visibleImageRoutes, selected));
    if (related.related.length) group.related = related.related;
    group.omitted.related = related.omitted;
    const note = renderRelated(root, related.related, related.omitted);
    if (note) group.hints.push(note);
  }
  return group;
}

function outputLine(row: ViewLine, caps: AdapterCaps, plain: boolean): ViewLine {
  let text = row.text;
  if (plain && row.role !== 'hit' && text.length > caps.readMaxLineLength) {
    let end = caps.readMaxLineLength;
    if (/[\uD800-\uDBFF]/u.test(text[end - 1]!)) end--;
    text = text.slice(0, end) + '... (line truncated to ' + end + ' chars)';
  }
  return { ...row, ...escapeReadingLine({ number: row.number, text, ...(row.marker && { marker: row.marker }) }) };
}

export interface ViewWindowOptions extends WindowRequest {
  caps: AdapterCaps;
  summarizeRepetitions?: boolean;
  signal: AbortSignal;
  notice?: SourceChangeNotice;
  disclosure?: DocumentDisclosureFlags;
}

export async function planViewWindow(resources: ViewResources, plan: ViewPlan, options: ViewWindowOptions): Promise<ViewResult> {
  const { caps, signal } = options;
  const resume = continuation(plan, options, resources.replayPath, resources.identity);
  const limit = options.limit ?? caps.readLimit;
  const isDocument = Boolean(resources.source);
  const docTarget = effectiveDocumentReadBytes(caps);
  const target = options.limit === undefined && isDocument ? docTarget : caps.readMaxBytes;
  const tailSnapBudget = options.limit === undefined && isDocument && target < caps.readMaxBytes
    ? Math.floor(target * 0.4)
    : 0;
  const drafts: Draft[] = [];
  let bytes = 0, count = 0, slots = 0;
  let pending: Position | undefined;
  let stop: ViewResult['window']['stop'] = 'end';
  for await (const leaf of resources.open(resume.start)) {
    signal.throwIfAborted();
    const from = leaf.index === resume.start.leaf ? resume.start.line : 1;
    const lines: ViewLine[] = [];
    let tail: ViewLine[] | undefined;
    let tailBytes = 0;
    let tailPending: Position | undefined;
    for await (const projected of project(leaf, plan, from, limit, signal, options.disclosure?.allowImageGuidance)) {
      const row = outputLine(projected, caps, leaf.kind === 'file');
      const size = numberedLineBytes(row);
      if (tail) {
        if (count + tail.length >= limit || tailBytes + size > tailSnapBudget || bytes + tailBytes + size > caps.readMaxBytes) {
          pending = tailPending;
          stop = 'window';
          tail = undefined;
          break;
        }
        tailBytes += size;
        tail.push(row);
        continue;
      }
      if (count >= limit || (count && bytes + size > target)) {
        if (count < limit && tailSnapBudget > 0 && !(leaf.kind === 'document' && leaf.hasNext)
          && size <= tailSnapBudget && bytes + size <= caps.readMaxBytes) {
          tail = [row];
          tailBytes = size;
          tailPending = { leaf: leaf.index, line: row.number };
          continue;
        }
        pending = { leaf: leaf.index, line: row.number };
        stop = count >= limit ? 'limit' : target === caps.readMaxBytes ? 'cap' : 'window';
        break;
      }
      bytes += size;
      count++;
      lines.push(row);
    }
    if (tail?.length) {
      lines.push(...tail);
      bytes += tailBytes;
      count += tail.length;
    }
    if (leaf.kind === 'file') await leaf.finish();
    if (lines.length || !pending) {
      drafts.push(groupOf(leaf, lines));
      slots += Math.max(1, lines.length);
      if (leaf.kind === 'document' && lines.length) {
        const { route, part } = leaf.reading;
        const short = unitAddress(route, part);
        bytes += short ? Buffer.byteLength('(Source ' + short + ')\n') : Buffer.byteLength(route) + 24;
      }
    }
    if (pending) break;
    if (leaf.kind === 'document' && leaf.hasNext && (count >= limit || slots >= caps.readLimit || bytes >= target)) {
      pending = { leaf: leaf.index + 1, line: 1 };
      stop = count >= limit ? 'limit' : 'window';
      break;
    }
  }
  signal.throwIfAborted();
  if (!slots) throw new DocumentError('INVALID_ARGS', 'The resume position is outside this view.');
  const { operation } = plan;
  const { source, path } = resources;

  // Each empty resource also consumes a slot so that a run of empty pages can make progress.
  function assemble(take: number, withContext = true): ViewResult {
    const groups: ViewGroup[] = [];
    const shown = new Set<string>();
    const hints: ViewHints = new Map();
    let next = pending;
    for (const draft of drafts) {
      const size = Math.max(1, draft.lines.length);
      if (take) {
        const group = present(draft, draft.lines.slice(0, take), plan, shown, hints, options.disclosure);
        const first = group.lines[0];
        if (withContext && first && draft.context && draft.evidence) {
          const adjacent = options.disclosure?.coveredContext?.(draft.evidence.route, first.number, draft.context.lines);
          const context = takeContext(draft.context, first.number, adjacent);
          if (context) {
            const lines = context.lines.filter(row => !(
              row.number === 1
              && (group.part?.kind === 'slide' || group.part?.kind === 'page')
              && isUnitBannerMarker(row.marker, group.part.kind)
            ));
            if (lines.length || context.merges?.length) {
              group.context = { lines, ...(context.merges?.length ? { merges: context.merges } : {}) };
            }
          }
        }
        groups.push(group);
      }
      if (take < size) {
        next = { leaf: draft.index, line: draft.lines[take]?.number ?? 1 };
        break;
      }
      take -= size;
    }
    // Aggregate human-facing notices without losing the per-leaf evidence.
    const evidence = groups.flatMap((group, index) =>
      (hints.get(group)?.notes ?? []).map(note => ({ ...note, group: index })));
    const notes = renderViewHints(hints, { visibleImageUnits: options.disclosure?.visibleImageUnits,
      imageLimit: options.disclosure?.imageLimit,
      allowImageGuidance: options.disclosure?.allowImageGuidance }, options.disclosure?.seenNotice);
    if (shown.has('layout')) notes.unshift('(' + WORD_LAYOUT_FIELD[0]!.toUpperCase() + WORD_LAYOUT_FIELD.slice(1) + ')');
    const hiddenHint = (!plan.content || plan.content === 'visible')
      ? groups.find(group => group.facts?.hiddenSummary)?.facts?.hiddenSummary
      : undefined;
    const isSearch = operation.kind === 'literal' || operation.kind === 'regex';
    if (hiddenHint && isSearch && !evidence.some(n => n.code.startsWith('SEARCH_') || n.code.includes('HIDDEN')) && !groups.some(group => group.lines.some(line => line.role === 'hit'))) {
      notes.push(`(Note: Hidden content exists (${hiddenHint}) · content="hidden")`);
    }
    const isHistory = Boolean(source && groups.length === 1 && parseResourceUri(groups[0]!.file_path).route === VERSION_HISTORY_ROUTE);
    const simplePlainNext = !source && operation.kind === 'text'
      && plan.lines.length === 1 && plan.lines[0]!.end === Infinity;
    const nextArgs = next
      ? (simplePlainNext
        ? { file_path: resources.replayPath, lines: `${next.line}-`, ...(options.limit !== undefined ? { limit: options.limit } : {}) }
        : resume.next(next))
      : null;
    const isCompactDocRoot = Boolean(
      source && groups.length === 1 && drafts[0]?.evidence && isDocumentReading(drafts[0].evidence)
      && options.disclosure && !options.disclosure.header && !options.disclosure.notes,
    );
    return {
      kind: 'docio-view', path,
      ...(source && { root: sourceRootUri(source, isHistory), source }),
      ...(isCompactDocRoot && { documentDisclosure: 'compact' as const }),
      ...options.notice,
      mode: operation.kind, ...(resume.find && { find: resume.find }),
      notes: evidence, ...(notes.length && { hints: notes }),
      ...flattenGroups(groups), window: { stop: next === pending ? stop : 'cap', next: nextArgs },
    };
  }
  const attachViewCells = async (value: ViewResult): Promise<ViewResult> => {
    if (!plan.cells || !value.lines.length) return value;
    const byGroup = new Map<number, ViewResult['lines']>();
    for (const row of value.lines) {
      const list = byGroup.get(row.group) ?? [];
      list.push(row);
      byGroup.set(row.group, list);
    }
    const resolvedByGroup = new Map<number, ReadonlyMap<number, NonNullable<ViewLine['cells']>>>();
    for (const [groupIndex, rows] of byGroup) {
      const resolver = drafts[groupIndex]?.resolveCells;
      if (!resolver) continue;
      const cellsMap = await resolver(rows, signal);
      if (cellsMap.size) resolvedByGroup.set(groupIndex, cellsMap);
    }
    if (!resolvedByGroup.size) return value;
    return {
      ...value,
      lines: value.lines.map(row => {
        const cells = resolvedByGroup.get(row.group)?.get(row.number);
        return cells ? { ...row, cells } : row;
      }),
    };
  };
  const width = (value: ViewResult) => Buffer.byteLength(renderView(value));
  const all = assemble(slots);
  if (width(all) <= caps.readMaxBytes) return attachViewCells(all);
  let low = 0, high = slots;
  let best: ViewResult | undefined;
  while (high - low > 1) {
    const n = Math.floor((low + high) / 2);
    const value = assemble(n);
    if (width(value) > caps.readMaxBytes) high = n;
    else { low = n; best = value; }
  }
  if (best) return attachViewCells(best);
  const minimum = assemble(1, false);
  if (width(minimum) <= caps.readMaxBytes) return attachViewCells(minimum);
  const first = minimum.lines[0];
  if (first) {
    const excerpt = fitReadingExcerpt(first, caps.readMaxBytes - width(minimum) + numberedLineBytes(first));
    if (excerpt) {
      first.text = excerpt.text;
      delete first.marker;
      if (width(minimum) <= caps.readMaxBytes) return attachViewCells(minimum);
    }
  }
  throw new DocumentError('DOCUMENT_TOO_LARGE', 'The output byte limit cannot hold this reading and its continuation.');
}
