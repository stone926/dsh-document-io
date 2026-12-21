import { createHash } from 'node:crypto';
import { formatFilter, parseFilter, type Context, type Filter, type Find } from './find.js';
import type { AdapterCaps } from '../config.js';
import { DocumentError } from '../errors.js';
import { readingContinuationUri, type ContentMode } from '../resource-uri.js';
import { parseReferences, formatReference, type WorksheetReference } from './worksheet-reference.js';
import { formatIntervals, pageNumbers, parseIntervals, type Interval } from './intervals.js';

export interface TextQuery {
  file_path: string;
  view?: string;
  content?: ContentMode;
  pages?: string;
  range?: string | string[];
  lines?: string;
  find?: Find;
  context?: Context;
  limit?: number;
  recalculate?: boolean;
  resume?: string;
}

export type Selector =
  | { kind: 'resource' }
  | { kind: 'pages'; intervals: Interval[]; single?: number }
  | { kind: 'sheets'; selections: WorksheetReference[] };

export interface ViewPlan extends Filter {
  selector: Selector;
  lines: Interval[];
  recalculate?: boolean;
  content?: ContentMode;
  /** Project headings/structure entries; with a search operation, match only those entries. */
  outline?: boolean;
}

export interface WindowRequest {
  defaultReading?: boolean;
  limit?: number;
  resume?: string;
  /** Always use the multi-leaf sequence path, keeping one result shape for composed queries. */
  preferSequence?: boolean;
}

/** Opaque continuation returned to the model; the checkpoint lives in the plugin. */
export interface ResumeNext {
  resume: string;
}

export type AnyNext = TextQuery | ResourceNext | ResumeNext;

export interface ReadWindow<Next = AnyNext> {
  stop: 'end' | 'window' | 'limit' | 'cap';
  next: Next | null;
}

export interface ResourceNext extends Pick<TextQuery, 'file_path' | 'limit'> {
  lines: string;
  view?: 'outline';
  find?: string;
}

// A fixed leaf already binds the selection, content layer and calculation mode.
export function resourceWindow(
  resource: Parameters<typeof readingContinuationUri>[0], stop: ReadWindow['stop'], last: number,
  limit?: number, filter?: Pick<ResourceNext, 'view' | 'find'>,
): ReadWindow<ResourceNext> {
  return { stop, next: stop === 'end' ? null : {
    file_path: readingContinuationUri(resource), ...filter, lines: (last + 1) + '-',
    ...(limit !== undefined && { limit }),
  } };
}

function invalid(message: string): never {
  throw new DocumentError('INVALID_ARGS', message, { stage: 'inspect' });
}

function structuralSelection(args: TextQuery, caps: AdapterCaps): Selector {
  if (args.pages !== undefined) {
    if (args.range !== undefined) invalid('pages and range are mutually exclusive');
    const intervals = parseIntervals(args.pages, 'pages');
    const first = intervals[0]!;
    if (intervals.at(-1)!.end !== Infinity) pageNumbers(intervals, caps.maxDocumentPages);
    return { kind: 'pages', intervals, single: intervals.length === 1 && first.start === first.end ? first.start : undefined };
  }
  if (args.range === '*') {
    return { kind: 'sheets', selections: [{ allSheets: true }] };
  }
  return args.range === undefined ? { kind: 'resource' } : { kind: 'sheets', selections: parseReferences(args.range, caps) };
}

export function isMultiple(selector: Selector): boolean {
  return selector.kind === 'pages' ? selector.single === undefined : selector.kind === 'sheets' && (selector.selections.length > 1 || selector.selections[0]?.allSheets === true);
}

export function planView(args: TextQuery, caps: AdapterCaps): ViewPlan {
  const selector = structuralSelection(args, caps);
  if (args.limit !== undefined) {
    if (!Number.isSafeInteger(args.limit) || args.limit < 1) invalid('limit must be a positive integer');
    if (args.limit > caps.readLimit) invalid('limit must be less than or equal to ' + caps.readLimit);
  }
  if (args.resume !== undefined && (typeof args.resume !== 'string' || !/^[1-9]\d*\.[1-9]\d*\.[\w-]{16}$/u.test(args.resume))) {
    invalid('Use the complete resume value from the preceding result');
  }
  return {
    ...parseFilter(args, caps.readLimit), selector, recalculate: args.recalculate,
    ...(args.content && args.content !== 'visible' ? { content: args.content } : {}),
    lines: args.lines === undefined ? [{ start: 1, end: Infinity }] : parseIntervals(args.lines, 'lines'),
  };
}

export interface Position { leaf: number; line: number }

// A continuation carries a delivery position, never a narrowed search scope or a provider capability.
export function continuation(view: ViewPlan, request: WindowRequest, path: string, identity: string) {
  const { selector, operation, lines } = view;
  const query: TextQuery = { file_path: path };
  if (selector.kind === 'pages') query.pages = formatIntervals(selector.intervals);
  if (selector.kind === 'sheets') {
    const refs = selector.selections.map(formatReference);
    query.range = refs.length === 1 ? refs[0]! : refs;
  }
  if (view.recalculate) query.recalculate = true;
  if (view.content && view.content !== 'visible') query.content = view.content;
  if (lines.length !== 1 || lines[0]!.start !== 1 || lines[0]!.end !== Infinity) query.lines = formatIntervals(lines);
  if (operation.kind === 'outline') query.view = 'outline';
  Object.assign(query, formatFilter(view));
  const digest = (p: Position) => createHash('sha256').update(JSON.stringify([1, identity, query, p.leaf, p.line]))
    .digest('base64url').slice(0, 16);
  const start: Position = { leaf: 1, line: 1 };
  if (request.resume !== undefined) {
    const [leaf, line, key] = request.resume.split('.');
    start.leaf = Number(leaf);
    start.line = Number(line);
    if (!Number.isSafeInteger(start.leaf) || !Number.isSafeInteger(start.line) || key !== digest(start)) {
      invalid('The source, query or resume position changed. Repeat the query without resume.');
    }
  }
  return {
    start,
    find: query.find,
    next(position: Position): TextQuery {
      return { ...query, ...(request.limit && { limit: request.limit }),
        resume: position.leaf + '.' + position.line + '.' + digest(position) };
    },
  };
}
