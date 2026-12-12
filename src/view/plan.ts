import { createHash } from 'node:crypto';
import { RE2JS } from 're2js';
import type { AdapterCaps } from '../config.js';
import { DocumentError } from '../errors.js';
import { normalizeSelection } from '../selection.js';
import type { Selection } from '../grid-types.js';
import { formatIntervals, pageNumbers, parseIntervals, type Interval } from './intervals.js';

export type SearchField = 'value' | 'formula' | 'comment' | 'link';

export interface TextParameters {
  lines?: string;
  pattern?: string;
  regex?: string;
  field?: SearchField | 'any';
  before?: number;
  after?: number;
  context?: number;
  resume?: string;
}

export interface TextQuery extends TextParameters {
  file_path: string;
  view?: string;
  limit?: number;
  offset?: number;
  pages?: string;
  sheet?: string | string[];
  range?: string;
  recalculate?: boolean;
}

export type Selector =
  | { kind: 'resource' }
  | { kind: 'pages'; intervals: Interval[]; single?: number }
  | { kind: 'sheets'; selections: Selection[] };

export type Operation =
  | { kind: 'text' | 'outline' }
  | { kind: 'literal'; pattern: string }
  | { kind: 'regex'; pattern: string; compiled: RE2JS };

export interface ViewPlan {
  selector: Selector;
  lines: Interval[];
  explicitLines: boolean;
  operation: Operation;
  field?: SearchField;
  before: number;
  after: number;
  recalculate?: boolean;
}

export interface WindowRequest {
  limit?: number;
  resume?: string;
}

function invalid(message: string): never {
  throw new DocumentError('INVALID_ARGS', message, { stage: 'inspect' });
}

function operation(args: TextQuery): Operation {
  if (args.regex !== undefined && args.pattern !== undefined) invalid('pattern and regex are mutually exclusive');
  if (args.view === 'outline') {
    if (args.pattern !== undefined || args.regex !== undefined) invalid('search and view="outline" are mutually exclusive');
    return { kind: 'outline' };
  }
  if (args.pattern !== undefined) {
    const pattern = typeof args.pattern === 'string' ? args.pattern.trim() : '';
    if (!pattern || [...pattern].length > 200) invalid('pattern must contain 1 to 200 characters after trimming');
    return { kind: 'literal', pattern };
  }
  if (args.regex === undefined) return { kind: 'text' };
  const pattern = args.regex;
  if (typeof pattern !== 'string' || !pattern || [...pattern].length > 200) invalid('regex must contain 1 to 200 characters');
  try {
    return { kind: 'regex', pattern, compiled: RE2JS.compile(pattern, RE2JS.LONGEST_MATCH) };
  } catch (error) {
    return invalid('Invalid RE2 regex. ' + (error instanceof Error ? error.message : 'Check the expression.'));
  }
}

function structuralSelection(args: TextQuery, caps: AdapterCaps): Selector {
  if (args.pages !== undefined) {
    if (args.sheet !== undefined || args.range !== undefined) invalid('pages and sheet/range are mutually exclusive');
    const intervals = parseIntervals(typeof args.pages === 'string' && args.pages.trim() === 'all' ? '1-' : args.pages, 'pages');
    const first = intervals[0]!;
    if (intervals.at(-1)!.end !== Infinity) pageNumbers(intervals, caps.maxDocumentPages);
    return { kind: 'pages', intervals, single: intervals.length === 1 && first.start === first.end ? first.start : undefined };
  }
  if (args.sheet === undefined && args.range === undefined) return { kind: 'resource' };
  const names = Array.isArray(args.sheet) ? [...new Set(args.sheet)] : [args.sheet];
  if (!names.length || names.length > caps.maxWorkbookSheets) invalid('sheet must select 1 to ' + caps.maxWorkbookSheets + ' worksheets');
  const selections = names.map(sheet => normalizeSelection('xlsx', { sheet, range: args.range },
    { maxRangeCells: Math.floor(caps.maxRangeCells / names.length) })!);
  return { kind: 'sheets', selections };
}

export function isMultiple(selector: Selector): boolean {
  return selector.kind === 'pages' ? selector.single === undefined : selector.kind === 'sheets' && selector.selections.length > 1;
}

export function planView(args: TextQuery, caps: AdapterCaps): ViewPlan {
  const selector = structuralSelection(args, caps);
  const op = operation(args);
  const search = op.kind === 'literal' || op.kind === 'regex';
  if (args.offset !== undefined) {
    if (!Number.isSafeInteger(args.offset) || args.offset < 1) invalid('offset must be a positive integer');
    if (args.lines !== undefined) invalid('Use lines or offset, not both');
    if (isMultiple(selector)) invalid('Use lines to select lines within each page or worksheet');
  }
  if (args.limit !== undefined) {
    if (!Number.isSafeInteger(args.limit) || args.limit < 1) invalid('limit must be a positive integer');
    if (args.limit > caps.readLimit) invalid('limit must be less than or equal to ' + caps.readLimit);
  }
  if (args.resume !== undefined && (typeof args.resume !== 'string' || !/^[1-9]\d*\.[1-9]\d*\.[\w-]{16}$/u.test(args.resume))) {
    invalid('Use the complete resume value from the preceding result');
  }
  if (args.field !== undefined && (!search || !['value', 'formula', 'comment', 'link', 'any'].includes(args.field))) {
    invalid('field requires a search and must be value, formula, comment, link or any');
  }
  for (const name of ['context', 'before', 'after'] as const) {
    const n = args[name];
    if (n === undefined) continue;
    if (!search) invalid(name + ' requires pattern or regex');
    if (!Number.isSafeInteger(n) || n < 0 || n > caps.maxContextLines) invalid(name + ' must be an integer from 0 to ' + caps.maxContextLines);
  }
  return {
    operation: op, selector, explicitLines: args.lines !== undefined, lines: args.lines === undefined ? [{ start: args.offset ?? 1, end: Infinity }] : parseIntervals(args.lines, 'lines'),
    field: args.field === 'any' ? undefined : args.field, before: args.before ?? args.context ?? 0,
    after: args.after ?? args.context ?? 0, recalculate: args.recalculate,
  };
}

export interface Position { leaf: number; line: number }

// A continuation carries a delivery position, never a narrowed search scope or a provider capability.
export function continuation(view: ViewPlan, request: WindowRequest, path: string, identity: string) {
  const { selector, operation, before, after, field, lines } = view;
  const query: TextQuery = { file_path: path };
  if (selector.kind === 'pages') query.pages = formatIntervals(selector.intervals);
  if (selector.kind === 'sheets') {
    const names = selector.selections.map(item => item.sheet!);
    query.sheet = names.length === 1 ? names[0]! : names;
    if (selector.selections[0]!.range) query.range = selector.selections[0]!.range;
  }
  if (view.recalculate) query.recalculate = true;
  if (lines.length !== 1 || lines[0]!.start !== 1 || lines[0]!.end !== Infinity) query.lines = formatIntervals(lines);
  if (operation.kind === 'outline') query.view = 'outline';
  if (operation.kind === 'literal') query.pattern = operation.pattern;
  if (operation.kind === 'regex') query.regex = operation.pattern;
  if (field) query.field = field;
  if (before === after && before) query.context = before;
  else {
    if (before) query.before = before;
    if (after) query.after = after;
  }
  const digest = (p: Position) => createHash('sha256').update(JSON.stringify([1, identity, query, p.leaf, p.line]))
    .digest('base64url').slice(0, 16);
  const start: Position = { leaf: 1, line: 1 };
  if (request.resume !== undefined) {
    const [leaf, line, key] = request.resume.split('.');
    start.leaf = Number(leaf);
    start.line = Number(line);
    if (!Number.isSafeInteger(start.leaf) || !Number.isSafeInteger(start.line) || key !== digest(start)) {
      invalid('The file version, query or resume position changed. Repeat the query without resume.');
    }
  }
  return {
    start,
    next(position: Position): TextQuery {
      return { ...query, ...(request.limit && { limit: request.limit }),
        resume: position.leaf + '.' + position.line + '.' + digest(position) };
    },
  };
}
