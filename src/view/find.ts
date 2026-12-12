import { RE2JS } from 're2js';
import { DocumentError } from '../errors.js';

export type SearchField = 'value' | 'formula' | 'comment' | 'link';
export type Find = string | { text: string; field?: SearchField }
  | { regex: string; field?: SearchField; normalize?: boolean };
export type Context = number | { before?: number; after?: number };

export function describeFind(find: Find) {
  const spec = typeof find === 'string' ? { text: find } : find;
  return 'regex' in spec
    ? { mode: 'regex', pattern: spec.regex, field: spec.field, normalize: spec.normalize ?? false }
    : { mode: 'literal', pattern: spec.text, field: spec.field, normalize: false };
}

export type Operation =
  | { kind: 'text' | 'outline' }
  | { kind: 'literal'; pattern: string }
  | { kind: 'regex'; pattern: string; compiled: RE2JS; normalize: boolean };

export interface Filter {
  operation: Operation;
  field?: SearchField;
  before: number;
  after: number;
}

function invalid(message: string): never {
  throw new DocumentError('INVALID_ARGS', message, { stage: 'inspect' });
}

function object(value: unknown, keys: string[], name: string): void {
  if (!value || typeof value !== 'object' || Array.isArray(value)
    || Object.keys(value).some(key => !keys.includes(key))) invalid('Invalid ' + name + ' object. Expected ' + keys.join(', '));
}

function matcher(find: Find): Pick<Filter, 'operation' | 'field'> {
  const spec = typeof find === 'string' ? { text: find } : find;
  object(spec, ['text', 'regex', 'field', 'normalize'], 'find');
  const { field } = spec;
  if (field !== undefined && !['value', 'formula', 'comment', 'link'].includes(field)) {
    invalid('find.field must be value, formula, comment or link');
  }
  if (('text' in spec) === ('regex' in spec)) invalid('find requires exactly one of text or regex');
  if ('text' in spec) {
    if ('normalize' in spec) invalid('find.normalize applies only to regex');
    const pattern = typeof spec.text === 'string' ? spec.text.trim() : '';
    if (!pattern || [...pattern].length > 200) invalid('find text must contain 1 to 200 characters after trimming');
    return { operation: { kind: 'literal', pattern }, field };
  }
  const { regex: pattern, normalize = false } = spec;
  if (typeof normalize !== 'boolean') invalid('find.normalize must be a boolean');
  if (typeof pattern !== 'string' || !pattern || [...pattern].length > 200) invalid('find.regex must contain 1 to 200 characters');
  try {
    return { operation: { kind: 'regex', pattern, compiled: RE2JS.compile(pattern, RE2JS.LONGEST_MATCH), normalize }, field };
  } catch (error) {
    return invalid('Invalid RE2 regex. ' + (error instanceof Error ? error.message : 'Check the expression.'));
  }
}

export function parseFilter(args: { find?: Find; context?: Context; view?: string }, max: number): Filter {
  const { find, context } = args;
  if (find === undefined) {
    if (context !== undefined) invalid('context requires find');
    return { operation: { kind: args.view === 'outline' ? 'outline' : 'text' }, before: 0, after: 0 };
  }
  if (args.view === 'outline') invalid('find and view="outline" are mutually exclusive');
  const filter = matcher(find);
  if (context === undefined) return { ...filter, before: 0, after: 0 };
  const spec = typeof context === 'number' ? { before: context, after: context } : context;
  object(spec, ['before', 'after'], 'context');
  if (spec.before === undefined && spec.after === undefined) invalid('context requires before or after');
  const { before = 0, after = 0 } = spec;
  for (const n of [before, after]) {
    if (!Number.isSafeInteger(n) || n < 0 || n > max) invalid('context counts must be integers from 0 to ' + max);
  }
  return { ...filter, before, after };
}

export function formatFilter({ operation, before, after, field }: Filter): { find?: Find; context?: Context } {
  const find = operation.kind === 'literal' ? field ? { text: operation.pattern, field } : operation.pattern
    : operation.kind === 'regex' ? { regex: operation.pattern, ...(field && { field }), ...(operation.normalize && { normalize: true }) }
    : undefined;
  const context = before === after ? before : { ...(before && { before }), ...(after && { after }) };
  return { ...(find && { find }), ...(context && { context }) };
}
