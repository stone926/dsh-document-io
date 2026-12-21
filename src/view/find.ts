import { RE2JS } from 're2js';
import { DocumentError } from '../errors.js';

export const SEARCH_FIELDS = ['value', 'formula', 'comment', 'link'] as const;
export type SearchField = typeof SEARCH_FIELDS[number];
export type Find = string
  | { text: string; field?: SearchField; ignoreCase?: boolean; raw?: boolean; before?: number; after?: number }
  | { regex: string; field?: SearchField; normalize?: boolean; ignoreCase?: boolean; raw?: boolean; before?: number; after?: number };
export type Context = number;

export interface DescribedFind {
  mode: 'literal' | 'regex';
  pattern: string;
  field?: SearchField;
  /** True when layout restoration, NFKC and variants are enabled (regex only). */
  normalize: boolean;
  ignoreCase: boolean;
  raw: boolean;
}

export function describeFind(find: Find): DescribedFind {
  const spec = typeof find === 'string' ? { text: find } : find;
  if ('regex' in spec) {
    const raw = spec.raw ?? !(spec.normalize ?? false);
    return { mode: 'regex', pattern: spec.regex, field: spec.field, normalize: !raw,
      ignoreCase: spec.ignoreCase ?? false, raw };
  }
  return { mode: 'literal', pattern: spec.text, field: spec.field, normalize: false,
    ignoreCase: spec.ignoreCase ?? true, raw: spec.raw ?? false };
}

export type Operation =
  | { kind: 'text' | 'outline' }
  | { kind: 'literal'; pattern: string; ignoreCase: boolean; raw: boolean }
  | { kind: 'regex'; pattern: string; compiled: RE2JS; ignoreCase: boolean; raw: boolean };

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
  object(spec, ['text', 'regex', 'field', 'normalize', 'ignoreCase', 'raw'], 'find');
  const { field } = spec;
  if (field !== undefined && !SEARCH_FIELDS.includes(field)) {
    invalid('find.field must be value, formula, comment or link');
  }
  if (('text' in spec) === ('regex' in spec)) invalid('find requires exactly one of text or regex');
  if ('text' in spec) {
    if ('normalize' in spec) invalid('find.normalize applies only to regex');
    const { ignoreCase = true, raw = false } = spec;
    if (typeof ignoreCase !== 'boolean') invalid('find.ignoreCase must be a boolean');
    if (typeof raw !== 'boolean') invalid('find.raw must be a boolean');
    const pattern = typeof spec.text === 'string' ? spec.text.trim() : '';
    if (!pattern || [...pattern].length > 200) invalid('find text must contain 1 to 200 characters after trimming');
    return { operation: { kind: 'literal', pattern, ignoreCase, raw }, field };
  }
  const { regex: pattern, normalize, ignoreCase = false, raw: explicitRaw } = spec;
  if (normalize !== undefined && typeof normalize !== 'boolean') invalid('find.normalize must be a boolean');
  if (typeof ignoreCase !== 'boolean') invalid('find.ignoreCase must be a boolean');
  if (explicitRaw !== undefined && typeof explicitRaw !== 'boolean') invalid('find.raw must be a boolean');
  // Legacy regex values without normalize are exact; raw overrides the legacy default.
  const raw = explicitRaw ?? !(normalize ?? false);
  if (typeof pattern !== 'string' || !pattern || [...pattern].length > 200) invalid('find.regex must contain 1 to 200 characters');
  try {
    const compiled = RE2JS.compile(pattern, RE2JS.LONGEST_MATCH | (ignoreCase ? RE2JS.CASE_INSENSITIVE : 0));
    return { operation: { kind: 'regex', pattern, compiled, ignoreCase, raw }, field };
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
  if (typeof context !== 'number' || !Number.isSafeInteger(context) || context < 0 || context > max) {
    invalid('context must be an integer from 0 to ' + max);
  }
  return { ...filter, before: context, after: context };
}

export function formatFilter({ operation, before, field }: Filter): { find?: Find; context?: Context } {
  let find: Find | undefined;
  if (operation.kind === 'literal') {
    find = field || !operation.ignoreCase || operation.raw
      ? { text: operation.pattern, ...(field && { field }),
        ...(!operation.ignoreCase && { ignoreCase: false }), ...(operation.raw && { raw: true }) }
      : operation.pattern;
  } else if (operation.kind === 'regex') {
    find = { regex: operation.pattern, ...(field && { field }),
      ...(!operation.raw && { normalize: true }), ...(operation.ignoreCase && { ignoreCase: true }) };
  }
  return { ...(find && { find }), ...(before ? { context: before } : {}) };
}
