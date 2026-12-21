import { RE2JS } from 're2js';
import type { CompiledBranch } from './compile.js';
import type { Find, Operation } from '../view/find.js';
import type { Selector, TextQuery, ViewPlan } from '../view/plan.js';
import { formatIntervals } from '../view/intervals.js';

/** Build the search operation for a validated `rg` stage. */
export function searchOperation(spec: NonNullable<CompiledBranch['search']>): Operation {
  if (spec.literal) {
    return { kind: 'literal', pattern: spec.pattern, ignoreCase: spec.ignoreCase, raw: spec.raw };
  }
  const flags = RE2JS.LONGEST_MATCH | (spec.ignoreCase ? RE2JS.CASE_INSENSITIVE : 0);
  return {
    kind: 'regex', pattern: spec.pattern, compiled: RE2JS.compile(spec.pattern, flags),
    ignoreCase: spec.ignoreCase, raw: spec.raw,
  };
}

/** Presentation-facing description of a validated search stage. */
export function findFromSpec(spec: NonNullable<CompiledBranch['search']>): Find {
  const context = spec.before || spec.after ? { before: spec.before, after: spec.after } : {};
  if (spec.literal) {
    const base = { text: spec.pattern, ...(spec.field ? { field: spec.field } : {}), ...context };
    return spec.ignoreCase && !spec.raw ? base
      : { ...base, ...(!spec.ignoreCase && { ignoreCase: false }), ...(spec.raw && { raw: true }) };
  }
  return {
    regex: spec.pattern, ...(spec.field ? { field: spec.field } : {}),
    normalize: !spec.raw, ...(spec.ignoreCase && { ignoreCase: true }), ...context,
  };
}

/** Compile one branch's stages into the shared ViewPlan consumed by the reading pipeline. */
export function buildQueryViewPlan(branch: CompiledBranch): ViewPlan {
  const operation: Operation = branch.search ? searchOperation(branch.search)
    : branch.outline ? { kind: 'outline' } : { kind: 'text' };
  const selector: Selector = branch.pages
    ? { kind: 'pages', intervals: branch.pages, single: branch.pages.length === 1 && branch.pages[0]!.start === branch.pages[0]!.end ? branch.pages[0]!.start : undefined }
    : branch.rangeReferences ? { kind: 'sheets', selections: branch.rangeReferences }
      : { kind: 'resource' };
  return {
    operation,
    selector,
    lines: (branch.lines ?? [{ start: 1, end: Infinity }]).map(interval => ({ ...interval })),
    ...(branch.search?.field !== undefined && { field: branch.search.field }),
    before: branch.search?.before ?? 0,
    after: branch.search?.after ?? 0,
    ...(branch.recalc && { recalculate: true }),
    ...(branch.content && { content: branch.content }),
    ...(branch.outline && branch.search && { outline: true }),
  };
}

/** Canonical worksheet-selection spelling for one branch (`'Q 1'!A1:F20`, `*`). */
export function legacyRange(branch: CompiledBranch): string | string[] | undefined {
  if (!branch.rangeReferences) return undefined;
  const refs = branch.rangeReferences.map(ref => {
    if (ref.allSheets) return '*';
    const address = ref.axis ? ref.axis.start + ':' + ref.axis.end : ref.range;
    return ref.sheet === undefined ? (address ?? '') : "'" + ref.sheet.replaceAll("'", "''") + "'" + (address ? '!' + address : '');
  });
  return refs.length === 1 ? refs[0] : refs;
}

/** Reconstruct the legacy text-query shape for internal single-source reads. */
export function legacyArgsForBranch(branch: CompiledBranch, path: string, subResume?: TextQuery): TextQuery {
  const args: TextQuery = { file_path: path };
  if (branch.pages) args.pages = formatIntervals(branch.pages);
  const range = legacyRange(branch);
  if (range !== undefined) args.range = range;
  if (branch.lines) args.lines = formatIntervals(branch.lines);
  if (branch.recalc) args.recalculate = true;
  if (branch.content) args.content = branch.content;
  if (branch.outline && !branch.search) args.view = 'outline';
  if (branch.search) {
    args.find = findFromSpec(branch.search);
    if (branch.search.before || branch.search.after) args.context = branch.search.before || branch.search.after;
  }
  if (subResume?.resume) args.resume = subResume.resume;
  return args;
}
