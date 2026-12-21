import { RE2JS } from 're2js';
import type { AdapterCaps } from '../config.js';
import { DocumentError } from '../errors.js';
import type { ExportFormat } from '../export/types.js';
import { supportsRecalculateFormat, TABLE_EXPORT_FORMATS } from '../export/capabilities.js';
import { isOfficeConversionFormat } from '../document-formats.js';
import { pageNumbers, type Interval } from '../view/intervals.js';
import { formatReference, parseReferences, type WorksheetReference } from '../view/worksheet-reference.js';
import { formatQuery } from './format.js';
import { parseQuery } from './parser.js';
import {
  QueryValidationError,
  isExclusionWord,
  type BranchArm,
  type QueryAst,
  type QueryOrigin,
  type QueryRootPipe,
  type QuerySearchSpec,
  type QuerySourceList,
  type QueryStep,
  type QueryTool,
  type QueryWord,
  type SourceRange,
} from './syntax-types.js';
import { exclusionListIssue } from './path-exclusions.js';

/** One ordered, fully bound-by-syntax branch after grouping has been distributed. */
export interface CompiledBranch {
  index: number;
  /** The origin path word this branch reads. */
  path: QueryWord;
  /** Identity of the source list (`paths` origin) this branch came from; deduplication is scoped to it. */
  sourceList: number;
  /** Primitive steps in original order (groups already distributed), used for description/formatting. */
  steps: readonly QueryStep[];
  range: SourceRange;
  recalc: boolean;
  /** Present when a content-layer step was written, including explicit `visible`. */
  content?: 'visible' | 'hidden' | 'all';
  outline: boolean;
  pages?: Interval[];
  rangeReferences?: WorksheetReference[];
  lines?: Interval[];
  search?: QuerySearchSpec;
}

export interface CompiledQuery {
  tool: QueryTool;
  ast: QueryAst;
  /** Canonical query spelling with canonical intervals and worksheet areas. */
  query: string;
  branches: CompiledBranch[];
  /** Distinct path words in first-occurrence order, for source expansion. */
  pathWords: QueryWord[];
  /** Positive path words and their per-list exclusions, in origin order. */
  sourceLists: readonly QuerySourceList[];
}

export interface CompileOptions {
  tool: QueryTool;
  caps: AdapterCaps;
  format?: ExportFormat;
}

export const MAX_QUERY_BRANCHES = 4096;
const EXTRACT_FORMATS = new Set(['text', 'markdown', 'html', 'json', 'csv', 'tsv']);
const OUTLINE_FORMATS = new Set(['text', 'markdown', 'html', 'json']);
const STAGE_ORDER = 'recalc, visible/hidden/all, outline, pages/range, lines, rg';

function stepPhase(step: QueryStep): number {
  switch (step.kind) {
    case 'recalc': return 0;
    case 'visible': case 'hidden': case 'all': return 1;
    case 'outline': return 2;
    case 'pages': case 'range': return 3;
    case 'lines': return 4;
    case 'search': return 5;
    case 'group': throw new TypeError('A branch group must be distributed before stage validation.');
  }
}

function stepName(step: QueryStep): string {
  switch (step.kind) {
    case 'pages': return 'pages';
    case 'lines': return 'lines';
    case 'range': return 'range';
    case 'search': return 'rg';
    default: return step.kind;
  }
}

function stepRange(step: Exclude<QueryStep, { kind: 'group' }>): SourceRange {
  return step.range;
}

interface RawBranch {
  path: QueryWord;
  sourceList: number;
  steps: QueryStep[];
  range: SourceRange;
}

function branchRange(path: QueryWord, steps: readonly QueryStep[]): SourceRange {
  return { start: path.range.start, end: steps.length ? steps.at(-1)!.range.end : path.range.end };
}

function applyStep(items: RawBranch[], step: QueryStep, budget: { count: number }): RawBranch[] {
  if (step.kind !== 'group') {
    return items.map(item => ({ ...item, steps: [...item.steps, step], range: branchRange(item.path, [...item.steps, step]) }));
  }
  // A grouping on the right of a selector applies to each selected leaf:
  // `a.pdf | pages 1-2 | (rg x; rg y)` yields page 1/x, page 1/y, page 2/x,
  // page 2/y. Split finite page/range selections into leaf inputs first.
  items = items.flatMap(splitSelectedInputs);
  const out: RawBranch[] = [];
  for (const item of items) {
    for (const arm of step.arms) {
      let armItems: RawBranch[] = [{ ...item, steps: [...item.steps] }];
      for (const nested of arm.steps) {
        armItems = applyStep(armItems, nested, budget);
      }
      out.push(...armItems);
      budget.count += armItems.length;
      if (budget.count > MAX_QUERY_BRANCHES) {
        throw new QueryValidationError('Query expands to too many branches; reduce the number of grouped alternatives', step.range);
      }
    }
  }
  return out;
}

/**
 * Expand a finite selector into one input item per page or explicit worksheet
 * area. Open-ended page ranges and `range *` remain a single input because
 * their leaf count is only known after binding a source.
 */
function splitSelectedInputs(item: RawBranch): RawBranch[] {
  const selectorIndex = item.steps.findIndex(step => step.kind === 'pages'
    || (step.kind === 'range' && step.areas.length > 1 && !step.areas.some(isStarArea)));
  if (selectorIndex < 0) return [item];
  const selector = item.steps[selectorIndex]!;
  const leaves: QueryStep[] = [];
  if (selector.kind === 'pages') {
    if (selector.intervals.some(interval => interval.end === Infinity)) return [item];
    for (const interval of selector.intervals) {
      for (let page = interval.start; page <= interval.end; page++) {
        leaves.push({ ...selector, intervals: [{ start: page, end: page }], spelling: String(page) });
      }
    }
  } else if (selector.kind === 'range') {
    for (const area of selector.areas) {
      leaves.push({ ...selector, areas: [area] });
    }
  } else {
    return [item];
  }
  return leaves.map(leaf => {
    const steps = [...item.steps];
    steps[selectorIndex] = leaf;
    return { ...item, steps, range: branchRange(item.path, steps) };
  });
}

function isStarArea(word: QueryWord): boolean {
  return word.fragments.length === 1 && !word.fragments[0]!.quoted && word.text === '*';
}

interface ExpansionBudget {
  count: number;
  sourceLists: number;
  lists: QuerySourceList[];
}

function expandRoot(root: QueryRootPipe, budget: ExpansionBudget): RawBranch[] {
  let items: RawBranch[];
  const origin: QueryOrigin = root.origin;
  if (origin.kind === 'paths') {
    const sourceList = budget.sourceLists++;
    const positive: QueryWord[] = [];
    const exclusions: QueryWord[] = [];
    for (const path of origin.paths) (isExclusionWord(path) ? exclusions : positive).push(path);
    budget.lists.push({ positive, exclusions });
    items = positive.map(path => ({ path, sourceList, steps: [], range: path.range }));
  } else {
    items = expandQuery(origin.query, budget);
  }
  for (const step of root.steps) {
    items = applyStep(items, step, budget);
  }
  return items;
}

function expandQuery(query: QueryAst, budget: ExpansionBudget = { count: 0, sourceLists: 0, lists: [] }): RawBranch[] {
  const out: RawBranch[] = [];
  for (const root of query.roots) {
    out.push(...expandRoot(root, budget));
    budget.count += 1;
    if (budget.count > MAX_QUERY_BRANCHES) {
      throw new QueryValidationError('Query expands to too many branches; reduce the number of grouped alternatives', root.range);
    }
  }
  return out;
}

/** Canonical spelling of a worksheet area word (`'Q 1'!A1:F20`, `Sales!2:8`, ...). */
export function areaSpelling(word: QueryWord): string {
  let out = '';
  for (const fragment of word.fragments) {
    if (fragment.quoted) out += "'" + fragment.text.replaceAll("'", "''") + "'";
    else out += fragment.raw;
  }
  return out;
}

/** Build a QueryWord for a canonical area spelling that may carry one quoted sheet prefix. */
function wordFromArea(spelling: string, range: SourceRange): QueryWord {
  if (spelling.startsWith("'")) {
    let decoded = '';
    let index = 1;
    for (;;) {
      const char = spelling[index];
      if (char === undefined) break;
      if (char === "'") {
        if (spelling[index + 1] === "'") { decoded += "'"; index += 2; continue; }
        index++;
        break;
      }
      decoded += char;
      index++;
    }
    const rest = spelling.slice(index);
    const fragments = [
      { text: decoded, quoted: true, raw: spelling.slice(0, index), range: { start: range.start, end: range.start } },
      ...(rest ? [{ text: rest, quoted: false, raw: rest, range: { start: range.start, end: range.start } }] : []),
    ];
    return { text: decoded + rest, raw: spelling, fragments, range };
  }
  return {
    text: spelling,
    raw: spelling,
    fragments: [{ text: spelling, quoted: false, raw: spelling, range }],
    range,
  };
}

function invalid(message: string, range: SourceRange): never {
  throw new QueryValidationError(message, range);
}

function validateSearch(step: Extract<QueryStep, { kind: 'search' }>, caps: AdapterCaps, outline: boolean, tool: QueryTool): void {
  const spec = step.spec;
  const length = [...spec.pattern].length;
  if (length < 1 || length > 200) {
    invalid('rg pattern must contain 1 to 200 Unicode code points', step.range);
  }
  if (spec.before > caps.readLimit || spec.after > caps.readLimit) {
    invalid('rg context must be at most ' + caps.readLimit + ' lines on either side', step.range);
  }
  if (outline && spec.field !== undefined) {
    invalid('outline and --field are mutually exclusive', step.range);
  }
  if (tool === 'read_image') invalid('read_image does not support rg', step.range);
  if (tool === 'export') invalid('export does not support rg', step.range);
  if (!spec.literal) {
    const flags = RE2JS.LONGEST_MATCH | (spec.ignoreCase ? RE2JS.CASE_INSENSITIVE : 0);
    try {
      RE2JS.compile(spec.pattern, flags);
    } catch (error) {
      invalid('Invalid RE2 regex. ' + (error instanceof Error ? error.message : 'Check the expression') + '. Put the whole regex in quotes', step.range);
    }
  }
}

function validateRange(step: Extract<QueryStep, { kind: 'range' }>, caps: AdapterCaps) {
  const words = step.areas;
  const stars = words.filter(word => word.fragments.length === 1 && !word.fragments[0]!.quoted && word.text === '*');
  if (stars.length) {
    if (words.length > 1) invalid('range * must be used alone', step.range);
    return [{ allSheets: true } as WorksheetReference];
  }
  try {
    const refs = parseReferences(words.map(areaSpelling), caps);
    step.areas = refs.map((ref, index) => wordFromArea(formatReference(ref), words[Math.min(index, words.length - 1)]!.range));
    return refs;
  } catch (error) {
    if (error instanceof DocumentError) invalid(error.message, step.range);
    throw error;
  }
}

function validateExportStage(step: Exclude<QueryStep, { kind: 'group' }>, format: ExportFormat | undefined): void {
  const kind = step.kind;
  if (!format) return;
  if ((kind === 'hidden' || kind === 'all') && !EXTRACT_FORMATS.has(format)) {
    invalid(`content="${kind}" applies only to text, markdown, html, json, csv, and tsv exports`, step.range);
  }
  if (kind === 'outline' && !OUTLINE_FORMATS.has(format)) {
    invalid('outline export applies only to text, markdown, html and json', step.range);
  }
  if (kind === 'recalc' && !supportsRecalculateFormat(format)) {
    invalid(`recalc cannot be combined with ${format} exports`, step.range);
  }
  if (kind === 'pages') {
    if (TABLE_EXPORT_FORMATS.has(format)) invalid('pages cannot be combined with csv or tsv exports', step.range);
    if (format === 'original' || format === 'xml') invalid(`${format} export cannot be combined with pages`, step.range);
    // PDF page copy is decided after binding: a PDF source may copy selected
    // pages, while other sources turn pdf into a whole-document conversion.
    if (isOfficeConversionFormat(format) && format !== 'pdf') {
      invalid(`${format} conversion exports the entire document and cannot be combined with pages`, step.range);
    }
  }
  if (kind === 'range') {
    if (format === 'original' || format === 'xml') invalid(`${format} export cannot be combined with range`, step.range);
    if (isOfficeConversionFormat(format)) invalid(`${format} conversion exports the entire document and cannot be combined with range`, step.range);
  }
}

function validateBranch(branch: RawBranch, index: number, caps: AdapterCaps, options: CompileOptions): CompiledBranch {
  let lastPhase = -1;
  let lastKind = '';
  const compiled: CompiledBranch = {
    index, path: branch.path, sourceList: branch.sourceList, steps: branch.steps, range: branch.range,
    recalc: false, outline: false,
  };
  for (const step of branch.steps) {
    if (step.kind === 'group') continue;
    const phase = stepPhase(step);
    const name = stepName(step);
    if (phase <= lastPhase) {
      const where = ` (branch ${index + 1})`;
      if (phase === lastPhase) {
        invalid(`'${name}' cannot be combined with the earlier '${lastKind}' stage; each stage may appear once${where}`, step.range);
      }
      invalid(`'${name}' must come before '${lastKind}'; stage order is ${STAGE_ORDER}${where}`, step.range);
    }
    lastPhase = phase;
    lastKind = name;
    if (step.kind === 'recalc') {
      compiled.recalc = true;
      if (options.tool !== 'read' && options.tool !== 'export') invalid('read_image does not support recalc', step.range);
      if (options.tool === 'export') validateExportStage(step, options.format);
    } else if (step.kind === 'visible' || step.kind === 'hidden' || step.kind === 'all') {
      compiled.content = step.kind;
      if (options.tool === 'read_image') invalid(`read_image does not support ${step.kind}`, step.range);
      if (options.tool === 'export') validateExportStage(step, options.format);
    } else if (step.kind === 'outline') {
      compiled.outline = true;
      if (options.tool === 'read_image') invalid('read_image does not support outline', step.range);
      if (options.tool === 'export') validateExportStage(step, options.format);
    } else if (step.kind === 'pages') {
      if (step.intervals.at(-1)!.end !== Infinity) pageNumbers(step.intervals, caps.maxDocumentPages);
      compiled.pages = step.intervals;
      if (options.tool === 'export') validateExportStage(step, options.format);
    } else if (step.kind === 'range') {
      const references = validateRange(step, caps);
      compiled.rangeReferences = references;
      if (options.tool === 'read_image') {
        // Supported; exact format support is decided after binding.
      }
      if (options.tool === 'export') validateExportStage(step, options.format);
    } else if (step.kind === 'lines') {
      if (options.tool !== 'read') invalid(`${options.tool} does not support lines`, step.range);
      compiled.lines = step.intervals;
    } else if (step.kind === 'search') {
      validateSearch(step, caps, compiled.outline, options.tool);
      compiled.search = step.spec;
    }
  }
  return compiled;
}

/** Collect positive path words in first-occurrence order for source expansion. */
function collectPathWords(lists: readonly QuerySourceList[]): QueryWord[] {
  const unique = new Map<number, QueryWord>();
  for (const list of lists) for (const word of list.positive) unique.set(word.range.start, word);
  return [...unique.values()];
}

/**
 * Parse, validate and flatten a query into ordered branches. No filesystem access
 * happens here: all syntax, stage, tool and static parameter errors are reported first.
 */
export function compileQuery(source: string, options: CompileOptions): CompiledQuery {
  if (typeof source !== 'string' || !source.trim()) {
    throw new QueryValidationError('query must be a non-empty string', { start: 0, end: typeof source === 'string' ? source.length : 0 });
  }
  const ast = parseQuery(source);
  // Validate stage order and canonicalize ranges first, using the AST's own steps.
  const budget: ExpansionBudget = { count: 0, sourceLists: 0, lists: [] };
  const raw = expandQuery(ast, budget);
  for (const list of budget.lists) {
    const issue = exclusionListIssue(list);
    if (issue) throw new QueryValidationError(issue.message, issue.range);
  }
  const compiled = raw.map((branch, index) => validateBranch(branch, index, options.caps, options));
  // Validate canonical query text and round-trip spelling once.
  const canonical = formatQuery(ast);
  return {
    tool: options.tool,
    ast,
    query: canonical,
    branches: compiled,
    pathWords: collectPathWords(budget.lists),
    sourceLists: budget.lists,
  };
}

/** Canonical description of one compiled branch (path + its own stages). */
export function formatBranch(branch: CompiledBranch): string {
  const ast: QueryAst = {
    kind: 'query',
    roots: [{
      kind: 'root',
      origin: { kind: 'paths', paths: [branch.path], range: branch.path.range },
      steps: [...branch.steps],
      range: branch.range,
    }],
    range: branch.range,
  };
  return formatQuery(ast);
}

export interface QueryBranchDescription {
  /** Short label, e.g. `outline`, `all | rg -Fi "risk"` (path omitted). */
  stages: string;
  path: string;
}

/** Short model-visible description of a group's presentation and search rules. */
export function describeBranch(branch: CompiledBranch): QueryBranchDescription {
  const whole = formatBranch(branch);
  const path = formatQuery({
    kind: 'query',
    roots: [{ kind: 'root', origin: { kind: 'paths', paths: [branch.path], range: branch.path.range }, steps: [], range: branch.path.range }],
    range: branch.path.range,
  });
  const stages = whole.startsWith(path) ? whole.slice(path.length).replace(/^\s*\|\s*/u, '') : whole;
  return { stages, path };
}

/** Strip query-specific trailing punctuation so validation messages compose with host diagnostics. */
export function normalizeQueryMessage(message: string): string {
  return message.replace(/[.\s]+$/u, '');
}
