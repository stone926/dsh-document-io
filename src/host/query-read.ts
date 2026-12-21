import { Buffer } from 'node:buffer';
import { extname } from 'node:path';
import type { ToolRunContext } from '@deepseek-ai/dsh-tools';
import type { AdapterCaps } from '../config.js';
import { isWorkbook } from '../document-formats.js';
import { HostDocumentError, toHostError } from './errors.js';
import { parseReadQueryArgs, toQueryHostError } from './query-args.js';
import {
  compileQuery, describeBranch, type CompiledBranch, type CompiledQuery,
} from '../query/compile.js';
import {
  expandPathExpressions, type ExpressionResult, type QueryFs,
} from '../query/sources.js';
import { flattenQueryTasks } from '../query/tasks.js';
import {
  queryCursors, QUERY_CURSOR_VERSION, type QueryCursorStore, type QueryCursorTask,
  type QuerySourceBinding,
} from '../query/cursor.js';
import type { QueryWord } from '../query/syntax-types.js';
import type { ReadRequest } from './request.js';
import { readText, type ReadTool } from './read-execute.js';
import { callingWorkspace, documentFormat, IMAGE_EXTENSIONS, looksLikeDocioPath, resolveReadSource } from './source.js';
import type { Find, Operation } from '../view/find.js';
import type { Selector, TextQuery, ViewPlan } from '../view/plan.js';
import { groupLines, type ViewGroup, type ViewResult } from '../view/result.js';
import type { ViewLine } from '../view/project.js';
import type { SourceDto } from '../resource-types.js';
import type { ReadingNote } from '../read-window-types.js';
import { isImageResourceRoute, parseResourceUri, VERSION_HISTORY_ROUTE } from '../resource-uri.js';
import { parseWorksheetRoute } from '../xlsx/workbook-routes.js';
import { renderView } from '../presentation/view.js';
import type { TextResult } from '../presentation/reading.js';
import type { ReadWindow } from '../view/plan.js';
import { buildQueryViewPlan, findFromSpec, legacyArgsForBranch } from '../query/plan.js';
import { parseIntervals } from '../view/intervals.js';

const MAX_QUERY_SOURCES = 1024;
const MAX_QUERY_TRAVERSAL = 20000;
const MIN_TASK_BYTES = 1024;
const NEXT_RESERVE_BYTES = 128;
const NEXT_PLACEHOLDER = '000000000000';

function sessionIdentity(exec: ToolRunContext): string {
  const value = exec.agent?.session?.header?.id;
  return typeof value === 'string' ? value : String(value ?? 'host-session');
}

function buildTaskRequest(
  branch: CompiledBranch, path: string, subResume: TextQuery | undefined, caps: AdapterCaps, allowImageGuidance = true,
): { request: ReadRequest; plan: ViewPlan; args: TextQuery } {
  const plan = buildQueryViewPlan(branch);
  // A long PDF opened with default reading is switched to a paged internal
  // plan by the first window. Its continuation is bound to that paged plan,
  // so resume must rebuild the same selector before validating the token.
  if (!branch.pages && subResume && typeof subResume.pages === 'string') {
    const intervals = parseIntervals(subResume.pages, 'pages');
    plan.selector = {
      kind: 'pages', intervals,
      single: intervals.length === 1 && intervals[0]!.start === intervals[0]!.end ? intervals[0]!.start : undefined,
    };
  }
  const args = legacyArgsForBranch(branch, path, subResume);
  const isResource = looksLikeDocioPath(path);
  const format = isResource ? undefined : documentFormat(path);
  if (!format && !isResource) {
    if (IMAGE_EXTENSIONS.has(extname(path).toLowerCase())) {
      const message = allowImageGuidance
        ? `"${path}" is an image; Try read_image with the same query`
        : `"${path}" is an image; read supports text and outline views only`;
      throw new HostDocumentError('INVALID_ARGS', message, { stage: 'inspect', reason: 'image-on-read' });
    }
    if (branch.pages) throw new HostDocumentError('INVALID_ARGS', 'pages applies only to documents', { stage: 'inspect' });
    if (branch.rangeReferences) throw new HostDocumentError('INVALID_ARGS', 'range applies only to XLS and XLSX workbooks', { stage: 'inspect' });
    if (branch.recalc) throw new HostDocumentError('INVALID_ARGS', 'recalculate applies only to XLS and XLSX workbooks', { stage: 'inspect' });
    if (branch.content && branch.content !== 'visible') {
      throw new HostDocumentError('INVALID_ARGS', 'content applies only to documents', { stage: 'inspect' });
    }
    if (branch.search?.field) {
      throw new HostDocumentError('INVALID_ARGS', 'find.field requires a workbook or a document with comment or link fields', { stage: 'inspect' });
    }
    return { request: { kind: 'ordinary-text', args, plan }, plan, args };
  }
  // The extension is only a hint: a .docx payload may in fact be an XLSX
  // workbook. Format-specific selector and recalculation rules are therefore
  // checked after the reader has bound the detected source format.
  let parsedResource;
  if (isResource) {
    try {
      parsedResource = parseResourceUri(path, { maxEmbeddedDepth: caps.maxEmbeddedDepth, preferImage: false });
    } catch (error) {
      throw new HostDocumentError('INVALID_ARGS', error instanceof Error ? error.message : 'Invalid document resource URI', { stage: 'inspect' });
    }
    // Inherit presentation properties from a bound address; an explicit
    // declaration may confirm them but never silently switch the scope.
    if (parsedResource.contentBasis && branch.content && branch.content !== parsedResource.contentBasis) {
      throw new HostDocumentError('INVALID_ARGS', `content="${branch.content}" conflicts with the ${parsedResource.contentBasis}/ resource URI`, { stage: 'inspect' });
    }
    if (isImageResourceRoute(parsedResource.route)) {
      const message = allowImageGuidance
        ? `"${path}" is an image resource; Try read_image with the same query`
        : `"${path}" is an image resource; read supports text and outline views only`;
      throw new HostDocumentError('INVALID_ARGS', message, { stage: 'inspect', reason: 'image-on-read' });
    }
    if (parsedResource.contentBasis) plan.content = parsedResource.contentBasis;
    if (parsedResource.sourceBasis === 'recalculated') plan.recalculate = true;
    if (parsedResource.route === VERSION_HISTORY_ROUTE) {
      if (branch.pages || branch.rangeReferences || branch.search || branch.outline || branch.content || branch.recalc) {
        throw new HostDocumentError('INVALID_ARGS', 'Version history accepts a plain text read; use lines or limit to select entries', { stage: 'inspect' });
      }
    }
    if (parsedResource.nodeLevel !== 'A' && (branch.pages || branch.rangeReferences)) {
      const sheet = parseWorksheetRoute(parsedResource.route);
      const sheetScope = !!branch.rangeReferences && !!sheet && !sheet.range && sheet.leaf === 'reading.txt';
      if (!sheetScope) {
        const selector = branch.pages ? 'pages' : 'range';
        throw new HostDocumentError('INVALID_ARGS', `${selector} cannot be combined with a ${parsedResource.nodeLevel === 'B' ? 'unit' : 'leaf'} URI; use the selector on the document root`, { stage: 'inspect' });
      }
    }
  }
  return {
    request: { kind: 'document-text', args, ...(format ? { format } : {}), isResource, ...(parsedResource ? { parsedResource } : {}), plan },
    plan,
    args,
  };
}

interface Chunk {
  groups: ViewGroup[];
  notes: (ReadingNote & { group: number })[];
  hints: string[];
  totalLines: number;
  mode: Operation['kind'];
  find?: Find;
  source?: SourceDto;
  documentDisclosure?: 'compact';
  sourceChanged?: true;
  versionHistoryHelp?: true;
  next: TextQuery | null;
  stop: ReadWindow['stop'];
}

function withContext(find: Find | undefined, branch: CompiledBranch): Find | undefined {
  if (!find || !branch.search) return find;
  if (typeof find === 'string') return { text: find, before: branch.search.before, after: branch.search.after };
  return { ...find, before: branch.search.before, after: branch.search.after };
}

function chunkFromResult(result: TextResult, branch: CompiledBranch): Chunk {
  if (result.kind === 'docio-view') {
    return {
      groups: groupLines(result), notes: result.notes, hints: result.hints ?? [],
      totalLines: result.totalLines,
      mode: result.mode, ...(result.find !== undefined && { find: withContext(result.find, branch) }),
      ...(result.source ? { source: result.source } : {}),
      ...(result.documentDisclosure && { documentDisclosure: 'compact' as const }),
      ...(result.sourceChanged && { sourceChanged: true as const }),
      ...(result.versionHistoryHelp && { versionHistoryHelp: true as const }),
      next: (result.window.next as TextQuery | null) ?? null,
      stop: result.window.stop,
    };
  }
  let lines: ViewLine[];
  let mode: Operation['kind'];
  let find: Find | undefined;
  if (result.kind === 'docio-text') {
    lines = result.lines.map(line => ({ ...line }));
    mode = 'text';
  } else if (result.kind === 'docio-search') {
    lines = result.lines.map(line => ({ ...line, role: 'hit' as const }));
    mode = 'literal';
    find = result.find;
  } else {
    lines = result.lines.map(line => ({ ...line, role: 'outline' as const }));
    mode = 'outline';
  }
  const group: Omit<ViewGroup, 'lines'> = {
    file_path: result.resourceUri, totalLines: result.totalLines, hints: [],
    ...(result.part ? { part: result.part } : {}), facts: result.facts,
    ...(result.explore?.length ? { explore: result.explore } : {}),
    omitted: result.omitted,
  };
  const related = 'related' in result ? result.related : undefined;
  if (related?.length) (group as ViewGroup).related = related;
  return {
    groups: [{ ...group, lines }], notes: result.notes.map(note => ({ ...note, group: 0 })),
    hints: [], totalLines: result.totalLines, mode,
    ...(find !== undefined && { find: withContext(find, branch) }), source: result.source,
    ...(result.documentDisclosure && { documentDisclosure: 'compact' as const }),
    ...(result.sourceChanged && { sourceChanged: true as const }),
    ...(result.versionHistoryHelp && { versionHistoryHelp: true as const }),
    next: (result.window.next as TextQuery | null) ?? null, stop: result.window.stop,
  };
}

interface Assembly {
  groups: ViewGroup[];
  lines: (ViewLine & { group: number })[];
  notes: (ReadingNote & { group: number })[];
  hints: string[];
  totalLines: number;
  sourceChanged?: true;
  versionHistoryHelp?: true;
  documentDisclosure?: 'compact';
  sources: SourceDto[];
}

function emptyAssembly(): Assembly {
  return { groups: [], lines: [], notes: [], hints: [], totalLines: 0, sources: [] };
}

function appendChunk(assembly: Assembly, chunk: Chunk, branch: CompiledBranch): void {
  const offset = assembly.groups.length;
  const description = describeBranch(branch).stages || 'text';
  chunk.groups.forEach((group, index) => {
    const { lines, ...meta } = group;
    assembly.groups.push({
      ...meta,
      mode: group.mode ?? chunk.mode,
      ...(group.find !== undefined ? { find: group.find } : chunk.find !== undefined ? { find: chunk.find } : {}),
      ...(branch.outline && branch.search && { outline: true }),
      ...(group.query !== undefined ? {} : { query: description }),
      ...(group.source !== undefined ? {} : chunk.source !== undefined ? { source: chunk.source } : {}),
      lines: [],
    });
    for (const line of lines) assembly.lines.push({ ...line, group: offset + index });
  });
  for (const note of chunk.notes) assembly.notes.push({ ...note, group: note.group + offset });
  for (const hint of chunk.hints) if (!assembly.hints.includes(hint)) assembly.hints.push(hint);
  assembly.totalLines += chunk.groups.reduce((sum, group) => sum + group.totalLines, 0);
  if (chunk.sourceChanged) assembly.sourceChanged = true;
  if (chunk.versionHistoryHelp) assembly.versionHistoryHelp = true;
  if (chunk.documentDisclosure) assembly.documentDisclosure = 'compact';
  if (chunk.source) assembly.sources.push(chunk.source);
}

function uniqueSources(sources: readonly SourceDto[]): SourceDto[] {
  const seen = new Set<string>();
  const out: SourceDto[] = [];
  for (const source of sources) {
    const key = source.mount + '\u0000' + (source.version ?? '') + '\u0000' + source.displayPath;
    if (seen.has(key)) continue;
    seen.add(key);
    out.push(source);
  }
  return out;
}

function pathSummary(assembly: Assembly): string {
  const names: string[] = [];
  for (const group of assembly.groups) {
    const name = group.source?.displayPath ?? group.file_path;
    if (name && !names.includes(name)) names.push(name);
  }
  if (names.length === 1) return names[0]!;
  if (names.length <= 4) return names.join('; ');
  return names.slice(0, 4).join('; ') + '; (+' + (names.length - 4) + ' more)';
}

function sameFind(a: Find | undefined, b: Find | undefined): boolean {
  return JSON.stringify(a ?? null) === JSON.stringify(b ?? null);
}

function finalizeValue(assembly: Assembly, query: string, window: ReadWindow): ViewResult {
  const sourced = assembly.groups.filter(group => !group.error);
  const allSourced = sourced.length > 0 && sourced.every(group => group.source !== undefined);
  const sources = allSourced ? uniqueSources(sourced.map(group => group.source!)) : [];
  const modes = new Set(assembly.groups.map(group => group.mode ?? 'text'));
  const mode: Operation['kind'] = modes.size === 1 ? [...modes][0]! : (assembly.groups[0]?.mode ?? 'text');
  const firstFind = assembly.groups.find(group => group.find !== undefined)?.find;
  const uniformFind = firstFind !== undefined && assembly.groups.every(group => sameFind(group.find, firstFind));
  const path = pathSummary(assembly);
  // A source-only top-level summary is valid only when the path summary is
  // exactly that source. A partially failed multi-source window keeps its
  // multi-source path and therefore must not claim a single source.
  const singleSource = sources.length === 1 && path === sources[0]!.displayPath;
  return {
    kind: 'docio-view',
    path,
    query,
    ...(singleSource ? { source: sources[0]! } : {}),
    ...(assembly.sourceChanged ? { sourceChanged: true as const } : {}),
    ...(assembly.versionHistoryHelp ? { versionHistoryHelp: true as const } : {}),
    ...(assembly.documentDisclosure ? { documentDisclosure: 'compact' as const } : {}),
    mode,
    ...(uniformFind ? { find: firstFind } : {}),
    ...(assembly.hints.length ? { hints: assembly.hints } : {}),
    notes: assembly.notes,
    totalLines: assembly.totalLines,
    groups: assembly.groups.map(({ lines: _lines, ...group }) => ({ ...group })),
    lines: assembly.lines.map(line => ({ ...line })),
    window,
  };
}

function estimateBytes(value: ViewResult): number {
  return Buffer.byteLength(renderView(value), 'utf8');
}

interface TaskPlanContext {
  tool: ReadTool;
  exec: ToolRunContext;
  compiled: CompiledQuery;
  tasks: QueryCursorTask[];
  bindings: QuerySourceBinding[];
  allowImageGuidance: boolean;
}

interface TaskOutcome {
  chunk?: Chunk;
  error?: unknown;
  next: TextQuery | null;
  stop: ReadWindow['stop'];
}

async function bindSource(tool: ReadTool, exec: ToolRunContext, path: string): Promise<QuerySourceBinding> {
  const resolved = await resolveReadSource(tool.ctx, exec, path, tool.caps, tool.service);
  const isDocio = looksLikeDocioPath(path);
  let versionPinned = false;
  if (isDocio) {
    try {
      versionPinned = parseResourceUri(path, { maxEmbeddedDepth: tool.caps.maxEmbeddedDepth, preferImage: false }).version !== undefined;
    } catch {
      versionPinned = false;
    }
  }
  return {
    path,
    isDocio,
    canonical: resolved.resource?.uri ?? path,
    key: isDocio ? (resolved.resource?.uri ?? path) : resolved.target.targetKey,
    ...(versionPinned ? { versionPinned: true } : {}),
    version: versionPinned || resolved.source.version === undefined ? undefined : String(resolved.source.version),
    displayPath: resolved.target.displayPath,
  };
}

function errorDetails(error: unknown): { code: string; message: string } {
  if (error instanceof Error) {
    const code = (error as Error & { code?: unknown }).code;
    return { code: typeof code === 'string' ? code : 'DOCUMENT_INTERNAL', message: error.message };
  }
  return { code: 'DOCUMENT_INTERNAL', message: String(error) };
}

async function runTaskAttempt(
  context: TaskPlanContext,
  task: QueryCursorTask,
  subResume: TextQuery | undefined,
  caps: AdapterCaps,
  limit: number | undefined,
  defaultReading: boolean,
): Promise<{ chunk: Chunk; next: TextQuery | null; stop: ReadWindow['stop'] }> {
  const { tool, exec, compiled, bindings } = context;
  const branch = compiled.branches[task.branch]!;
  const binding = bindings[task.source]!;
  const { request } = buildTaskRequest(branch, binding.path, subResume, tool.caps, context.allowImageGuidance);
  const taskTool: ReadTool = { ...tool, caps };
  let result: Awaited<ReturnType<typeof readText>>;
  try {
    result = await readText(taskTool, request, exec, context.allowImageGuidance, {
      caps,
      preferSequence: true,
      defaultReading,
      ...(limit !== undefined ? { limit } : {}),
      ...(subResume?.resume !== undefined ? { resume: subResume.resume } : {}),
    });
  } catch (error) {
    // A derived document revision can change without touching the host file
    // version (for example when the reader recipe changes). A stored legacy
    // position then no longer matches the rebuilt plan; report it as a source
    // change so the caller repeats the original query instead of resuming.
    const message = error instanceof Error ? error.message : '';
    if (binding.documentVersion !== undefined && subResume !== undefined
      && /source, query or resume position changed/iu.test(message)) {
      throw sourceChangedError(compiled.query);
    }
    throw error;
  }
  const observedVersion = result.source?.version;
  if (observedVersion !== undefined) {
    if (binding.documentVersion !== undefined && binding.documentVersion !== observedVersion) {
      throw sourceChangedError(compiled.query);
    }
    binding.documentVersion = observedVersion;
  }
  const chunk = chunkFromResult(result, branch);
  return { chunk, next: chunk.next, stop: chunk.stop };
}

function defaultReadingFor(branch: CompiledBranch, limit: number | undefined): boolean {
  return limit === undefined && !branch.pages && !branch.rangeReferences && !branch.lines;
}

function countChunkLines(chunk: Chunk): number {
  return chunk.groups.reduce((sum, group) => sum + group.lines.length, 0);
}

function cloneAssembly(assembly: Assembly): Assembly {
  return {
    groups: assembly.groups.map(group => ({ ...group })),
    lines: assembly.lines.map(line => ({ ...line })),
    notes: assembly.notes.map(note => ({ ...note })),
    hints: [...assembly.hints],
    totalLines: assembly.totalLines,
    ...(assembly.sourceChanged && { sourceChanged: true as const }),
    ...(assembly.versionHistoryHelp && { versionHistoryHelp: true as const }),
    ...(assembly.documentDisclosure && { documentDisclosure: 'compact' as const }),
    sources: [...assembly.sources],
  };
}

function assembledBytes(assembly: Assembly, compiled: CompiledQuery, next: TextQuery | { resume: string } | null, stop: ReadWindow['stop']): number {
  if (assembly.groups.length === 0) return 256;
  return estimateBytes(finalizeValue(assembly, compiled.query, next
    ? { stop: stop === 'end' ? 'window' : stop, next: { resume: NEXT_PLACEHOLDER } }
    : { stop: 'end', next: null }));
}

async function executeTaskWindow(
  context: TaskPlanContext,
  task: QueryCursorTask,
  taskIndex: number,
  startSubResume: TextQuery | undefined,
  limit: number | undefined,
  assembly: Assembly,
  allow: number,
): Promise<TaskOutcome> {
  const { tool, exec, compiled } = context;
  const branch = compiled.branches[task.branch]!;
  const remainingLines = limit === undefined ? undefined : limit - assembly.lines.length;
  if (remainingLines !== undefined && remainingLines <= 0) {
    return { next: startSubResume ?? null, stop: 'limit' };
  }
  const defaultReading = defaultReadingFor(branch, limit);
  const taskBudget = Math.max(MIN_TASK_BYTES, Math.min(allow, tool.caps.readMaxBytes));
  const firstCaps: AdapterCaps = {
    ...tool.caps,
    readMaxBytes: taskBudget,
    documentReadBytes: Math.min(tool.caps.documentReadBytes, taskBudget),
  };
  try {
    let outcome = await runTaskAttempt(context, task, startSubResume, firstCaps, remainingLines, defaultReading);
    let candidate = cloneAssembly(assembly);
    appendChunk(candidate, outcome.chunk, branch);
    const fits = (candidateAssembly: Assembly, next: TextQuery | null, stop: ReadWindow['stop']) => {
      const bytes = assembledBytes(candidateAssembly, compiled, next, stop);
      return next ? bytes + NEXT_RESERVE_BYTES <= tool.caps.readMaxBytes : bytes <= tool.caps.readMaxBytes;
    };
    if (fits(candidate, outcome.next, outcome.stop)) return outcome;
    // The branch fit on its own budget but not in the composed envelope. Retry
    // from the same start position with smaller windows and pick the largest fit.
    let low = 1;
    let high = Math.max(1, countChunkLines(outcome.chunk)) - 1;
    let best: TaskOutcome | undefined;
    while (low <= high) {
      const mid = Math.floor((low + high) / 2);
      const attempt = await runTaskAttempt(context, task, startSubResume, firstCaps, mid, false);
      const attemptAssembly = cloneAssembly(assembly);
      appendChunk(attemptAssembly, attempt.chunk, branch);
      if (fits(attemptAssembly, attempt.next, attempt.stop)) {
        best = attempt;
        low = mid + 1;
      } else {
        high = mid - 1;
      }
    }
    if (best) return best;
    // A single line may still fit if it consumed less than the placeholder estimate.
    return outcome;
  } catch (error) {
    return { error, next: startSubResume ?? null, stop: 'window' };
  }
}

function failureGroup(branch: CompiledBranch, path: string, error: unknown, source?: SourceDto): ViewGroup {
  return {
    file_path: path,
    totalLines: 0,
    hints: [],
    mode: branch.search ? (branch.search.literal ? 'literal' : 'regex') : branch.outline ? 'outline' : 'text',
    ...(branch.search && { find: findFromSpec(branch.search) }),
    ...(branch.outline && branch.search && { outline: true }),
    ...(source && { source }),
    query: describeBranch(branch).stages || 'text',
    error: errorDetails(error),
    lines: [],
  };
}

async function freezeSources(
  tool: ReadTool,
  exec: ToolRunContext,
  compiled: CompiledQuery,
  expanded: ExpressionResult[],
): Promise<{ tasks: QueryCursorTask[]; bindings: QuerySourceBinding[]; empty: QueryWord[] }> {
  const flat = flattenQueryTasks(compiled, expanded);
  const tasks: QueryCursorTask[] = flat.tasks.map((task, index) => ({ branch: task.branch.index, source: index }));
  const bindings: QuerySourceBinding[] = [];
  for (const { source } of flat.tasks) {
    const base: QuerySourceBinding = {
      path: source.path,
      isDocio: source.isDocio,
      canonical: source.canonical,
      key: source.key,
      ...(source.version !== undefined ? { version: source.version } : {}),
      displayPath: source.path,
    };
    try {
      bindings.push(await bindSource(tool, exec, source.path));
    } catch (error) {
      bindings.push({ ...base, key: '', bindError: errorDetails(error) });
    }
  }
  return { tasks, bindings, empty: flat.empty };
}

function sourceChangedError(query: string): HostDocumentError {
  const hinted = query.length > 300 ? query.slice(0, 297) + '...' : query;
  return new HostDocumentError(
    'DOCUMENT_SOURCE_CHANGED',
    `A source changed since this query started. Repeat the original query without resume: ${hinted}`,
    { stage: 'inspect', reason: 'source-changed', retryable: true },
  );
}

function resumeError(message: string): HostDocumentError {
  return new HostDocumentError('DOCUMENT_RESUME_EXPIRED', message + ' Repeat the original query without resume', {
    stage: 'inspect', reason: 'resume-expired',
  });
}

async function verifyBindings(
  tool: ReadTool, exec: ToolRunContext, bindings: QuerySourceBinding[], query: string,
): Promise<QuerySourceBinding[]> {
  const next: QuerySourceBinding[] = [];
  for (const binding of bindings) {
    if (binding.key === '') {
      try {
        next.push(await bindSource(tool, exec, binding.path));
      } catch (error) {
        next.push({ ...binding, bindError: errorDetails(error) });
      }
      continue;
    }
    try {
      const current = await bindSource(tool, exec, binding.path);
      const changed = current.key !== binding.key
        || (!binding.versionPinned && binding.version !== undefined && current.version !== binding.version)
        || (binding.isDocio && current.canonical !== binding.canonical);
      if (changed) throw sourceChangedError(query);
      if (binding.documentVersion !== undefined) current.documentVersion = binding.documentVersion;
      next.push(current);
    } catch (error) {
      if (error instanceof HostDocumentError) throw error;
      const code = (error as { code?: unknown } | undefined)?.code;
      if (code === 'FS_NOT_FOUND' || code === 'FS_NOT_OBSERVED') throw sourceChangedError(query);
      throw error;
    }
  }
  return next;
}

async function compileAndExpand(tool: ReadTool, exec: ToolRunContext, query: string) {
  let compiled: CompiledQuery;
  try {
    compiled = compileQuery(query, { tool: 'read', caps: tool.caps });
  } catch (error) {
    throw toQueryHostError(error, query, 'read');
  }
  let expanded: ExpressionResult[];
  try {
    expanded = await expandPathExpressions(tool.ctx.fs as unknown as QueryFs, compiled.pathWords, {
      cwd: callingWorkspace(exec), signal: exec.signal,
      maxSources: MAX_QUERY_SOURCES, maxTraversal: MAX_QUERY_TRAVERSAL,
      maxEmbeddedDepth: tool.caps.maxEmbeddedDepth,
      sourceLists: compiled.sourceLists,
    });
  } catch (error) {
    throw toQueryHostError(error, query, 'read');
  }
  return { compiled, expanded };
}

export interface QueryReadOptions {
  cursors?: QueryCursorStore;
}

export async function executeQueryRead(
  tool: ReadTool,
  input: unknown,
  exec: ToolRunContext,
  options: QueryReadOptions = {},
): Promise<TextResult> {
  const cursors = options.cursors ?? queryCursors;
  const allowImageGuidance = tool.canUseImageTool ? tool.canUseImageTool(exec) : true;
  let args: ReturnType<typeof parseReadQueryArgs>;
  try {
    args = parseReadQueryArgs(input, tool.caps);
  } catch (error) {
    throw toHostError(error, { args: input, tool: 'read', allowImageGuidance });
  }
  const workspace = callingWorkspace(exec);
  const sid = sessionIdentity(exec);
  try {
    let compiled: CompiledQuery;
    let tasks: QueryCursorTask[];
    let bindings: QuerySourceBinding[];
    let start: { taskIndex: number; subResume?: TextQuery; limit?: number };
    let emptyExpressions: string[] = [];
    let canonical: string;
    if (args.query !== undefined) {
      const { compiled: compiledQuery, expanded } = await compileAndExpand(tool, exec, args.query);
      compiled = compiledQuery;
      const frozen = await freezeSources(tool, exec, compiled, expanded);
      tasks = frozen.tasks;
      bindings = frozen.bindings;
      canonical = compiled.query;
      emptyExpressions = frozen.empty.map(word => word.raw);
      if (tasks.length === 0) {
        const misses = frozen.empty.map(word => "'" + word.raw + "'").join(', ');
        throw new HostDocumentError('DOCUMENT_NO_MATCHING_FILES',
          misses ? `No files matched the query expression ${misses}` : 'No files matched the query',
          { stage: 'inspect', reason: 'no-matching-files' });
      }
      start = { taskIndex: 0, ...(args.limit !== undefined ? { limit: args.limit } : {}) };
    } else {
      const entry = cursors.get(args.resume!);
      if (!entry || entry.workspace !== workspace || entry.sessionId !== sid) {
        throw resumeError('This resume value is unknown, expired, or belongs to another workspace or session');
      }
      if (entry.syntaxVersion !== QUERY_CURSOR_VERSION) {
        throw resumeError('This resume value was created by another query syntax version');
      }
      try {
        compiled = compileQuery(entry.query, { tool: 'read', caps: tool.caps });
      } catch {
        throw resumeError('The query stored by this resume value can no longer be compiled');
      }
      if (compiled.query !== entry.query) {
        throw resumeError('The query syntax changed since this resume value was created');
      }
      tasks = entry.tasks;
      bindings = await verifyBindings(tool, exec, entry.bindings, entry.query);
      canonical = entry.query;
      emptyExpressions = entry.emptyExpressions ?? [];
      start = {
        taskIndex: entry.taskIndex,
        ...(entry.subResume !== undefined ? { subResume: entry.subResume } : {}),
        ...(args.limit !== undefined ? { limit: args.limit } : entry.limit !== undefined ? { limit: entry.limit } : {}),
      };
    }
    const limit = args.limit ?? (args.resume !== undefined ? start.limit : undefined);
    const context: TaskPlanContext = { tool, exec, compiled, tasks, bindings, allowImageGuidance };
    const assembly = emptyAssembly();
    for (const word of emptyExpressions) {
      const hint = '(No files matched: ' + word.replace(/[\r\n]+/g, ' ') + ')';
      if (!assembly.hints.includes(hint)) assembly.hints.push(hint);
    }
    let taskIndex = start.taskIndex;
    let subResume = start.subResume;
    let stop: ReadWindow['stop'] = 'end';
    let nextState: { taskIndex: number; subResume?: TextQuery } | null = null;
    let failures = 0;
    let successes = 0;
    let firstFailure: unknown;

    while (taskIndex < tasks.length) {
      if (limit !== undefined && assembly.lines.length >= limit) {
        stop = 'limit';
        nextState = { taskIndex, ...(subResume ? { subResume } : {}) };
        break;
      }
      const usedBytes = assembledBytes(assembly, compiled, { resume: NEXT_PLACEHOLDER }, 'window');
      const allow = tool.caps.readMaxBytes - usedBytes - NEXT_RESERVE_BYTES;
      if (allow < 256 && assembly.groups.length > 0) {
        stop = 'window';
        nextState = { taskIndex, ...(subResume ? { subResume } : {}) };
        break;
      }
      const task = tasks[taskIndex]!;
      const branch = compiled.branches[task.branch]!;
      const binding = bindings[task.source]!;
      if (binding.bindError) {
        const error = new HostDocumentError(
          binding.bindError.code === 'FS_NOT_FOUND' ? 'DOCUMENT_SOURCE_NOT_FOUND' : binding.bindError.code,
          binding.bindError.message, { stage: 'inspect' });
        assembly.groups.push(failureGroup(branch, binding.path, error));
        failures++;
        firstFailure ??= error;
        taskIndex++;
        subResume = undefined;
        continue;
      }
      const outcome = await executeTaskWindow(context, task, taskIndex, subResume, limit, assembly, allow);
      if (outcome.chunk) {
        appendChunk(assembly, outcome.chunk, branch);
        successes += 1;
        const size = assembledBytes(assembly, compiled, outcome.next, outcome.stop);
        if (size > tool.caps.readMaxBytes) {
          if (assembly.groups.length <= outcome.chunk.groups.length) {
            throw new HostDocumentError('DOCUMENT_TOO_LARGE', 'The output byte limit cannot hold this reading and its continuation', { stage: 'inspect' });
          }
          // The composed window overflowed after all retries: stop before this branch.
          const count = outcome.chunk.groups.length;
          assembly.groups.length -= count;
          assembly.lines = assembly.lines.filter(line => line.group < assembly.groups.length);
          assembly.notes = assembly.notes.filter(note => note.group < assembly.groups.length);
          assembly.totalLines -= outcome.chunk.groups.reduce((sum, group) => sum + group.totalLines, 0);
          successes -= 1;
          stop = 'cap';
          nextState = { taskIndex, ...(subResume ? { subResume } : {}) };
          break;
        }
        if (outcome.next) {
          stop = limit !== undefined && assembly.lines.length >= limit ? 'limit' : outcome.stop;
          nextState = { taskIndex, subResume: outcome.next };
          break;
        }
        taskIndex++;
        subResume = undefined;
      } else {
        const error = toQueryHostError(outcome.error, canonical, 'read') as Error;
        failures++;
        firstFailure ??= error;
        assembly.groups.push(failureGroup(branch, binding.path, error));
        taskIndex++;
        subResume = undefined;
      }
    }
    if (successes === 0 && failures > 0) {
      throw toHostError(firstFailure, { args: input, tool: 'read', allowImageGuidance });
    }
    if (assembly.groups.length === 0 && tasks.length === 0) {
      throw new HostDocumentError('DOCUMENT_NO_MATCHING_FILES', 'No files matched the query', { stage: 'inspect' });
    }
    let window: ReadWindow;
    if (nextState && (nextState.taskIndex < tasks.length || nextState.subResume)) {
      const token = cursors.create({
        query: canonical, workspace, sessionId: sid, tasks, bindings,
        taskIndex: nextState.taskIndex,
        ...(nextState.subResume ? { subResume: nextState.subResume } : {}),
        ...(limit !== undefined ? { limit } : {}),
        ...(emptyExpressions.length ? { emptyExpressions } : {}),
      });
      window = { stop: stop === 'end' ? 'window' : stop, next: { resume: token } };
    } else {
      window = { stop: 'end', next: null };
    }
    return finalizeValue(assembly, canonical, window);
  } catch (error) {
    throw toHostError(toQueryHostError(error, args.query ?? '', 'read'), { args: input, tool: 'read', allowImageGuidance });
  }
}
