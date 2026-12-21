import { randomUUID } from 'node:crypto';
import { rm } from 'node:fs/promises';
import { basename, dirname, extname, isAbsolute, join, relative, resolve, sep } from 'node:path';
import type { Context } from '@deepseek-ai/cordis';
import type { FsVersion } from '@deepseek-ai/dsh-fs';
import { validateJsonSchemaValue, type ToolRunContext } from '@deepseek-ai/dsh-tools';
import { DEFAULT_CONFIG, type AdapterCaps } from '../config.js';
import type { RecoveryMode } from '../recovery-policy.js';
import type { WorkspaceServices } from '../workspace-services.js';
import { exportSchema } from '../contracts.js';
import { ALL_EXPORT_FORMATS, exportCategoryFor, safeExportStem, supportsAssets, validFileExtensions } from '../export/capabilities.js';
import { computeAssetLinkPrefix } from '../export/assets.js';
import { validateExportOptions } from '../export/plan.js';
import { checkedExportBytes } from '../export-options.js';
import type {
  BatchExportManifest, BatchExportManifestTask, BatchExportResult, BatchExportTaskResult,
  ExportFormat, ExportOutputPlan, ExportResult, FileExportResult, DirectoryExportResult, PreparedExport,
} from '../export/types.js';
import { prepareOutlineExport, outlineSelectionText } from '../export/outline.js';
import { parsePageSelection } from '../view/pages.js';
import { availablePageIntervals, formatIntervals } from '../view/intervals.js';
import { parseResourceUri, type ParsedResourceUri } from '../resource-uri.js';
import { formatReference, fixedSelection, type WorksheetReference } from '../view/worksheet-reference.js';
import { HostDocumentError, noteResidualExport, toHostError } from './errors.js';
import { exportSandboxPolicy, publishExport } from './export-publisher.js';
import { assertWithin, bindExportPaths, fsError, type ExportPaths } from './export-paths.js';
import { imageHintLimit } from './image-tool.js';
import { documentPageCountFor } from './page-range.js';
import { toQueryHostError } from './query-args.js';
import { isRecord } from './values.js';
import { compileQuery, type CompiledBranch, type CompiledQuery } from '../query/compile.js';
import { expandPathExpressions, type ExpressionResult, type QueryFs } from '../query/sources.js';
import { flattenQueryTasks, type QueryTask } from '../query/tasks.js';
import { legacyRange } from '../query/plan.js';
import type { QueryAst, QueryStep } from '../query/syntax-types.js';
import { isWorkbook } from '../document-formats.js';
import type { Selection } from '../grid-types.js';
import { RESOURCE_NAMESPACE } from '../resource-registry.js';
import { escapeLine } from '../presentation/escape.js';
import {
  assertResourceVersion,
  assertSourceVersion,
  callingWorkspace,
  deadline,
  DOCUMENT_EXTENSIONS,
  documentFormat,
  isDocioPath,
  resolveReadSource,
  type Deadline,
} from './source.js';
import type { SessionDisclosureTracker } from './session-disclosure.js';
import type { ReadingNote } from '../read-window-types.js';
import type { BundleCoverage } from '../resource-types.js';

const MAX_QUERY_SOURCES = 1024;
const MAX_QUERY_TRAVERSAL = 20000;

const DECLARED_ARGS = new Set(['query', 'format', 'output', 'dpi', 'assets', 'evidence']);
const LEGACY_ARGS = new Set([
  'file_path', 'pages', 'range', 'content', 'recalculate', 'recalc', 'view', 'find', 'lines', 'context',
  'limit', 'resume', 'output_dir', 'output_path', 'output_file', 'include_assets', 'include_evidence',
  'page', 'sheet', 'overwrite',
]);

export interface QueryExportArgs {
  query: string;
  format: ExportFormat;
  output?: string;
  dpi?: number;
  assets?: boolean | string;
  evidence?: boolean | string;
}

export interface QueryExportRuntime {
  ctx: Context;
  service: WorkspaceServices;
  caps: AdapterCaps;
  protectedTargets: Set<string>;
  disclosure?: SessionDisclosureTracker;
  allowImageGuidance: boolean;
}

/** Parse and validate the declared export arguments before any filesystem access. */
export function parseQueryExportArgs(input: unknown): QueryExportArgs {
  if (!isRecord(input) || Array.isArray(input)) {
    throw new HostDocumentError('INVALID_ARGS', 'arguments must be an object');
  }
  for (const key of Object.keys(input)) {
    if (DECLARED_ARGS.has(key)) continue;
    if (LEGACY_ARGS.has(key)) {
      throw new HostDocumentError('INVALID_ARGS',
        `"${key}" is not a declared export argument; put paths and stages in query, e.g. {"query":"report.pdf | pages 1-3","format":"pdf"}`);
    }
    throw new HostDocumentError('INVALID_ARGS',
      `"${key}" is not a declared argument; export accepts query, format, output, dpi, assets and evidence`);
  }
  const { query, format, output, dpi, assets, evidence } = input;
  if (typeof query !== 'string' || query.trim().length === 0) {
    throw new HostDocumentError('INVALID_ARGS',
      'query must be a non-empty string; e.g. {"query":"report.pdf | pages 1-3","format":"pdf"}');
  }
  if (output !== undefined && (typeof output !== 'string' || !output.trim() || output.includes('\0'))) {
    throw new HostDocumentError('INVALID_ARGS', 'output must be a non-empty file or directory path');
  }
  for (const [name, value] of [['assets', assets], ['evidence', evidence]] as const) {
    if (value === undefined) continue;
    if (typeof value !== 'boolean' && (typeof value !== 'string' || !value.trim() || value.includes('\0'))) {
      throw new HostDocumentError('INVALID_ARGS', `${name} must be a boolean or a non-empty directory path string`);
    }
  }
  // Reuses the shared format and DPI checks (and their diagnostics).
  const checked = validateExportOptions({
    format,
    ...(output !== undefined ? { output } : {}),
    ...(dpi !== undefined ? { dpi } : {}),
  });
  return {
    query,
    format: checked.format,
    ...(output !== undefined ? { output } : {}),
    ...(dpi !== undefined ? { dpi: dpi as number } : {}),
    ...(assets !== undefined ? { assets: assets as boolean | string } : {}),
    ...(evidence !== undefined ? { evidence: evidence as boolean | string } : {}),
  };
}

function stepHasGroup(step: QueryStep): boolean {
  if (step.kind !== 'group') return false;
  return step.arms.some(arm => arm.steps.some(stepHasGroup));
}

/** True when the query spells out any grouping, which always produces a batch delivery. */
function queryHasGrouping(ast: QueryAst): boolean {
  return ast.roots.some(root => root.origin.kind === 'group' || root.steps.some(stepHasGroup));
}

function isSingleTask(compiled: CompiledQuery, expanded: readonly ExpressionResult[], tasks: readonly QueryTask[]): boolean {
  if (tasks.length !== 1 || compiled.branches.length !== 1 || compiled.pathWords.length !== 1) return false;
  if (queryHasGrouping(compiled.ast)) return false;
  const expression = expanded[0];
  if (!expression || expression.kind === 'pattern' || expression.sources.length !== 1) return false;
  const range = compiled.branches[0]!.rangeReferences;
  if (range && (range.length !== 1 || range[0]!.allSheets)) return false;
  return true;
}

interface CallContext {
  runtime: QueryExportRuntime;
  operation: Deadline;
  exec: ToolRunContext;
  workspace: string;
  cwd: string;
  recoveryMode: RecoveryMode;
  args: QueryExportArgs;
  compiled: CompiledQuery;
}

interface ResolvedTaskSource {
  resolved: Awaited<ReturnType<typeof resolveReadSource>>;
  sourceFormat: string;
  parsedUri?: ParsedResourceUri;
}

async function resolveTaskSource(context: CallContext, task: QueryTask): Promise<ResolvedTaskSource> {
  const { ctx, service, caps } = context.runtime;
  const path = task.source.path;
  const resolved = await resolveReadSource(ctx, context.operation.exec, path, caps, service);
  const sourceFormat = resolved.resource?.format ?? documentFormat(path);
  if (!sourceFormat || !DOCUMENT_EXTENSIONS.has(`.${sourceFormat}`)) {
    throw new HostDocumentError('INVALID_ARGS',
      'export supports PDF, DOCX/DOC, PPTX/PPT, XLSX/XLS, EPUB/AZW3/MOBI documents');
  }
  const parsedUri = isDocioPath(path)
    ? parseResourceUri(path, { maxEmbeddedDepth: caps.maxEmbeddedDepth, preferImage: context.args.format === 'png' })
    : undefined;
  return { resolved, sourceFormat, ...(parsedUri ? { parsedUri } : {}) };
}

function rangeTextForBranch(branch: CompiledBranch): string | undefined {
  const range = legacyRange(branch);
  return Array.isArray(range) ? range[0] : range;
}

/**
 * Clip finite page intervals to each source's available pages before export
 * planning. Open-ended selections already resolve against the source count.
 */
async function truncateTaskPageRanges(context: CallContext, tasks: readonly QueryTask[]): Promise<QueryTask[]> {
  const { workspace, recoveryMode, operation } = context;
  const { service } = context.runtime;
  const pageCounts = new Map<string, number | undefined>();
  const result: QueryTask[] = [];
  for (const task of tasks) {
    const pages = task.branch.pages;
    if (!pages || pages.length === 0 || pages.some(({ end }) => end === Infinity)
      || pages.every(({ start, end }) => start === 1 && end === 1)) {
      result.push(task);
      continue;
    }
    const info = await resolveTaskSource(context, task);
    // A pages selector on a unit/leaf URI is rejected later with the root-URI
    // correction; let that binding error win over a count-based page error.
    if (info.parsedUri && info.parsedUri.nodeLevel !== 'A') {
      result.push(task);
      continue;
    }
    let count = pageCounts.get(task.source.key);
    if (!pageCounts.has(task.source.key)) {
      const resourceUri = info.parsedUri?.canonicalUri;
      count = await documentPageCountFor(service, {
        source: info.resolved.source,
        format: info.sourceFormat,
        workspace,
        recoveryMode,
        signal: operation.signal,
        ...(resourceUri !== undefined ? { resourceUri } : {}),
      }, operation.signal);
      pageCounts.set(task.source.key, count);
    }
    if (count === undefined) {
      result.push(task);
      continue;
    }
    result.push({ ...task, branch: { ...task.branch, pages: availablePageIntervals(pages, 'inspect', count) } });
  }
  return result;
}

function assetLinkPrefixes(outputPlan: ExportOutputPlan, cwd: string): { assetLinkPrefix: string; evidenceLinkPrefix: string } {
  return {
    assetLinkPrefix: outputPlan.kind === 'file' && outputPlan.assets.enabled && outputPlan.assets.externalDir
      ? computeAssetLinkPrefix(resolve(cwd, outputPlan.rawOutput!), resolve(cwd, outputPlan.assets.externalDir))
      : 'assets',
    evidenceLinkPrefix: outputPlan.kind === 'file' && outputPlan.evidence.enabled && outputPlan.evidence.externalDir
      ? computeAssetLinkPrefix(resolve(cwd, outputPlan.rawOutput!), resolve(cwd, outputPlan.evidence.externalDir))
      : 'evidence',
  };
}

function visibleImageUnitsFor(context: CallContext, prepared: PreparedExport, route: string | undefined) {
  const { exec } = context;
  return prepared.alerts.length && exec.parent === undefined && exec.agent
    ? context.runtime.disclosure?.planDisclosure(exec.agent, prepared.source.mount, prepared.source.version, route ?? 'reading.txt', {
      isDocumentReading: false, targetDpi: context.runtime.caps.renderDpi,
    }).visibleImageUnits
    : undefined;
}

async function executeSingleTask(context: CallContext, task: QueryTask): Promise<ExportResult> {
  const { runtime, operation, exec, workspace, cwd, args } = context;
  const { ctx, service, caps, protectedTargets } = runtime;
  const branch = task.branch;
  const { resolved, sourceFormat, parsedUri } = await resolveTaskSource(context, task);
  const { source, target, resource } = resolved;
  const route = parsedUri?.route;
  const rangeText = rangeTextForBranch(branch);
  const outline = branch.outline && !branch.search;
  const outlineFormat = outline ? (args.format as 'text' | 'markdown' | 'html' | 'json') : undefined;
  if (outline && args.assets === true) {
    throw new HostDocumentError('INVALID_ARGS', 'assets cannot be enabled for outline exports; outline exports contain structure text only');
  }
  const requestedAssets = outline ? false : args.assets;
  const { format, outputPlan, content } = validateExportOptions({
    format: args.format,
    output: args.output,
    pages: branch.pages ? formatIntervals(branch.pages) : undefined,
    range: rangeText,
    dpi: args.dpi,
    recalculate: branch.recalc ? true : undefined,
    content: branch.content,
    contentBasis: parsedUri?.contentBasis,
    assets: requestedAssets,
    evidence: args.evidence,
    sourceFormat: resource ? sourceFormat : undefined,
    hintFormat: sourceFormat,
    route,
    embeddedFilename: source.embedding?.filename,
    isResourceUri: Boolean(resource),
    nodeLevel: parsedUri?.nodeLevel,
    rootUri: parsedUri?.rootUri,
  });
  const pages = branch.pages ? parsePageSelection(formatIntervals(branch.pages), caps.maxDocumentPages) : undefined;
  const references = branch.rangeReferences;
  const reference = references?.[0];
  const selection = reference ? fixedSelection(reference) : undefined;
  const worksheetReferences = reference && !selection ? [reference] : undefined;
  if (typeof service.exportResource !== 'function') {
    throw new HostDocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'The document exporter is not available');
  }
  const { assetLinkPrefix, evidenceLinkPrefix } = assetLinkPrefixes(outputPlan, cwd);
  const resourceUri = parsedUri?.canonicalUri ?? resource?.uri ?? (isDocioPath(task.source.path) ? task.source.path : undefined);

  operation.stage('export');
  let prepared: PreparedExport;
  if (outlineFormat && branch.outline) {
    prepared = await prepareOutlineExport({
      service,
      navigation: {
        source,
        recoveryMode: context.recoveryMode,
        format: sourceFormat,
        workspace,
        signal: operation.signal,
        ...(resourceUri !== undefined ? { resourceUri } : {}),
        ...(selection !== undefined ? { selection } : {}),
        ...(content !== undefined ? { content } : {}),
        ...(branch.recalc ? { recalculate: true } : {}),
      },
      format: outlineFormat,
      ...(branch.pages ? { pages: branch.pages } : {}),
      selectionText: outlineSelectionText(branch.pages, rangeText),
      ...(branch.recalc ? { recalculated: true } : {}),
      includeEvidence: outputPlan.evidence.enabled,
      sourceName: source.path,
      sourceFormat,
    });
  } else {
    prepared = await service.exportResource({
      source,
      recoveryMode: context.recoveryMode,
      format: sourceFormat,
      workspace,
      signal: operation.signal,
      exportFormat: format,
      selection,
      worksheetReferences,
      pages,
      dpi: args.dpi,
      recalculate: branch.recalc ? true : undefined,
      content,
      ...(supportsAssets(format) ? { include_assets: outputPlan.assets.enabled } : {}),
      includeEvidence: outputPlan.evidence.enabled,
      assetLinkPrefix,
      evidenceLinkPrefix,
      resourceUri,
    });
  }
  if (prepared.source.displayPath !== source.path) {
    throw new HostDocumentError('DOCUMENT_WORKER_PROTOCOL', 'Export source did not match the authorized path');
  }
  assertResourceVersion(task.source.path, prepared.source);
  await assertSourceVersion(source, operation.signal);
  ctx.emit('fs/observed', target, { kind: 'present', version: source.version as FsVersion }, operation.exec);
  protectedTargets.add(target.targetKey);
  const visibleImageUnits = visibleImageUnitsFor(context, prepared, route);
  return await publishExport(ctx, operation.exec, {
    source,
    workspace,
    prepared,
    outputPlan,
    imageGuidance: { visibleImageUnits, imageLimit: imageHintLimit(ctx, caps), allowImageGuidance: runtime.allowImageGuidance },
    assertFresh: () => assertSourceVersion(source, operation.signal),
  });
}

const BATCH_FILE_EXTENSIONS: ReadonlySet<string> = new Set(
  ALL_EXPORT_FORMATS.flatMap(format => [...validFileExtensions(format)]).map(extension => extension.toLowerCase()),
);

interface BatchSelectionTask {
  task: QueryTask;
  info: ResolvedTaskSource;
  selection?: Selection;
  rangeText?: string;
}

interface PreparedEntry extends BatchSelectionTask {
  entryName: string;
  entryDirAbs: string;
  outputPlan: ExportOutputPlan;
  prepared: PreparedExport;
  route?: string;
  assetLinkPrefix: string;
  evidenceLinkPrefix: string;
  format: ExportFormat;
}

/** Authorized source name used to derive stable entry directory names. */
function sourceNameForTask(path: string): string {
  if (isDocioPath(path)) {
    try {
      return parseResourceUri(path).mount || path;
    } catch {
      return path;
    }
  }
  return path;
}

function rangeLabel(selection: Selection): string {
  return formatReference({ sheet: selection.sheet!, ...(selection.range ? { range: selection.range } : {}) });
}

function readingArgsFor(context: CallContext, info: ResolvedTaskSource, branch: CompiledBranch) {
  return {
    source: info.resolved.source,
    format: info.sourceFormat,
    workspace: context.workspace,
    recoveryMode: context.recoveryMode,
    signal: context.operation.signal,
    ...(info.parsedUri ? { resourceUri: info.parsedUri.canonicalUri } : {}),
    ...(branch.content ? { content: branch.content } : {}),
    ...(branch.recalc ? { recalculate: true } : {}),
  };
}

async function resolveRangeSelections(
  context: CallContext,
  info: ResolvedTaskSource,
  branch: CompiledBranch,
  references: readonly WorksheetReference[],
): Promise<{ selection: Selection; rangeText: string }[]> {
  const { service } = context.runtime;
  if (references.some(reference => reference.allSheets)) {
    if (references.length !== 1) throw new HostDocumentError('INVALID_ARGS', 'range * must be used alone');
    if (!isWorkbook(info.sourceFormat)) {
      throw new HostDocumentError('INVALID_ARGS', 'range applies only to XLS and XLSX workbooks');
    }
    if (info.parsedUri && info.parsedUri.nodeLevel !== 'A') {
      throw new HostDocumentError('INVALID_ARGS', 'range * must start from the workbook root; use one area on a worksheet URI');
    }
    const selections = await service.withReading(readingArgsFor(context, info, branch),
      access => access.worksheets([{ allSheets: true }]));
    if (!selections.length) {
      throw new HostDocumentError('INVALID_ARGS', 'range * did not find any readable worksheet in this workbook');
    }
    return selections.map(selection => ({ selection, rangeText: rangeLabel(selection) }));
  }
  const resolved: { selection: Selection; rangeText: string }[] = [];
  for (const reference of references) {
    const direct = fixedSelection(reference);
    if (direct) {
      resolved.push({ selection: direct, rangeText: formatReference(reference) });
      continue;
    }
    const selections = await service.withReading(readingArgsFor(context, info, branch),
      access => access.worksheets([reference]));
    if (selections.length !== 1 || !selections[0]?.sheet) {
      throw new HostDocumentError('INVALID_ARGS', `range ${formatReference(reference)} did not resolve to exactly one worksheet area`);
    }
    resolved.push({ selection: selections[0]!, rangeText: formatReference(reference) });
  }
  return resolved;
}

/** Batch output always names a new directory; file-looking output is rejected. */
function batchOutputRoot(context: CallContext, firstSourcePath: string): string {
  const { args, cwd, workspace } = context;
  if (args.output !== undefined) {
    const raw = args.output;
    if (!raw.endsWith('/') && !raw.endsWith('\\')) {
      const extension = extname(raw).toLowerCase();
      if (extension && BATCH_FILE_EXTENSIONS.has(extension)) {
        throw new HostDocumentError('INVALID_ARGS',
          `Batch export must write to a directory; output "${raw}" looks like a file path. Use a directory path or omit output`);
      }
    }
    return resolve(cwd, raw);
  }
  const stem = safeExportStem(sourceNameForTask(firstSourcePath));
  return join(resolve(workspace), '.agents', 'docio', 'export', `${stem}-${randomUUID()}`);
}

/**
 * Verify destination authorization and conflicts before preparation or any
 * publication. The caller creates the batch directory exclusively afterwards.
 */
async function preflightBatchRoot(context: CallContext, batchDirAbs: string, sourceIdentities: readonly string[]) {
  const { runtime, workspace, cwd, operation, exec } = context;
  const { ctx } = runtime;
  const policy = exportSandboxPolicy(ctx, exec);
  const confinedRoot = policy?.mode === 'workspace-write' ? resolve(policy.workspaceRoot) : undefined;
  const paths = await bindExportPaths(ctx, cwd, confinedRoot ?? workspace, operation.signal);
  if (confinedRoot) {
    assertWithin(confinedRoot, batchDirAbs, 'Export path is outside the current workspace-write root.');
  }
  await paths.check(batchDirAbs);
  const target = await paths.target(batchDirAbs);
  if (await ctx.fs.stat(target, operation.signal)) {
    throw fsError('FS_NOT_OBSERVED', `Export directory already exists: ${escapeLine(target.displayPath)}`);
  }
  const privateFolders = ['cache', RESOURCE_NAMESPACE];
  const privateRoots = await Promise.all(privateFolders.map(folder =>
    ctx.fs.resolve(join(workspace, '.agents', 'docio', folder), { cwd, signal: operation.signal })));
  if (privateRoots.some(root => ctx.fs.contains(root, target))) {
    throw fsError('FS_SANDBOX_DENIED', 'Export cannot write inside private document resources.');
  }
  for (const identity of sourceIdentities) {
    if (identity && target.targetKey === identity) throw fsError('FS_SANDBOX_DENIED', 'Export cannot replace its source.');
  }
  return { paths, policy, target };
}

function relativeWithinDir(rootDir: string, targetPath: string): string | undefined {
  const rel = relative(rootDir, targetPath).replaceAll('\\', '/');
  return rel && rel !== '..' && !rel.startsWith('../') && !isAbsolute(rel) ? rel : undefined;
}

function entryFileLists(result: FileExportResult | DirectoryExportResult): { mainFiles: string[]; files: string[] } {
  if (result.delivery === 'file') {
    const name = basename(result.file.path);
    return { mainFiles: [name], files: [name] };
  }
  const files: string[] = [];
  for (const file of result.directory.files) files.push(file.relativePath.replaceAll('\\', '/'));
  for (const file of result.assets?.files ?? []) files.push('assets/' + file.relativePath.replaceAll('\\', '/'));
  for (const file of result.evidence?.files ?? []) files.push('evidence/' + file.relativePath.replaceAll('\\', '/'));
  const mainFile = result.directory.mainFilePath
    ? relativeWithinDir(result.directory.path, result.directory.mainFilePath)
    : undefined;
  const mainFiles = mainFile ? [mainFile] : result.directory.files.map(file => file.relativePath.replaceAll('\\', '/'));
  return { mainFiles, files: [...new Set(files)] };
}

type BatchSuccessfulResult = FileExportResult | DirectoryExportResult;

async function cleanupBatchOutput(
  ctx: Context,
  signal: AbortSignal | undefined,
  paths: ExportPaths,
  batchDirAbs: string,
  manifestAbs: string,
  published: readonly BatchSuccessfulResult[],
  error: unknown,
): Promise<void> {
  let complete = true;
  const removeFile = async (absPath: string): Promise<void> => {
    try {
      const target = await paths.target(absPath);
      const info = await ctx.fs.stat(target, signal);
      if (!info) return;
      await ctx.fs.deleteFile(target, { version: info.version }, signal);
    } catch {
      complete = false;
    }
  };
  for (const result of [...published].reverse()) {
    if (result.delivery === 'directory') {
      for (const file of result.directory.files) await removeFile(join(result.directory.path, file.relativePath));
      for (const file of result.assets?.files ?? []) await removeFile(join(result.assets!.directory, file.relativePath));
      for (const file of result.evidence?.files ?? []) await removeFile(join(result.evidence!.directory, file.relativePath));
    } else {
      await removeFile(result.file.path);
    }
  }
  await removeFile(manifestAbs);
  if (paths.isLocal) {
    try {
      await rm(batchDirAbs, { recursive: true, force: true });
      complete = true;
    } catch {
      complete = false;
    }
  } else if (published.length > 0) {
    // Remote text providers expose file deletion but no directory removal.
    complete = false;
  }
  if (!complete) noteResidualExport(error, batchDirAbs);
}

function aggregateCoverage(entries: readonly PreparedEntry[]): { coverage: BundleCoverage; status: 'complete' | 'partial-assets' } {
  const states = entries.map(entry => entry.prepared.coverage.assets);
  const assets: BundleCoverage['assets'] = states.includes('partial') ? 'partial'
    : states.includes('complete') ? 'complete'
      : states.every(state => state === 'not-applicable') ? 'not-applicable' : 'not-requested';
  const semanticQuality = entries.some(entry => entry.prepared.coverage.semanticQuality === 'known-loss')
    ? 'known-loss' as const : 'not-verified' as const;
  const status = states.includes('partial') ? 'partial-assets' as const : 'complete' as const;
  return {
    coverage: { selectedProcessingComplete: true, projectionComplete: true, assets, semanticQuality },
    status,
  };
}

async function executeBatch(context: CallContext, tasks: readonly QueryTask[]): Promise<ExportResult> {
  const { runtime, operation, exec, workspace, cwd, args, compiled, recoveryMode } = context;
  const { ctx, service, caps, protectedTargets } = runtime;
  if (args.assets !== undefined && typeof args.assets !== 'boolean') {
    throw new HostDocumentError('INVALID_ARGS',
      'For batch exports, assets must be a boolean; assets stay inside each entry directory');
  }
  if (args.evidence !== undefined && typeof args.evidence !== 'boolean') {
    throw new HostDocumentError('INVALID_ARGS',
      'For batch exports, evidence must be a boolean; evidence stays inside each entry directory');
  }
  const hasOutline = tasks.some(task => task.branch.outline && !task.branch.search);
  if (hasOutline && args.assets === true) {
    throw new HostDocumentError('INVALID_ARGS',
      'assets cannot be enabled for a batch containing outline exports; outline exports contain structure text only');
  }
  if (typeof service.exportResource !== 'function') {
    throw new HostDocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'The document exporter is not available');
  }

  // 1. Resolve every source and split multi-area range tasks, in frozen query order.
  const plans: BatchSelectionTask[] = [];
  for (const task of tasks) {
    const info = await resolveTaskSource(context, task);
    const references = task.branch.rangeReferences;
    if (!references || references.length === 0) {
      plans.push({ task, info });
      continue;
    }
    const areas = await resolveRangeSelections(context, info, task.branch, references);
    for (const area of areas) plans.push({ task, info, ...area });
  }
  if (!plans.length) {
    throw new HostDocumentError('DOCUMENT_NO_MATCHING_FILES', 'No export tasks were selected', { stage: 'inspect' });
  }

  // 2. Verify destination authorization and conflicts before preparing anything.
  const batchDirAbs = batchOutputRoot(context, plans[0]!.task.source.path);
  const destination = await preflightBatchRoot(context, batchDirAbs,
    plans.map(plan => String(plan.info.resolved.source.identity ?? plan.info.resolved.target.targetKey)));

  // 3. Prepare and verify every artifact without publishing.
  const entries: PreparedEntry[] = [];
  for (const [ordinal, plan] of plans.entries()) {
    const branch = plan.task.branch;
    const { resolved, sourceFormat, parsedUri } = plan.info;
    const entryName = `${String(ordinal + 1).padStart(4, '0')}-${safeExportStem(sourceNameForTask(plan.task.source.path))}`;
    const entryDirAbs = join(batchDirAbs, entryName);
    const outline = branch.outline && !branch.search;
    const outlineFormat = outline ? (args.format as 'text' | 'markdown' | 'html' | 'json') : undefined;
    const rangeText = plan.rangeText ?? rangeTextForBranch(branch);
    const { format, outputPlan, content } = validateExportOptions({
      format: args.format,
      output: entryDirAbs + sep,
      pages: branch.pages ? formatIntervals(branch.pages) : undefined,
      range: plan.rangeText,
      dpi: args.dpi,
      recalculate: branch.recalc ? true : undefined,
      content: branch.content,
      contentBasis: parsedUri?.contentBasis,
      assets: outline ? false : args.assets,
      evidence: args.evidence,
      sourceFormat: resolved.resource ? sourceFormat : undefined,
      hintFormat: sourceFormat,
      route: parsedUri?.route,
      embeddedFilename: resolved.source.embedding?.filename,
      isResourceUri: Boolean(resolved.resource),
      nodeLevel: parsedUri?.nodeLevel,
      rootUri: parsedUri?.rootUri,
    });
    const pages = branch.pages ? parsePageSelection(formatIntervals(branch.pages), caps.maxDocumentPages) : undefined;
    const { assetLinkPrefix, evidenceLinkPrefix } = assetLinkPrefixes(outputPlan, cwd);
    const resourceUri = parsedUri?.canonicalUri ?? resolved.resource?.uri ?? (isDocioPath(plan.task.source.path) ? plan.task.source.path : undefined);
    operation.stage('export');
    let prepared: PreparedExport;
    if (outline && outlineFormat) {
      prepared = await prepareOutlineExport({
        service,
        navigation: {
          source: resolved.source,
          recoveryMode,
          format: sourceFormat,
          workspace,
          signal: operation.signal,
          ...(resourceUri !== undefined ? { resourceUri } : {}),
          ...(plan.selection !== undefined ? { selection: plan.selection } : {}),
          ...(content !== undefined ? { content } : {}),
          ...(branch.recalc ? { recalculate: true } : {}),
        },
        format: outlineFormat,
        ...(branch.pages ? { pages: branch.pages } : {}),
        selectionText: outlineSelectionText(branch.pages, rangeText),
        ...(branch.recalc ? { recalculated: true } : {}),
        includeEvidence: outputPlan.evidence.enabled,
        sourceName: resolved.source.path,
        sourceFormat,
      });
    } else {
      prepared = await service.exportResource({
        source: resolved.source,
        recoveryMode,
        format: sourceFormat,
        workspace,
        signal: operation.signal,
        exportFormat: format,
        selection: plan.selection,
        pages,
        dpi: args.dpi,
        recalculate: branch.recalc ? true : undefined,
        content,
        ...(supportsAssets(format) ? { include_assets: outputPlan.assets.enabled } : {}),
        includeEvidence: outputPlan.evidence.enabled,
        assetLinkPrefix,
        evidenceLinkPrefix,
        resourceUri,
      });
    }
    if (prepared.source.displayPath !== resolved.source.path) {
      throw new HostDocumentError('DOCUMENT_WORKER_PROTOCOL', 'Export source did not match the authorized path');
    }
    assertResourceVersion(plan.task.source.path, prepared.source);
    await assertSourceVersion(resolved.source, operation.signal);
    ctx.emit('fs/observed', resolved.target, { kind: 'present', version: resolved.source.version as FsVersion }, operation.exec);
    protectedTargets.add(resolved.target.targetKey);
    entries.push({
      ...plan,
      entryName,
      entryDirAbs,
      outputPlan,
      prepared,
      ...(plan.task.branch.rangeReferences ? {} : {}),
      ...(parsedUri?.route !== undefined ? { route: parsedUri.route } : {}),
      assetLinkPrefix,
      evidenceLinkPrefix,
      format,
    });
  }

  // 4. Batch-wide artifact budget before any write.
  const totalArtifactBytes = entries.reduce((sum, entry) =>
    sum
    + entry.prepared.mainFiles.reduce((total, file) => total + file.data.length, 0)
    + entry.prepared.assetFiles.reduce((total, file) => total + file.data.length, 0)
    + entry.prepared.evidenceFiles.reduce((total, file) => total + file.data.length, 0), 0);
  checkedExportBytes(totalArtifactBytes, service.config.maxArtifactBytes);

  // 5. Publish each entry into the reserved batch directory, then write the manifest.
  const manifestAbs = join(batchDirAbs, 'manifest.json');
  const published: { entry: PreparedEntry; result: BatchSuccessfulResult }[] = [];
  let manifestDisplayPath = manifestAbs;
  try {
    if (destination.paths.isLocal) {
      await destination.paths.makeDirectory(dirname(batchDirAbs));
      await destination.paths.makeDirectory(batchDirAbs, { exclusive: true });
    }
    for (const entry of entries) {
      const result = await publishExport(ctx, operation.exec, {
        source: entry.info.resolved.source,
        workspace,
        prepared: entry.prepared,
        outputPlan: entry.outputPlan,
        imageGuidance: { imageLimit: imageHintLimit(ctx, caps), allowImageGuidance: runtime.allowImageGuidance },
        assertFresh: () => assertSourceVersion(entry.info.resolved.source, operation.signal),
      });
      if (result.delivery === 'batch') {
        throw new HostDocumentError('DOCUMENT_WORKER_PROTOCOL', 'Nested batch export is not supported');
      }
      published.push({ entry, result });
    }

    const manifestTasks: BatchExportManifestTask[] = [];
    const summaries: BatchExportTaskResult[] = [];
    for (const [ordinal, item] of published.entries()) {
      const { entry, result } = item;
      const branch = entry.task.branch;
      const lists = entryFileLists(result);
      const entryDirectory = result.delivery === 'directory' ? result.directory.path : dirname(result.file.path);
      manifestTasks.push({
        index: ordinal + 1,
        entry: entry.entryName,
        directory: entryDirectory,
        source: {
          id: String(entry.info.resolved.source.identity ?? entry.info.resolved.target.targetKey),
          path: entry.info.resolved.source.path,
          displayPath: entry.prepared.source.displayPath,
          queryPath: entry.task.source.path,
          format: entry.prepared.source.format,
          mount: entry.prepared.source.mount,
          locationKind: entry.prepared.source.locationKind,
          ...(entry.prepared.source.version !== undefined ? { version: entry.prepared.source.version } : {}),
          ...(entry.prepared.source.versionRoot !== undefined ? { versionRoot: entry.prepared.source.versionRoot } : {}),
          ...(entry.info.resolved.source.version !== undefined ? { hostVersion: String(entry.info.resolved.source.version) } : {}),
        },
        presentation: {
          content: branch.content ?? 'visible',
          recalc: branch.recalc,
          outline: branch.outline && !branch.search,
          ...(branch.pages ? { pages: formatIntervals(branch.pages) } : {}),
          ...(entry.rangeText ? { range: entry.rangeText } : {}),
        },
        selection: entry.prepared.selection,
        representation: entry.prepared.representation,
        mainFiles: lists.mainFiles,
        files: lists.files,
        status: 'complete',
        options: {
          ...(args.dpi !== undefined ? { dpi: args.dpi } : {}),
          assets: entry.outputPlan.assets.enabled,
          evidence: entry.outputPlan.evidence.enabled,
        },
        notes: result.notes,
      });
      summaries.push({
        index: ordinal + 1,
        entry: entry.entryName,
        directory: entryDirectory,
        source: entry.prepared.source.displayPath,
        format: result.format,
        selection: entry.prepared.selection,
        ...(lists.mainFiles[0] !== undefined ? { mainFile: lists.mainFiles[0] } : {}),
        status: 'complete',
        ...(result.recalculated ? { recalculated: true as const } : {}),
        ...(result.pageCount !== undefined ? { pageCount: result.pageCount } : {}),
        ...(result.dpi !== undefined ? { dpi: result.dpi } : {}),
      });
    }

    const manifest: BatchExportManifest = {
      kind: 'docio-export-batch',
      schemaVersion: 1,
      query: compiled.query,
      format: args.format,
      directory: destination.target.displayPath,
      count: manifestTasks.length,
      tasks: manifestTasks,
    };
    const manifestTarget = await destination.paths.target(manifestAbs);
    manifestDisplayPath = manifestTarget.displayPath;
    const manifestText = JSON.stringify(manifest, null, 2) + '\n';
    const existingManifest = await ctx.fs.stat(manifestTarget, operation.signal);
    if (existingManifest) throw fsError('FS_NOT_OBSERVED', 'A batch manifest was concurrently created.');
    ctx.emit('fs/observed', manifestTarget, { kind: 'absent' }, operation.exec);
    const approved = await ctx.waterfall('fs/write-intent', manifestTarget, operation.exec, () => undefined);
    const intent = approved ?? { kind: 'createIfAbsent' as const };
    if (intent.kind !== 'createIfAbsent') {
      throw fsError('FS_NOT_OBSERVED', 'The batch manifest is not authorized for creation.');
    }
    const written = await ctx.fs.writeText(manifestTarget, manifestText, intent, operation.signal, destination.policy);
    ctx.emit('fs/observed', manifestTarget, { kind: 'present', version: written.version }, operation.exec);

    const aggregate = aggregateCoverage(entries);
    const noteKeys = new Set<string>();
    const notes: ReadingNote[] = [];
    for (const { result } of published) {
      for (const note of result.notes) {
        const key = JSON.stringify(note);
        if (noteKeys.has(key)) continue;
        noteKeys.add(key);
        notes.push(note);
      }
    }
    const receipt: BatchExportResult = {
      kind: 'docio-export',
      status: aggregate.status,
      delivery: 'batch',
      format: args.format,
      category: exportCategoryFor(args.format),
      representation: 'batch-directory',
      selection: compiled.query,
      coverage: aggregate.coverage,
      notes,
      batch: {
        directory: destination.target.displayPath,
        manifestPath: manifestDisplayPath,
        count: summaries.length,
        tasks: summaries,
      },
    };
    if (validateJsonSchemaValue(exportSchema, receipt).length) {
      throw new HostDocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid batch export receipt');
    }
    return receipt;
  } catch (error) {
    await cleanupBatchOutput(ctx, operation.signal, destination.paths, batchDirAbs, manifestAbs,
      published.map(item => item.result), error);
    throw error;
  }
}

/** Execute the unified export query. All tasks are validated before anything is published. */
export async function executeQueryExport(runtime: QueryExportRuntime, input: unknown, exec: ToolRunContext): Promise<ExportResult> {
  const { ctx, service, caps } = runtime;
  const operation = deadline(exec, caps.exportTimeoutMs ?? DEFAULT_CONFIG.exportTimeoutMs);
  try {
    const args = parseQueryExportArgs(input);
    const workspace = callingWorkspace(exec);
    const cwd = exec.agent?.session.header.cwd ?? workspace;
    let compiled: CompiledQuery;
    try {
      compiled = compileQuery(args.query, { tool: 'export', caps, format: args.format });
    } catch (error) {
      throw toQueryHostError(error, args.query, 'export');
    }
    let expanded: ExpressionResult[];
    try {
      expanded = await expandPathExpressions(ctx.fs as unknown as QueryFs, compiled.pathWords, {
        cwd,
        signal: operation.signal,
        maxSources: MAX_QUERY_SOURCES,
        maxTraversal: MAX_QUERY_TRAVERSAL,
        maxEmbeddedDepth: caps.maxEmbeddedDepth,
        sourceLists: compiled.sourceLists,
      });
    } catch (error) {
      throw toQueryHostError(error, args.query, 'export');
    }
    const misses = expanded.filter(item => item.kind === 'pattern' && item.empty);
    if (misses.length) {
      const names = misses.map(item => "'" + item.word.raw + "'").join(', ');
      throw new HostDocumentError('DOCUMENT_NO_MATCHING_FILES',
        `No files matched the source expression ${names}; export batch was rejected so expected outputs are not omitted`,
        { stage: 'inspect', reason: 'no-matching-files' });
    }
    const { tasks } = flattenQueryTasks(compiled, expanded);
    if (!tasks.length) {
      throw new HostDocumentError('DOCUMENT_NO_MATCHING_FILES', 'No files matched the query', { stage: 'inspect', reason: 'no-matching-files' });
    }
    const context: CallContext = {
      runtime,
      operation,
      exec,
      workspace,
      cwd,
      recoveryMode: service.config?.recoveryMode ?? caps.recoveryMode,
      args,
      compiled,
    };
    const effectiveTasks = tasks.some(task => task.branch.pages !== undefined)
      ? await truncateTaskPageRanges(context, tasks)
      : tasks;
    if (isSingleTask(compiled, expanded, effectiveTasks)) {
      return await executeSingleTask(context, effectiveTasks[0]!);
    }
    return await executeBatch(context, effectiveTasks);
  } catch (error) {
    throw toHostError(operation.error(error), { args: input, tool: 'export', allowImageGuidance: runtime.allowImageGuidance });
  } finally {
    operation.close();
  }
}

export interface ExportCallPresentation {
  card: 'generic';
  title: string;
  kind: 'other';
  locations?: { path: string }[];
}

/** Presentation metadata for the host call card; never throws on malformed input. */
export function exportCallPresentation(input: unknown): ExportCallPresentation {
  const args = isRecord(input) ? input : {};
  const query = typeof args.query === 'string' ? args.query.trim() : '';
  const format = typeof args.format === 'string' ? args.format : 'file';
  const details: string[] = [];
  if (typeof args.dpi === 'number' && Number.isSafeInteger(args.dpi)) details.push(`${args.dpi} DPI`);
  if (args.evidence === true || typeof args.evidence === 'string') details.push('with evidence');
  const suffix = details.length ? ` (${details.join(', ')})` : '';
  const destination = typeof args.output === 'string' && args.output.trim() ? ` → ${args.output.trim()}` : '';
  const title = query ? `Export ${query} as ${format}${suffix}${destination}` : `Export as ${format}${suffix}${destination}`;
  const simplePath = query.length > 0 && !/[\s|;()]/u.test(query);
  return { card: 'generic', title, kind: 'other', ...(simplePath ? { locations: [{ path: query }] } : {}) };
}
