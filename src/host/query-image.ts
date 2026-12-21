/**
 * Query-driven image delivery for `read_image`.
 *
 * The shared query compiler expands one ordered list of (branch, source) tasks.
 * Each task is bound to an image request equivalent to the former single-source
 * parser, all tasks are rendered and checked against the attachment budgets, and
 * only then is one ordered attachment batch committed. Any failing task rejects
 * the whole call before attachments are saved.
 */
import { basename } from 'node:path';
import type { Context } from '@deepseek-ai/cordis';
import type { FsTarget, FsVersion } from '@deepseek-ai/dsh-fs';
import type { ImageAttachmentRef, SaveImageAttachment } from '@deepseek-ai/dsh-attachment';
import type { ToolDefinition, ToolRunContext } from '@deepseek-ai/dsh-tools';
import { DEFAULT_HOST_MAX_READ_IMAGES, type AdapterCaps } from '../config.js';
import type { WorkspaceServices } from '../workspace-services.js';
import type {
  ImageReadItem, ImageReadResult, ResourceAlert, ResourceRenderBatchResult, ResourceRenderResult,
  SourceChangeNotice, SourceDto,
} from '../resource-types.js';
import type { Selection, ServiceArgs, Source } from '../service-types.js';
import { assertDocioRead } from '../contracts.js';
import { imageExtension } from '../image/image-delivery.js';
import { docioImageContent } from '../presentation/image.js';
import { resultNotes } from '../presentation/notes.js';
import {
  figureImageRoute, isImageResourceRoute, parseResourceUri, resourceUri, VERSION_HISTORY_ROUTE,
  type ParsedResourceUri,
} from '../resource-uri.js';
import { availablePageNumbers, formatIntervals, pageNumbers } from '../view/intervals.js';
import { parsePageSelection, type PageSelection } from '../view/pages.js';
import { fixedSelection, type WorksheetReference } from '../view/worksheet-reference.js';
import { parseWorksheetRoute, worksheetDirectory } from '../xlsx/workbook-routes.js';
import { compileQuery, type CompiledBranch, type CompiledQuery } from '../query/compile.js';
import { legacyRange } from '../query/plan.js';
import {
  expandPathExpressions, type ExpandedSource, type ExpressionResult, type QueryFs,
} from '../query/sources.js';
import { flattenQueryTasks, type QueryTask } from '../query/tasks.js';
import { HostDocumentError, toHostError } from './errors.js';
import { imageOverview, type ImageOverviewBatch } from './image-overview.js';
import { documentPageCountFor } from './page-range.js';
import { toQueryHostError } from './query-args.js';
import { planReadWithChangeNotice } from './read-change.js';
import { validateDpi } from './request.js';
import type { PendingDelivery, SessionDisclosureTracker } from './session-disclosure.js';
import {
  assertResourceVersion, assertSourceVersion, callingWorkspace, deadline, documentFormat,
  isDocioPath, resolveReadSource,
} from './source.js';
import { isRecord } from './values.js';

const MAX_QUERY_SOURCES = 1024;
const MAX_QUERY_TRAVERSAL = 20000;

const RENDERABLE_UNIT_TEXT_ROUTE = /^((?:(?:layout\/)?pages|slides)\/[1-9]\d*)\/reading\.txt$/;
const PAGED_UNIT_PREFIX = /^(?:(?:pages|slides)|layout\/pages)\/([1-9]\d*)\//;

export interface ImageQueryArgs {
  query: string;
  dpi?: number;
}

const LEGACY_ARGUMENT_HINTS: Readonly<Record<string, string>> = {
  file_path: 'put paths and stages in query, e.g. {"query":"report.pdf | pages 1-3"}',
  pages: 'put pages in query, e.g. {"query":"report.pdf | pages 1-3"}',
  range: "put range in query, e.g. {\"query\":\"book.xlsx | range 'Q 1'!A1:F20\"}",
  view: 'read_image renders pages and ranges; write the selection as a pages or range stage in query',
  content: 'read_image renders visible content; content layers are text-only',
  lines: 'read_image does not accept lines; select pages or a range in query',
  find: 'read_image does not search; use read with an rg stage',
  context: 'read_image does not search; use read with an rg stage',
  recalculate: 'read_image renders saved values; recalc applies to read or export',
  resume: 'read_image has no resume; pass the complete query',
  limit: 'read_image has no limit; every call delivers one verified image batch',
};

/** Validate the unified `query`/`dpi` argument shape before touching sources. */
export function parseImageQueryArgs(input: unknown): ImageQueryArgs {
  if (!isRecord(input) || Array.isArray(input)) {
    throw new HostDocumentError('INVALID_ARGS', 'arguments must be an object');
  }
  const undeclared = Object.keys(input).find(key => key !== 'query' && key !== 'dpi');
  if (undeclared !== undefined) {
    const hint = LEGACY_ARGUMENT_HINTS[undeclared] ?? 'read_image accepts query and dpi';
    throw new HostDocumentError('INVALID_ARGS', `"${undeclared}" is not a declared argument; ${hint}`);
  }
  const { query, dpi: rawDpi } = input;
  if (typeof query !== 'string' || query.trim().length === 0) {
    throw new HostDocumentError('INVALID_ARGS', 'query must be a non-empty string');
  }
  const dpi = rawDpi === undefined ? undefined : validateDpi(rawDpi);
  return { query, ...(dpi !== undefined ? { dpi } : {}) };
}

function queryCall(query: string, dpi?: number): string {
  return JSON.stringify({ query, ...(dpi === undefined ? {} : { dpi }) });
}

function spellQueryPath(path: string): string {
  return /[\s|;()'"]/u.test(path) ? "'" + path.replaceAll("'", "''") + "'" : path;
}

/** Canonical spelling of the root plus the branch's page/range stage for corrections. */
function imageQuerySuggestion(root: string, branch: CompiledBranch): string {
  let query = spellQueryPath(root);
  if (branch.pages !== undefined) {
    query += ' | pages ' + formatIntervals(branch.pages);
  } else if (branch.rangeReferences !== undefined) {
    const range = legacyRange(branch);
    if (typeof range === 'string') query += ' | range ' + range;
    else if (Array.isArray(range)) query += ' | range ' + range.join(' ');
  }
  return query;
}

function worksheetContainer(route: string): string | undefined {
  const sheet = parseWorksheetRoute(route);
  if (sheet) return worksheetDirectory(sheet.selector, sheet.range, sheet.prefix).slice(0, -1);
  return undefined;
}

function baseVersionRoot(parsed: ParsedResourceUri): string {
  const suffix = `/${parsed.route}`;
  return parsed.canonicalUri.endsWith(suffix) ? parsed.canonicalUri.slice(0, -suffix.length) : parsed.rootUri;
}

function imageResourceGuidance(source: ExpandedSource, parsed: ParsedResourceUri, dpi?: number): string {
  const original = source.word.text;
  const figure = figureImageRoute(parsed.route);
  const sheet = worksheetContainer(parsed.route);
  const imagePath = figure ?? (sheet ? `${sheet}/image.png` : undefined);
  if (imagePath) {
    return `"${original}" is a text resource, not an image; use read_image with ${queryCall(`${baseVersionRoot(parsed)}/${imagePath}`, dpi)}`;
  }
  const paged = PAGED_UNIT_PREFIX.exec(parsed.route);
  if (paged) {
    return `"${original}" is a text resource, not an image; use read_image with ${queryCall(`${parsed.rootUri} | pages ${paged[1]}`, dpi)}`;
  }
  return `"${original}" is a text resource, not an image; use read_image on the document root with a pages or range stage, or read it as text`;
}

interface OrdinaryImageTaskRequest {
  kind: 'ordinary-image';
  task: QueryTask;
  /** Host-resolved display path handed to the original image reader. */
  path: string;
}

interface DocumentImageTaskRequest {
  kind: 'document-image';
  task: QueryTask;
  /** Canonical path that identifies the selected image, range or page resource. */
  imagePath: string;
  parsedResource?: ParsedResourceUri;
  format?: string;
  isResource: boolean;
  pagesSelection?: PageSelection;
  selection?: Selection;
  references?: WorksheetReference[];
  /** True when the request URI pinned an explicit document version. */
  explicitVersion: boolean;
}

type ImageTaskRequest = OrdinaryImageTaskRequest | DocumentImageTaskRequest;

/** Turn one compiled (branch, source) task into the image request it selects. */
function planImageTask(task: QueryTask, caps: AdapterCaps, dpi?: number): ImageTaskRequest {
  const { branch, source } = task;
  const isResource = source.isDocio;
  const format = isResource ? undefined : documentFormat(source.path);
  if (!format && !isResource) {
    if (branch.rangeReferences !== undefined) {
      throw new HostDocumentError(
        'INVALID_ARGS',
        `range applies only to XLS and XLSX workbooks; read_image cannot render a range from "${source.path}"`,
        { stage: 'inspect' },
      );
    }
    if (branch.pages !== undefined) {
      try {
        pageNumbers(branch.pages, 1, 'inspect', 1);
      } catch (error) {
        throw toHostError(error);
      }
    }
    return { kind: 'ordinary-image', task, path: source.path };
  }
  let parsedResource: ParsedResourceUri | undefined;
  if (isResource) {
    try {
      // The source list canonicalizes docio words without preferring the image
      // leaf. Re-parse the original word so container URIs select their image
      // route exactly as the former single-source parser did.
      parsedResource = parseResourceUri(source.word.text, {
        maxEmbeddedDepth: caps.maxEmbeddedDepth,
        preferImage: true,
      });
    } catch (error) {
      throw new HostDocumentError(
        'INVALID_ARGS',
        error instanceof Error && error.message ? error.message : 'file_path is not a valid absolute docio resource URI',
        { stage: 'inspect' },
      );
    }
  }
  const route = parsedResource?.route;
  if (route === VERSION_HISTORY_ROUTE) {
    throw new HostDocumentError(
      'INVALID_ARGS',
      `Version history cannot be rendered as an image; use read with ${queryCall(source.word.text, dpi)}`,
      { stage: 'inspect' },
    );
  }
  if (parsedResource?.contentBasis) {
    const basis = parsedResource.contentBasis;
    const cleanRoot = parsedResource.rootUri.replace(new RegExp(`/${basis}$`, 'u'), '');
    throw new HostDocumentError(
      'INVALID_ARGS',
      `${basis}/ is a text content view and cannot be rendered as an image; use read_image on the document root with ${queryCall(imageQuerySuggestion(cleanRoot, branch), dpi)}`,
      { stage: 'inspect' },
    );
  }
  const sheet = route ? parseWorksheetRoute(route) : undefined;
  const selectors = branch.pages !== undefined || branch.rangeReferences !== undefined;
  const sheetScope = branch.rangeReferences !== undefined && sheet !== undefined && !sheet.range
    && (sheet.leaf === 'reading.txt' || sheet.kind === 'image');
  if (parsedResource && parsedResource.nodeLevel !== 'A' && selectors && !sheetScope) {
    const selector = branch.pages !== undefined ? 'pages' : 'range';
    const noun = parsedResource.nodeLevel === 'B' ? 'unit' : 'leaf';
    throw new HostDocumentError(
      'INVALID_ARGS',
      `${selector} cannot be combined with a ${noun} URI; use the selector on the document root with ${queryCall(imageQuerySuggestion(parsedResource.rootUri, branch), dpi)}`,
      { stage: 'inspect' },
    );
  }
  let effective = parsedResource;
  let imagePath = effective?.canonicalUri ?? source.path;
  if (effective && effective.nodeLevel !== 'A' && !isImageResourceRoute(effective.route)) {
    const unit = sheet?.leaf === 'reading.txt' ? worksheetContainer(effective.route)
      : RENDERABLE_UNIT_TEXT_ROUTE.exec(effective.route)?.[1];
    if (!unit) {
      throw new HostDocumentError('INVALID_ARGS', imageResourceGuidance(source, effective, dpi), { stage: 'inspect' });
    }
    try {
      effective = parseResourceUri(`${baseVersionRoot(effective)}/${unit}/image.png`, {
        maxEmbeddedDepth: caps.maxEmbeddedDepth,
        preferImage: true,
      });
    } catch (error) {
      throw new HostDocumentError(
        'INVALID_ARGS',
        error instanceof Error && error.message ? error.message : 'Invalid document resource URI',
        { stage: 'inspect' },
      );
    }
    imagePath = effective.canonicalUri;
  }
  const pagesSelection = branch.pages === undefined ? undefined
    : parsePageSelection(formatIntervals(branch.pages), caps.maxDocumentPages, 'inspect');
  let references: WorksheetReference[] | undefined;
  if (branch.rangeReferences !== undefined) references = branch.rangeReferences.map(ref => ({ ...ref }));
  const selection = references !== undefined && references.length === 1 && !sheetScope
    ? fixedSelection(references[0]!) : undefined;
  return {
    kind: 'document-image',
    task,
    imagePath,
    ...(effective ? { parsedResource: effective } : {}),
    ...(format ? { format } : {}),
    isResource,
    ...(pagesSelection !== undefined ? { pagesSelection } : {}),
    ...(selection !== undefined ? { selection } : {}),
    ...(selection === undefined && references !== undefined ? { references } : {}),
    explicitVersion: effective?.version !== undefined,
  };
}

function requireAttachments(ctx: Context) {
  const attachments = ctx.get('attachments');
  if (!attachments) {
    throw new HostDocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'No durable attachment service is mounted');
  }
  return attachments;
}

async function assertImageRoute(ctx: Context, exec: ToolRunContext, path: string): Promise<void> {
  const routed = exec.agent?.session.requestHeader()?.config;
  const provider = routed?.provider ?? exec.agent?.options.provider;
  const model = routed?.model ?? exec.agent?.options.model;
  const llm = ctx.get('llm');
  if (!provider || !model || !llm) {
    throw new HostDocumentError(
      'DOCUMENT_BACKEND_UNAVAILABLE',
      `cannot read "${path}" as an image: the current model route could not be resolved`,
      { stage: 'authorize', reason: 'model-route-unavailable' },
    );
  }
  const active = await llm.resolveModelInfo(provider, model, exec.signal);
  if (!active.inputModalities?.includes('image')) {
    throw new HostDocumentError(
      'MODEL_DOES_NOT_SUPPORT_IMAGES',
      `cannot read "${path}" as an image: model "${model}" does not accept images`,
      { stage: 'authorize', reason: 'model-does-not-support-images' },
    );
  }
}

async function saveAttachmentBatch(
  attachments: ReturnType<typeof requireAttachments>,
  inputs: readonly SaveImageAttachment[],
): Promise<readonly ImageAttachmentRef[]> {
  if (typeof attachments.saveImages === 'function') {
    return attachments.saveImages(inputs);
  }
  const refs: ImageAttachmentRef[] = [];
  for (const input of inputs) {
    refs.push(await attachments.saveImage(input));
  }
  return refs;
}

async function renderTaskBatch(
  service: WorkspaceServices,
  input: ServiceArgs & { workspace: string },
): Promise<ResourceRenderBatchResult> {
  if (typeof service.renderResources === 'function') {
    return service.renderResources(input);
  }
  const single = await service.renderResource(input);
  return {
    items: [single],
    root: single.source.versionRoot ?? resourceUri(single.source.mount, ''),
    source: single.source,
    ...(single.sourceHash ? { sourceHash: single.sourceHash } : {}),
    ...(single.dpi !== undefined ? { dpi: single.dpi } : {}),
    ...(single.label.total !== undefined ? { unitTotal: single.label.total } : {}),
    alerts: single.alerts ?? [],
  };
}

interface RenderedTask {
  request: DocumentImageTaskRequest;
  source: Source;
  target: FsTarget;
  batch: ResourceRenderBatchResult;
}

export interface QueryImageDeps {
  ctx: Context;
  service: WorkspaceServices;
  caps: AdapterCaps;
  protectedTargets: Set<string>;
  disclosure?: SessionDisclosureTracker;
  original: ToolDefinition;
}

function sourceKey(source: SourceDto): string {
  return `${source.mount}\u0000${source.version ?? ''}\u0000${source.displayPath}`;
}

function distinctSourcesOf(rendered: readonly RenderedTask[]): SourceDto[] {
  const sources: SourceDto[] = [];
  const seen = new Set<string>();
  for (const task of rendered) {
    const key = sourceKey(task.batch.source);
    if (seen.has(key)) continue;
    seen.add(key);
    sources.push(task.batch.source);
  }
  return sources;
}

function dedupeAlerts(alerts: readonly ResourceAlert[]): ResourceAlert[] {
  const seen = new Set<string>();
  const out: ResourceAlert[] = [];
  for (const alert of alerts) {
    const key = JSON.stringify([alert.code, alert.severity, alert.unit ?? null, alert.lines ?? null, alert.params ?? null]);
    if (seen.has(key)) continue;
    seen.add(key);
    out.push(alert);
  }
  return out;
}

/** Execute one `read_image` query through the shared compiler and source list. */
export async function executeQueryImage(deps: QueryImageDeps, input: unknown, exec: ToolRunContext): Promise<unknown> {
  const { ctx, service, caps, protectedTargets, disclosure, original } = deps;
  let args: ImageQueryArgs;
  try {
    args = parseImageQueryArgs(input);
  } catch (error) {
    throw toHostError(error, { args: isRecord(input) ? input : {}, tool: 'read_image' });
  }
  const failedCall = { args: isRecord(input) ? input : {}, tool: 'read_image' as const };
  const operation = deadline(exec, caps.totalTimeoutMs);
  let sourcePath: string | undefined;
  let sourceFormat: string | undefined;
  try {
    let compiled: CompiledQuery;
    try {
      compiled = compileQuery(args.query, { tool: 'read_image', caps });
    } catch (error) {
      throw toQueryHostError(error, args.query, 'read_image');
    }
    let expanded: ExpressionResult[];
    try {
      expanded = await expandPathExpressions(ctx.fs as unknown as QueryFs, compiled.pathWords, {
        cwd: callingWorkspace(exec),
        signal: operation.signal,
        maxSources: MAX_QUERY_SOURCES,
        maxTraversal: MAX_QUERY_TRAVERSAL,
        maxEmbeddedDepth: caps.maxEmbeddedDepth,
        sourceLists: compiled.sourceLists,
      });
    } catch (error) {
      throw toQueryHostError(error, args.query, 'read_image');
    }
    const { tasks, empty } = flattenQueryTasks(compiled, expanded);
    if (empty.length > 0) {
      const misses = [...new Set(empty.map(word => "'" + word.raw.replace(/[\r\n]+/g, ' ') + "'"))].join(', ');
      throw new HostDocumentError(
        'DOCUMENT_NO_MATCHING_FILES',
        `No files matched the query expression ${misses}; read_image requires every source expression to match`,
        { stage: 'inspect', reason: 'no-matching-files' },
      );
    }
    if (tasks.length === 0) {
      throw new HostDocumentError('DOCUMENT_NO_MATCHING_FILES', 'No files matched the query', {
        stage: 'inspect', reason: 'no-matching-files',
      });
    }
    const requests = tasks.map(task => planImageTask(task, caps, args.dpi));
    const ordinary = requests.filter(request => request.kind === 'ordinary-image');
    if (ordinary.length > 0) {
      const only = requests[0]!;
      if (requests.length !== 1 || only.kind !== 'ordinary-image') {
        throw new HostDocumentError(
          'INVALID_ARGS',
          ordinary.length === requests.length
            ? 'read_image cannot deliver several ordinary image files in one batch; call read_image once per image'
            : 'read_image cannot combine an ordinary image file with rendered document images in one batch; call read_image separately for ordinary images',
          { stage: 'inspect', reason: 'mixed-image-batch' },
        );
      }
      return original.execute({ file_path: only.path }, exec);
    }
    const documentRequests = requests.filter((request): request is DocumentImageTaskRequest => request.kind === 'document-image');
    const attachments = requireAttachments(ctx);
    await assertImageRoute(ctx, operation.exec, documentRequests[0]!.imagePath);
    const limits = attachments.imageLimits;
    const effectiveMaxImages = limits.maxImagesPerMessage ?? DEFAULT_HOST_MAX_READ_IMAGES;
    const effectiveMaxTotalBytes = limits.maxMessageImageBytes ?? caps.maxImageBytes * effectiveMaxImages;
    const effectiveMaxSingleBytes = Math.min(
      caps.maxImageBytes, limits.maxImageBytes, limits.maxMessageImageBytes ?? limits.maxImageBytes,
    );
    const workspace = callingWorkspace(exec);
    const recoveryMode = service.config?.recoveryMode ?? caps.recoveryMode;
    const pageCounts = new Map<string, number | undefined>();
    for (const request of documentRequests) {
      if (!Array.isArray(request.pagesSelection) || request.pagesSelection.length === 0
        || request.pagesSelection.every(page => page === 1) || request.task.branch.pages === undefined) continue;
      let count = pageCounts.get(request.imagePath);
      if (!pageCounts.has(request.imagePath)) {
        const { source, resource } = await resolveReadSource(ctx, operation.exec, request.imagePath, caps, service);
        const format = resource?.format ?? request.format;
        const resourceUri = resource?.uri ?? (isDocioPath(request.imagePath) ? request.imagePath : undefined);
        count = await documentPageCountFor(service, {
          source,
          recoveryMode,
          format: format ?? '',
          workspace,
          signal: operation.signal,
          ...(resourceUri !== undefined ? { resourceUri } : {}),
        }, operation.signal);
        pageCounts.set(request.imagePath, count);
      }
      if (count !== undefined) {
        request.pagesSelection = availablePageNumbers(request.task.branch.pages, caps.maxDocumentPages, 'inspect', count);
      }
    }
    let declaredPages = 0;
    for (const request of documentRequests) {
      if (Array.isArray(request.pagesSelection)) declaredPages += request.pagesSelection.length;
    }
    if (declaredPages > effectiveMaxImages) {
      throw new HostDocumentError(
        'DOCUMENT_TOO_LARGE',
        `Selected ${declaredPages} pages, exceeding the ${effectiveMaxImages}-image limit per read; select fewer pages.`,
      );
    }
    const rendered: RenderedTask[] = [];
    for (const request of documentRequests) {
      sourcePath = request.imagePath;
      sourceFormat = request.format;
      const { source, target, resource } = await resolveReadSource(ctx, operation.exec, request.imagePath, caps, service);
      sourcePath = source.path;
      sourceFormat = resource?.format ?? request.format;
      operation.stage('render');
      const renderInput: ServiceArgs & { workspace: string } = {
        source,
        recoveryMode,
        format: sourceFormat ?? '',
        workspace,
        modelRead: true as const,
        signal: operation.signal,
        pages: request.pagesSelection,
        ...(Array.isArray(request.pagesSelection) && request.pagesSelection.length === 1
          ? { page: request.pagesSelection[0]! } : {}),
        dpi: args.dpi,
        maxImages: effectiveMaxImages,
        maxTotalImageBytes: effectiveMaxTotalBytes,
        selection: request.selection,
        worksheetReferences: request.references,
        imageLimits: limits,
        imageOutput: 'attachment' as const,
        resourceUri: resource?.uri ?? (isDocioPath(request.imagePath) ? request.imagePath : undefined),
      };
      const batch = await renderTaskBatch(service, renderInput);
      if (!batch.items.length) {
        throw new HostDocumentError('DOCUMENT_WORKER_PROTOCOL', 'Document renderer returned no images');
      }
      if (batch.source.displayPath !== source.path) {
        throw new HostDocumentError('DOCUMENT_WORKER_PROTOCOL', 'Image source did not match the authorized path');
      }
      for (const item of batch.items) {
        if (item.source.displayPath !== source.path) {
          throw new HostDocumentError('DOCUMENT_WORKER_PROTOCOL', 'Image source did not match the authorized path');
        }
        assertResourceVersion(request.imagePath, item.source);
      }
      assertResourceVersion(request.imagePath, batch.source);
      await assertSourceVersion(source, operation.signal);
      rendered.push({ request, source, target, batch });
    }
    const mergedItems: ResourceRenderResult[] = rendered.flatMap(task => task.batch.items);
    const mergedAlerts = dedupeAlerts(rendered.flatMap(task => task.batch.alerts ?? []));
    if (mergedItems.length > effectiveMaxImages) {
      throw new HostDocumentError(
        'DOCUMENT_TOO_LARGE',
        `Rendered ${mergedItems.length} images, exceeding the ${effectiveMaxImages}-image limit per read; select fewer pages or a smaller range.`,
      );
    }
    let totalBytes = 0;
    for (const item of mergedItems) {
      const mediaType = item.mimeType ?? 'image/png';
      if (!limits.mediaTypes.includes(mediaType)) {
        throw new HostDocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'The attachment service does not accept the rendered image format.');
      }
      if (item.image.length > effectiveMaxSingleBytes
        || Math.max(item.width, item.height) > limits.maxImageDimension
        || item.width * item.height > limits.maxImagePixels) {
        throw new HostDocumentError('DOCUMENT_TOO_LARGE', 'The selected image exceeds the attachment service’s input limits; select a smaller range or lower dpi.');
      }
      totalBytes += item.image.length;
      if (totalBytes > effectiveMaxTotalBytes) {
        throw new HostDocumentError('DOCUMENT_TOO_LARGE', 'Rendered images exceed the per-message byte budget; select fewer pages, a smaller range, or lower dpi.');
      }
    }
    const distinctSources = distinctSourcesOf(rendered);
    const multiSource = distinctSources.length > 1;
    const firstBatch = rendered[0]!.batch;
    const mergedDpi = rendered.find(task => task.batch.dpi !== undefined)?.batch.dpi;
    const mergedUnitTotal = rendered.find(task => task.batch.unitTotal !== undefined)?.batch.unitTotal;
    const mergedBatch: ImageOverviewBatch = {
      items: mergedItems,
      root: firstBatch.root,
      source: distinctSources[0]!,
      ...(firstBatch.sourceHash !== undefined ? { sourceHash: firstBatch.sourceHash } : {}),
      ...(mergedDpi !== undefined ? { dpi: mergedDpi } : {}),
      ...(mergedUnitTotal !== undefined ? { unitTotal: mergedUnitTotal } : {}),
      alerts: mergedAlerts,
      ...(multiSource ? { sources: distinctSources } : {}),
    };
    const isPtcChild = exec.parent !== undefined;
    let overview: Awaited<ReturnType<typeof imageOverview>> | undefined;
    if (isPtcChild && mergedItems.length > 1) {
      const overviewService = service.forWorkspace?.(workspace);
      if (!overviewService) {
        throw new HostDocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'The image overview service is not available');
      }
      overview = await imageOverview(overviewService, mergedBatch, limits, effectiveMaxSingleBytes, operation.signal);
    }
    const imagesToSave = overview ? [overview.item] : mergedItems;
    operation.stage('attach');
    operation.signal.throwIfAborted();
    const attachmentInputs: SaveImageAttachment[] = imagesToSave.map((item, index) => {
      const mediaType = item.mimeType ?? 'image/png';
      const selectionName = (item.selectionLabel ?? `page-${item.page ?? index + 1}`).replace(/[\\/]/g, '-');
      const displayPath = item.source?.displayPath ?? distinctSources[0]!.displayPath;
      return {
        data: item.image,
        mediaType,
        name: `${basename(displayPath)}.${selectionName}.${imageExtension(mediaType)}`,
      };
    });
    const refs = await saveAttachmentBatch(attachments, attachmentInputs);
    if (refs.length !== imagesToSave.length) {
      throw new HostDocumentError('DOCUMENT_WORKER_PROTOCOL', 'Attachment service returned an unexpected image count');
    }
    const images: ImageReadItem[] = imagesToSave.map((item, index) => {
      const ref = refs[index]!;
      return {
        resourceUri: item.resourceUri,
        label: item.label,
        image: {
          attachmentRef: String(ref.attachmentId),
          mimeType: ref.mediaType,
          width: ref.width,
          height: ref.height,
          bytes: ref.bytes,
          ...(ref.name ? { name: ref.name } : {}),
          ...(ref.originalDimensions ? { originalDimensions: ref.originalDimensions } : {}),
          observation: 'attachment-normalized',
        },
      };
    });
    const unitTotal = multiSource ? undefined
      : images[0]?.label.unitKind === 'sheet'
        ? new Set(images.map(item => item.label.sheet)).size
        : mergedUnitTotal;
    const formats = [...new Set(distinctSources.map(source => source.format))];
    const value: ImageReadResult = {
      kind: 'docio-image',
      root: firstBatch.root,
      source: distinctSources[0]!,
      ...(multiSource ? { sources: distinctSources } : {}),
      ...(overview ? { panels: overview.panels } : mergedDpi !== undefined ? { dpi: mergedDpi } : {}),
      ...(unitTotal !== undefined ? { unitTotal } : {}),
      images,
      notes: resultNotes(mergedAlerts, formats.length === 1 ? formats[0]! : ''),
    };
    assertDocioRead(value);
    const disclosureAgent = isPtcChild ? undefined : exec.agent;
    const deferConsume = exec.token !== undefined && !isPtcChild;
    const candidates = new Map<string, { source: SourceDto; sourceHash?: string; allExplicit: boolean }>();
    const candidateOrder: string[] = [];
    for (const task of rendered) {
      const source = task.batch.source;
      const key = sourceKey(source);
      const existing = candidates.get(key);
      if (!existing) {
        candidates.set(key, {
          source,
          ...(task.batch.sourceHash !== undefined ? { sourceHash: task.batch.sourceHash } : {}),
          allExplicit: task.request.explicitVersion,
        });
        candidateOrder.push(key);
      } else {
        if (task.batch.sourceHash !== undefined && existing.sourceHash === undefined) existing.sourceHash = task.batch.sourceHash;
        existing.allExplicit &&= task.request.explicitVersion;
      }
    }
    const consumeCallbacks: (() => void)[] = [];
    let sourceChanged = false;
    let versionHistoryHelp = false;
    const verifySources = async () => {
      for (const task of rendered) await assertSourceVersion(task.source, operation.signal);
    };
    for (const key of candidateOrder) {
      const candidate = candidates.get(key)!;
      const notice = await planReadWithChangeNotice<SourceChangeNotice>(
        service,
        workspace,
        candidate,
        operation.signal,
        value => value,
        verifySources,
        {
          disclosure,
          agent: disclosureAgent,
          isExplicitVersion: candidate.allExplicit,
          deferConsume,
          onConsume: callback => { consumeCallbacks.push(callback); },
        },
      );
      if (notice.sourceChanged) sourceChanged = true;
      if (notice.versionHistoryHelp) versionHistoryHelp = true;
    }
    const onConsumeChange = consumeCallbacks.length
      ? () => { for (const callback of consumeCallbacks) callback(); }
      : undefined;
    const result: ImageReadResult = {
      ...value,
      ...(sourceChanged ? { sourceChanged: true as const } : {}),
      ...(versionHistoryHelp ? { versionHistoryHelp: true as const } : {}),
    };
    assertDocioRead(result);
    if (disclosure && disclosureAgent) {
      const deliveredImages = result.panels ? [] : result.images.flatMap(item => {
        try {
          const parsed = parseResourceUri(item.resourceUri);
          const source = result.sources?.find(candidate => candidate.mount === parsed.mount
            && (parsed.version === undefined || candidate.version === parsed.version)) ?? result.source;
          return [{
            mount: parsed.mount,
            version: parsed.version ?? source.version ?? 1,
            route: parsed.route,
            attachmentId: item.image.attachmentRef,
            ...(result.dpi !== undefined ? { dpi: result.dpi } : {}),
          }];
        } catch {
          return [];
        }
      });
      const pending: PendingDelivery = {
        agent: disclosureAgent,
        mount: result.source.mount,
        version: result.source.version,
        route: '',
        isDocumentReading: false,
        isImage: true,
        deliveredImages,
        hasSourceChanged: Boolean(result.sourceChanged),
        hasVersionHistoryHelp: Boolean(result.versionHistoryHelp),
        ...(onConsumeChange ? { onDelivered: onConsumeChange } : {}),
      };
      if (exec.token) {
        disclosure.registerPending(exec.token, pending);
      } else {
        disclosure.commitDelivered(undefined, exec.callId, exec.parent, false, docioImageContent(result), pending);
      }
    }
    const observed = new Set<string>();
    for (const task of rendered) {
      if (observed.has(task.target.targetKey)) continue;
      observed.add(task.target.targetKey);
      protectedTargets.add(task.target.targetKey);
      ctx.emit('fs/observed', task.target, { kind: 'present', version: task.source.version as FsVersion }, operation.exec);
    }
    return result;
  } catch (error) {
    throw toHostError(operation.error(error), {
      ...failedCall,
      ...(sourcePath !== undefined ? { sourcePath } : {}),
      ...(sourceFormat !== undefined ? { format: sourceFormat } : {}),
    });
  } finally {
    operation.close();
  }
}
