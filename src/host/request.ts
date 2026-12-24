import { extname } from 'node:path';
import { suggestCall } from '../diagnostic-text.js';
import {
  figureImageRoute,
  isImageResourceRoute,
  parseResourceUri,
  VERSION_HISTORY_ROUTE,
  type ContentMode,
  type ParsedResourceUri,
} from '../resource-uri.js';
import { parseWorksheetRoute, worksheetDirectory } from '../xlsx/workbook-routes.js';
import { fixedSelection, parseReferences, type WorksheetReference } from '../view/worksheet-reference.js';
import type { Selection } from '../service-types.js';
import { MAX_TOOL_RENDER_DPI, MIN_RENDER_DPI, validToolDpi, type AdapterCaps } from '../config.js';
import { pageNumbers, parseIntervals } from '../view/intervals.js';
import { parsePageSelection, type PageSelection } from '../view/pages.js';
import { readArguments } from './schemas.js';
import { documentFormat, IMAGE_EXTENSIONS, looksLikeDocioPath } from './source.js';
import { quote } from '../presentation/escape.js';
import { HostDocumentError, toHostError } from './errors.js';
import { isRecord } from './values.js';
import { planView, type TextQuery, type ViewPlan } from '../view/plan.js';

export interface ToolArgs {
  file_path: string;
  pages?: string;
  range?: string | string[];
  recalculate?: boolean;
  content?: ContentMode;
  format?: string;
  dpi?: number;
  overview?: boolean;
  output?: string;
  assets?: boolean | string;
  evidence?: boolean | string;
  command?: string;
  path?: string;
}

const EXPORT_ONLY_ARGS = new Set(['format', 'output', 'assets', 'evidence']);
const READ_ONLY_ARGS = new Set(['view', 'limit', 'find', 'context', 'lines', 'cells', 'resume']);
const CONTENT_MODES = new Set<ContentMode>(['visible', 'hidden', 'all']);

export function validateContentMode(value: unknown): ContentMode | undefined {
  if (value === undefined) return undefined;
  if (typeof value !== 'string' || !CONTENT_MODES.has(value as ContentMode)) {
    throw new HostDocumentError('INVALID_ARGS', 'content must be "visible", "hidden", or "all"');
  }
  return value as ContentMode;
}

export function requireArguments<T extends ToolArgs | TextQuery = ToolArgs>(input: unknown, declared?: object): T {
  if (!isRecord(input) || Array.isArray(input)) {
    throw new HostDocumentError('INVALID_ARGS', 'arguments must be an object');
  }
  const undeclared = declared && Object.keys(input).find(key => !Object.hasOwn(declared, key));
  if (undeclared !== undefined) {
    if (undeclared === 'offset' || undeclared === 'start_line' || undeclared === 'end_line') {
      const startVal = input.offset ?? input.start_line;
      const start = typeof startVal === 'number' && Number.isSafeInteger(startVal) && startVal > 0 ? startVal : undefined;
      const endVal = input.end_line;
      const end = typeof endVal === 'number' && Number.isSafeInteger(endVal) && endVal > 0 ? endVal : undefined;
      const limitVal = input.limit;
      const limit = typeof limitVal === 'number' && Number.isSafeInteger(limitVal) && limitVal > 0 ? limitVal : undefined;
      let suggestion: string;
      if (start !== undefined && end !== undefined && end >= start) {
        suggestion = `Use lines="${start}-${end}"`;
      } else if (start !== undefined && limit !== undefined) {
        suggestion = `Use lines="${start}-${start + limit - 1}" or lines="${start}-" with limit=${limit}`;
      } else if (start !== undefined) {
        suggestion = `Use lines="${start}-"`;
      } else if (end !== undefined) {
        suggestion = `Use lines="1-${end}"`;
      } else {
        suggestion = 'Use lines="<start>-" (e.g. lines="100-") or lines="<start>-<end>"';
      }
      throw new HostDocumentError('INVALID_ARGS', `Unknown ${undeclared} argument. ${suggestion}`);
    }
    if (undeclared === 'cells') {
      throw new HostDocumentError('INVALID_ARGS', '"cells" is only available in programmatic tool calls');
    }
    if (undeclared === 'page') {
      const page = input.page;
      const value = typeof page === 'number' && Number.isSafeInteger(page) && page > 0 ? page : '1-5';
      throw new HostDocumentError('INVALID_ARGS', `Unknown page argument. Use pages="${value}"`);
    }
    if (undeclared === 'sheet') {
      const sheet = typeof input.sheet === 'string' && input.sheet.trim() ? input.sheet.trim() : 'SheetName';
      const range = typeof input.range === 'string' && input.range.trim() ? `!${input.range.trim()}` : '';
      const example = range ? `${sheet}${range}` : `${sheet}" or range="${sheet}!A1:F20`;
      throw new HostDocumentError('INVALID_ARGS', `Unknown sheet argument. Use range="${example}"`);
    }
    if (undeclared === 'dpi') {
      throw new HostDocumentError('INVALID_ARGS', '"dpi" is not a declared argument; use read_image or export for rendered images');
    }
    if (undeclared === 'output_dir' || undeclared === 'output_path' || undeclared === 'output_file') {
      throw new HostDocumentError('INVALID_ARGS', `${quote(undeclared, 80)} is not a declared argument; use output (a file path or directory path)`);
    }
    if (undeclared === 'include_assets' || undeclared === 'include_evidence') {
      const option = undeclared.slice('include_'.length);
      const mode = typeof input.output === 'string' ? 'a path for file output, boolean for directory output' : 'boolean';
      throw new HostDocumentError('INVALID_ARGS', `Unknown ${undeclared}. Use ${option} (${mode})`);
    }
    if (EXPORT_ONLY_ARGS.has(undeclared)) {
      throw new HostDocumentError('INVALID_ARGS', `${quote(undeclared, 80)} is not a declared argument; it applies only to export`);
    }
    if (READ_ONLY_ARGS.has(undeclared)) {
      throw new HostDocumentError('INVALID_ARGS', `${quote(undeclared, 80)} is not a declared argument; it applies only to read`);
    }
    throw new HostDocumentError('INVALID_ARGS', `${quote(undeclared, 80)} is not a declared argument`);
  }
  return input as unknown as T;
}

export function positive(value: number, name: string): number {
  if (!Number.isSafeInteger(value) || value < 1) {
    throw new HostDocumentError('INVALID_ARGS', `${name} must be a positive integer`);
  }
  return value;
}

export function validateDpi(value: unknown): number {
  if (!validToolDpi(value)) {
    throw new HostDocumentError('INVALID_ARGS', `dpi must be an integer from ${MIN_RENDER_DPI} to ${MAX_TOOL_RENDER_DPI}`);
  }
  return value;
}

export function validatePath(path: unknown): asserts path is string {
  if (typeof path !== 'string' || path.trim().length === 0) {
    throw new HostDocumentError('INVALID_ARGS', 'file_path must be a non-empty string');
  }
}

export type ReadRequest =
  | { kind: 'ordinary-text'; args: TextQuery; plan: ViewPlan }
  | {
    kind: 'document-text';
    args: TextQuery;
    format?: string;
    isResource: boolean;
    parsedResource?: ParsedResourceUri;
    plan: ViewPlan;
  };

export type ImageRequest =
  | { kind: 'ordinary-image'; args: ToolArgs; nativeArgs: Record<string, unknown> }
  | {
    kind: 'document-image';
    args: ToolArgs;
    format?: string;
    isResource: boolean;
    parsedResource?: ParsedResourceUri;
    pagesSelection?: PageSelection;
    selection?: Selection;
    references?: WorksheetReference[];
    dpi?: number;
    overview?: boolean;
  };

const RENDERABLE_UNIT_TEXT_ROUTE = /^((?:(?:layout\/)?pages|slides)\/[1-9]\d*)\/reading\.txt$/;
const PAGED_UNIT_PREFIX = /^(?:(?:pages|slides)|layout\/pages)\/([1-9]\d*)\//;

function worksheetContainer(route: string): string | undefined {
  const sheet = parseWorksheetRoute(route);
  if (sheet) return worksheetDirectory(sheet.selector, sheet.range, sheet.prefix).slice(0, -1);
}

function baseVersionRoot(parsed: ParsedResourceUri): string {
  const suffix = `/${parsed.route}`;
  return parsed.canonicalUri.endsWith(suffix)
    ? parsed.canonicalUri.slice(0, -suffix.length)
    : parsed.rootUri;
}

function imageResourceErrorHint(parsed: ParsedResourceUri, dpi?: number): string {
  const reason = 'This is a text resource';
  const dpiArg = dpi !== undefined ? { dpi } : {};
  const path = figureImageRoute(parsed.route) ?? worksheetContainer(parsed.route)?.concat('/image.png');
  if (path) {
    return suggestCall('read_image', reason, { file_path: `${baseVersionRoot(parsed)}/${path}`, ...dpiArg }, 'Read the sibling image.png');
  }
  const paged = PAGED_UNIT_PREFIX.exec(parsed.route);
  if (paged) {
    return suggestCall('read_image', reason, { file_path: parsed.rootUri, pages: paged[1]!, ...dpiArg },
      `Use read_image on the document root with pages="${paged[1]}"`);
  }
  return `${reason}. Use read_image on the document root with a page, slide or range selector`;
}

function selectorConflictHint(tool: 'read' | 'read_image', parsed: ParsedResourceUri, args: Record<string, unknown>): string {
  const selector = args.pages !== undefined ? 'pages' : 'range';
  const noun = parsed.nodeLevel === 'B' ? 'unit' : 'leaf';
  const { resume: _resume, ...suggested } = args;
  return suggestCall(tool, `${selector} cannot be combined with a ${noun} URI`,
    { ...suggested, file_path: parsed.rootUri }, 'Use the selector on the document root');
}

function legacyImageViewDpi(view: string): number | undefined {
  const match = /^image@([1-9]\d*)$/iu.exec(view);
  if (!match) return undefined;
  const dpi = Number(match[1]);
  return validToolDpi(dpi) ? dpi : undefined;
}

function rejectImageOnRead(rawArgs: TextQuery, reason: string, allowImageGuidance = true, dpi?: number): never {
  if (!allowImageGuidance) {
    throw new HostDocumentError('INVALID_ARGS', `${reason}; read supports text and outline views only`);
  }
  const suggested: Record<string, unknown> = { file_path: rawArgs.file_path };
  if (typeof rawArgs.pages === 'string' && rawArgs.pages.trim()) suggested.pages = rawArgs.pages;
  if (typeof rawArgs.range === 'string' && rawArgs.range.trim()) suggested.range = rawArgs.range;
  else if (Array.isArray(rawArgs.range) && rawArgs.range.length) suggested.range = rawArgs.range;
  if (dpi !== undefined) suggested.dpi = dpi;
  throw new HostDocumentError('INVALID_ARGS', suggestCall('read_image', reason, suggested, 'Use read_image'));
}

function parseReadView(rawArgs: TextQuery, allowImageGuidance = true): 'text' | 'outline' {
  const view = rawArgs.view;
  if (view === undefined || view === 'text') return 'text';
  if (view === 'outline') return 'outline';
  if (typeof view === 'string' && /^image(?:@.*)?$/iu.test(view)) {
    rejectImageOnRead(rawArgs, 'read supports text and outline views only', allowImageGuidance, legacyImageViewDpi(view));
  }
  throw new HostDocumentError('INVALID_ARGS', 'view must be "text" or "outline"');
}

export function parseReadRequest(
  input: unknown,
  caps: AdapterCaps,
  options?: { allowImageGuidance?: boolean; declared?: object },
): ReadRequest {
  const allowImageGuidance = options?.allowImageGuidance !== false;
  const rawArgs = requireArguments<TextQuery>(input, options?.declared ?? readArguments.properties);
  validatePath(rawArgs.file_path);
  const view = parseReadView(rawArgs, allowImageGuidance);
  const requestedContent = validateContentMode(rawArgs.content);
  if (rawArgs.recalculate !== undefined && typeof rawArgs.recalculate !== 'boolean') {
    throw new HostDocumentError('INVALID_ARGS', 'recalculate must be a boolean');
  }
  const isResource = looksLikeDocioPath(rawArgs.file_path);
  let parsedResource: ParsedResourceUri | undefined;
  if (isResource) {
    try {
      parsedResource = parseResourceUri(rawArgs.file_path, {
        maxEmbeddedDepth: caps.maxEmbeddedDepth,
        preferImage: false,
      });
    } catch (error) {
      const detail = error instanceof Error && error.message
        ? error.message
        : 'file_path is not a valid absolute docio resource URI';
      throw new HostDocumentError('INVALID_ARGS', detail);
    }
  }
  const uriContent = parsedResource?.contentBasis;
  if (requestedContent !== undefined && uriContent !== undefined && requestedContent !== uriContent) {
    throw new HostDocumentError('INVALID_ARGS', `content="${requestedContent}" conflicts with a ${uriContent}/ resource URI`);
  }
  const effectiveContent: ContentMode | undefined = requestedContent ?? uriContent;
  if (effectiveContent === 'hidden' && view === 'outline') {
    throw new HostDocumentError('INVALID_ARGS', 'content="hidden" cannot be combined with view="outline"');
  }
  const args: TextQuery = {
    ...(parsedResource ? { ...rawArgs, file_path: parsedResource.canonicalUri } : rawArgs),
    ...(effectiveContent && effectiveContent !== 'visible' ? { content: effectiveContent } : {}),
  };
  const route = parsedResource?.route;
  const imageRoute = route !== undefined && isImageResourceRoute(route);
  const format = isResource ? undefined : documentFormat(args.file_path);
  const imageFile = isResource ? imageRoute : IMAGE_EXTENSIONS.has(extname(args.file_path).toLowerCase());
  if (imageFile) {
    rejectImageOnRead(args, 'Image files and image resources require read_image', allowImageGuidance);
  }
  const selectors = args.pages !== undefined || args.range !== undefined;
  if (args.pages !== undefined && args.range !== undefined) {
    throw new HostDocumentError('INVALID_ARGS', 'pages and range are mutually exclusive');
  }
  const navigation = args.find !== undefined || args.context !== undefined || view === 'outline';
  if (route === VERSION_HISTORY_ROUTE && (navigation || selectors || args.recalculate !== undefined || effectiveContent !== undefined)) {
    throw new HostDocumentError('INVALID_ARGS', 'Version history requires a text read. Use lines or limit to select entries.');
  }
  const plan = planView(args, caps);
  if (!format && !isResource) {
    if (plan.field) throw new HostDocumentError('INVALID_ARGS', 'find.field requires a workbook or a document with comment or link fields');
    if (args.recalculate !== undefined || args.range !== undefined) {
      throw new HostDocumentError('INVALID_ARGS', 'range and recalculate apply only to XLS and XLSX workbooks');
    }
    if (effectiveContent !== undefined && effectiveContent !== 'visible') {
      throw new HostDocumentError('INVALID_ARGS', 'content applies only to documents');
    }
    if (selectors) throw new HostDocumentError('INVALID_ARGS', 'pages applies only to documents');
    return { kind: 'ordinary-text', args, plan };
  }
  const sheet = route ? parseWorksheetRoute(route) : undefined;
  const sheetScope = args.range !== undefined && sheet && !sheet.range && sheet.leaf === 'reading.txt';
  if (parsedResource && parsedResource.nodeLevel !== 'A' && selectors && !sheetScope) {
    throw new HostDocumentError('INVALID_ARGS', selectorConflictHint('read', parsedResource, args as unknown as Record<string, unknown>));
  }
  if (args.recalculate === false && parsedResource?.sourceBasis === 'recalculated') {
    throw new HostDocumentError('INVALID_ARGS', 'recalculate=false conflicts with a recalculated/ resource URI');
  }
  if (requestedContent !== undefined && requestedContent !== 'visible' && parsedResource && parsedResource.nodeLevel !== 'A'
    && !parsedResource.contentBasis && !/^(?:(?:recalculated|binary)\/)?(?:reading\.txt|(?:pages|slides|sections)\/[1-9]\d*\/reading\.txt)$/u.test(parsedResource.route)
    && !(sheet && (sheet.kind === 'reading'))) {
    throw new HostDocumentError('INVALID_ARGS', `content="${requestedContent}" applies only to document or unit readings`);
  }
  return { kind: 'document-text', args, format, isResource, parsedResource, plan };
}

export function parseImageRequest(input: unknown, caps: AdapterCaps, declared?: object): ImageRequest {
  const rawArgs = requireArguments<ToolArgs>(input, declared);
  validatePath(rawArgs.file_path);
  if (rawArgs.overview !== undefined && typeof rawArgs.overview !== 'boolean') {
    throw new HostDocumentError('INVALID_ARGS', 'overview must be a boolean');
  }
  const isResource = looksLikeDocioPath(rawArgs.file_path);
  const format = isResource ? undefined : documentFormat(rawArgs.file_path);
  if (!format && !isResource) {
    if (rawArgs.dpi !== undefined || rawArgs.range !== undefined || rawArgs.overview !== undefined) {
      throw new HostDocumentError('INVALID_ARGS', 'ordinary images accept only a page selection for page 1');
    }
    if (rawArgs.pages !== undefined) {
      try { pageNumbers(parseIntervals(rawArgs.pages, 'pages'), 1, 'inspect', 1); }
      catch (error) { throw toHostError(error); }
    }
    const { pages: _pages, ...nativeArgs } = rawArgs as unknown as Record<string, unknown>;
    return { kind: 'ordinary-image', args: rawArgs, nativeArgs };
  }
  const dpi = rawArgs.dpi === undefined ? undefined : validateDpi(rawArgs.dpi);
  if (rawArgs.pages !== undefined && rawArgs.range !== undefined) {
    throw new HostDocumentError('INVALID_ARGS', 'pages and range are mutually exclusive');
  }
  let parsedResource: ParsedResourceUri | undefined;
  if (isResource) {
    try {
      parsedResource = parseResourceUri(rawArgs.file_path, {
        maxEmbeddedDepth: caps.maxEmbeddedDepth,
        preferImage: true,
      });
    } catch (error) {
      const detail = error instanceof Error && error.message
        ? error.message
        : 'file_path is not a valid absolute docio resource URI';
      throw new HostDocumentError('INVALID_ARGS', detail);
    }
  }
  let args: ToolArgs = parsedResource ? { ...rawArgs, file_path: parsedResource.canonicalUri } : rawArgs;
  const route = parsedResource?.route;
  if (route === VERSION_HISTORY_ROUTE) {
    throw new HostDocumentError('INVALID_ARGS', 'Version history requires a text read.');
  }
  if (parsedResource?.contentBasis) {
    const cleanRoot = parsedResource.rootUri.replace(new RegExp(`/${parsedResource.contentBasis}$`, 'u'), '');
    throw new HostDocumentError('INVALID_ARGS', suggestCall('read_image',
      `${parsedResource.contentBasis}/ is a text content view and cannot be rendered as an image`,
      { file_path: cleanRoot, ...(args.pages && { pages: args.pages }), ...(args.range && { range: args.range }), ...(dpi !== undefined && { dpi }) },
      'Use read_image on the document root'));
  }
  const imageRoute = route !== undefined && isImageResourceRoute(route);
  const selectors = args.pages !== undefined || args.range !== undefined;
  const sheet = route ? parseWorksheetRoute(route) : undefined;
  const sheetScope = args.range !== undefined && sheet && !sheet.range
    && (sheet.leaf === 'reading.txt' || sheet.kind === 'image');
  if (parsedResource && parsedResource.nodeLevel !== 'A' && selectors && !sheetScope) {
    throw new HostDocumentError('INVALID_ARGS', selectorConflictHint('read_image', parsedResource, { ...args, ...(dpi !== undefined ? { dpi } : {}) }));
  }
  if (parsedResource && parsedResource.nodeLevel !== 'A' && !imageRoute) {
    const unit = sheet?.leaf === 'reading.txt' ? worksheetContainer(parsedResource.route)
      : RENDERABLE_UNIT_TEXT_ROUTE.exec(parsedResource.route)?.[1];
    if (unit) {
      const siblingImageUri = `${baseVersionRoot(parsedResource)}/${unit}/image.png`;
      parsedResource = parseResourceUri(siblingImageUri, {
        maxEmbeddedDepth: caps.maxEmbeddedDepth,
        preferImage: true,
      });
      args = { ...args, file_path: parsedResource.canonicalUri };
    } else {
      throw new HostDocumentError('INVALID_ARGS', imageResourceErrorHint(parsedResource, dpi));
    }
  }
  const pagesSelection = args.pages === undefined ? undefined : parsePageSelection(args.pages, caps.maxDocumentPages, 'inspect');
  const refs = args.range === undefined ? undefined
    : args.range === '*' ? [{ allSheets: true } as WorksheetReference]
    : parseReferences(args.range, caps);
  const selection = refs?.length === 1 && !sheetScope ? fixedSelection(refs[0]!) : undefined;
  return {
    kind: 'document-image',
    args,
    format,
    isResource,
    parsedResource,
    pagesSelection,
    dpi,
    ...(args.overview !== undefined ? { overview: args.overview } : {}),
    selection,
    references: selection ? undefined : refs,
  };
}
