import { extname } from 'node:path';
import {
  isImageResourceRoute,
  parseResourceUri,
  VERSION_HISTORY_ROUTE,
  type ParsedResourceUri,
} from '../resource-uri.js';
import { normalizeSelection } from '../selection.js';
import type { Selection } from '../service-types.js';
import { MAX_TOOL_RENDER_DPI, MIN_RENDER_DPI, type AdapterCaps } from '../config.js';
import { parsePages, parsePageSelection, type PageSelection } from '../export-options.js';
import { isWorkbook } from '../document-formats.js';
import { readArgumentsV5 } from './schemas.js';
import { documentFormat, IMAGE_EXTENSIONS, looksLikeDocioPath } from './source.js';
import { codePointLength, quote } from '../presentation/escape.js';
import { HostDocumentError } from './errors.js';
import { isRecord } from './values.js';

export interface ToolArgs {
  file_path: string;
  view?: string;
  offset?: number;
  limit?: number;
  pattern?: string;
  sheet?: string;
  range?: string;
  format?: string;
  pages?: string;
  dpi?: number;
  output?: string;
  assets?: boolean | string;
  evidence?: boolean | string;
  recalculate?: boolean;
  command?: string;
  path?: string;
}

const EXPORT_ONLY_ARGS = new Set(['format', 'output', 'assets', 'evidence']);
const READ_ONLY_ARGS = new Set(['view', 'offset', 'limit', 'pattern']);

export function requireArguments(input: unknown, declared?: object): ToolArgs {
  if (!isRecord(input) || Array.isArray(input)) {
    throw new HostDocumentError('INVALID_ARGS', 'arguments must be an object');
  }
  const undeclared = declared && Object.keys(input).find(key => !Object.hasOwn(declared, key));
  if (undeclared !== undefined) {
    if (undeclared === 'page') {
      throw new HostDocumentError('INVALID_ARGS', 'page is not a declared argument; use pages (for example pages="3" or pages="1-5")');
    }
    if (undeclared === 'output_dir' || undeclared === 'output_path' || undeclared === 'output_file') {
      throw new HostDocumentError('INVALID_ARGS', `${quote(undeclared, 80)} is not a declared argument; use output (a file path or directory path)`);
    }
    if (undeclared === 'include_assets') {
      throw new HostDocumentError('INVALID_ARGS', '"include_assets" is not a declared argument; use assets (a directory path for file outputs, or true/false for directory outputs)');
    }
    if (undeclared === 'include_evidence') {
      throw new HostDocumentError('INVALID_ARGS', '"include_evidence" is not a declared argument; use evidence (a directory path for file outputs, or true/false for directory outputs)');
    }
    if (EXPORT_ONLY_ARGS.has(undeclared)) {
      throw new HostDocumentError('INVALID_ARGS', `${quote(undeclared, 80)} is not a declared argument; it applies only to export`);
    }
    if (READ_ONLY_ARGS.has(undeclared)) {
      throw new HostDocumentError('INVALID_ARGS', `${quote(undeclared, 80)} is not a declared argument; it applies only to read`);
    }
    throw new HostDocumentError('INVALID_ARGS', `${quote(undeclared, 80)} is not a declared argument`);
  }
  return input as unknown as ToolArgs;
}

export function positive(value: number, name: string): number {
  if (!Number.isSafeInteger(value) || value < 1) {
    throw new HostDocumentError('INVALID_ARGS', `${name} must be a positive integer`);
  }
  return value;
}

export function validateDpi(value: unknown): number {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < MIN_RENDER_DPI || value > MAX_TOOL_RENDER_DPI) {
    throw new HostDocumentError('INVALID_ARGS', `dpi must be an integer from ${MIN_RENDER_DPI} to ${MAX_TOOL_RENDER_DPI}`);
  }
  return value;
}

export function validatePath(path: unknown): asserts path is string {
  if (typeof path !== 'string' || path.trim().length === 0) {
    throw new HostDocumentError('INVALID_ARGS', 'file_path must be a non-empty string');
  }
}

type OrdinaryRead = { kind: 'ordinary-text' | 'ordinary-image'; args: ToolArgs };
type DocumentRead = {
  args: ToolArgs;
  format?: string;
  isResource: boolean;
  parsedResource?: ParsedResourceUri;
  page?: number;
  pagesSelection?: PageSelection;
  dpi?: number;
  recalculate?: boolean;
  selection?: Selection;
} & ({ kind: 'document-text' | 'document-image' | 'document-outline' }
  | { kind: 'document-search'; pattern: string });

export type ReadRequest = OrdinaryRead | DocumentRead;

function selectorConflictHint(parsed: ParsedResourceUri, args: ToolArgs): string {
  const selectorName = args.pages !== undefined ? 'pages' : args.sheet !== undefined ? 'sheet' : 'range';
  const noun = parsed.nodeLevel === 'B' ? 'unit' : 'leaf';
  const suggested: Record<string, string | number | boolean> = { file_path: parsed.rootUri };
  if (args.view && args.view !== 'auto') suggested.view = args.view;
  if (args.pages !== undefined) suggested.pages = args.pages;
  if (args.sheet !== undefined) suggested.sheet = args.sheet;
  if (args.range !== undefined) suggested.range = args.range;
  if (args.dpi !== undefined) suggested.dpi = args.dpi;
  if (args.recalculate !== undefined) suggested.recalculate = args.recalculate;
  return `${selectorName} cannot be combined with a ${noun} URI. Try read ${JSON.stringify(suggested)}.`;
}

export function parseReadRequest(input: unknown, caps: AdapterCaps): ReadRequest {
  const rawArgs = requireArguments(input, readArgumentsV5.properties);
  validatePath(rawArgs.file_path);
  const view = rawArgs.view ?? 'auto';
  if (!['auto', 'text', 'image', 'outline'].includes(view)) {
    throw new HostDocumentError('INVALID_ARGS', 'view must be auto, text, image or outline');
  }
  if (rawArgs.recalculate !== undefined && typeof rawArgs.recalculate !== 'boolean') {
    throw new HostDocumentError('INVALID_ARGS', 'recalculate must be a boolean');
  }
  let pattern: string | undefined;
  if (rawArgs.pattern !== undefined) {
    pattern = typeof rawArgs.pattern === 'string' ? rawArgs.pattern.trim() : '';
    if (!pattern || codePointLength(pattern) > 200) {
      throw new HostDocumentError('INVALID_ARGS', 'pattern must contain 1 to 200 characters after trimming');
    }
  }
  const outline = view === 'outline';
  if (pattern !== undefined && outline) {
    throw new HostDocumentError('INVALID_ARGS', 'pattern and view="outline" are mutually exclusive');
  }
  const isResource = looksLikeDocioPath(rawArgs.file_path);
  let parsedResource: ParsedResourceUri | undefined;
  if (isResource) {
    try {
      parsedResource = parseResourceUri(rawArgs.file_path, {
        maxEmbeddedDepth: caps.maxEmbeddedDepth,
        preferImage: view === 'image',
      });
    } catch (error) {
      const detail = error instanceof Error && error.message
        ? error.message
        : 'file_path is not a valid absolute docio resource URI';
      throw new HostDocumentError('INVALID_ARGS', detail);
    }
  }
  const args: ToolArgs = parsedResource ? { ...rawArgs, file_path: parsedResource.canonicalUri } : rawArgs;
  const route = parsedResource?.route;
  const imageRoute = route !== undefined && isImageResourceRoute(route);
  const format = isResource ? undefined : documentFormat(args.file_path);
  const imageFile = isResource ? imageRoute : IMAGE_EXTENSIONS.has(extname(args.file_path).toLowerCase());
  const image = view === 'image' || (view === 'auto' && imageFile);
  const selectors = args.pages !== undefined || args.sheet !== undefined || args.range !== undefined;
  const navigation = pattern !== undefined || outline;
  if (route === VERSION_HISTORY_ROUTE && (navigation || image || selectors || args.dpi !== undefined || args.recalculate !== undefined)) {
    throw new HostDocumentError('INVALID_ARGS', 'Version history requires a text read. Use offset or limit to select entries.');
  }
  if (navigation && (image || imageRoute)) {
    throw new HostDocumentError('INVALID_ARGS', 'search and outline require a document text view');
  }
  if (!format && !isResource) {
    if (navigation) {
      throw new HostDocumentError('INVALID_ARGS', 'search and outline apply only to documents');
    }
    if (args.recalculate !== undefined) {
      throw new HostDocumentError('INVALID_ARGS', 'recalculate applies only to XLS and XLSX workbooks');
    }
    if (selectors || args.dpi !== undefined || (image && (args.limit !== undefined || args.offset !== undefined))) {
      throw new HostDocumentError('INVALID_ARGS', image
        ? 'offset, limit, pages, dpi, sheet and range do not apply to ordinary image files'
        : 'pages, dpi, sheet and range apply only to documents');
    }
    return { kind: image ? 'ordinary-image' : 'ordinary-text', args };
  }
  if (format && args.recalculate !== undefined && !isWorkbook(format)) {
    throw new HostDocumentError('INVALID_ARGS', 'recalculate applies only to XLS and XLSX workbooks');
  }
  if (parsedResource && parsedResource.nodeLevel !== 'A' && selectors) {
    throw new HostDocumentError('INVALID_ARGS', selectorConflictHint(parsedResource, args));
  }
  if (parsedResource && view === 'image' && parsedResource.nodeLevel !== 'A' && !imageRoute) {
    const suggested = { file_path: parsedResource.rootUri, view: 'image', ...(args.dpi !== undefined ? { dpi: args.dpi } : {}) };
    throw new HostDocumentError(
      'INVALID_ARGS',
      `view="image" does not apply to text resource "${parsedResource.route}". Try read ${JSON.stringify(suggested)}.`,
    );
  }
  if (args.recalculate === true && image) {
    throw new HostDocumentError('INVALID_ARGS', 'recalculate applies only to workbook text views');
  }
  if (args.recalculate === false && parsedResource?.basis === 'recalculated') {
    throw new HostDocumentError('INVALID_ARGS', 'recalculate=false conflicts with a recalculated/ resource URI');
  }
  if (image && (args.offset !== undefined || args.limit !== undefined)) {
    throw new HostDocumentError('INVALID_ARGS', 'offset and limit apply only to text views');
  }
  if (!image && args.dpi !== undefined) {
    throw new HostDocumentError('INVALID_ARGS', 'dpi applies only to image views');
  }
  if (args.offset !== undefined) positive(args.offset, 'offset');
  if (args.limit !== undefined && positive(args.limit, 'limit') > caps.readLimit) {
    throw new HostDocumentError('INVALID_ARGS', `limit must be less than or equal to ${caps.readLimit}`);
  }
  if (args.pages !== undefined && (args.sheet !== undefined || args.range !== undefined)) {
    throw new HostDocumentError('INVALID_ARGS', 'pages and sheet/range are mutually exclusive');
  }
  const dpi = args.dpi !== undefined ? validateDpi(args.dpi) : undefined;
  let singlePage: number | undefined;
  let pagesSelection: PageSelection | undefined;
  if (args.pages !== undefined) {
    if (image) {
      pagesSelection = parsePageSelection(args.pages, caps.maxReadImages, 'inspect');
    } else {
      if (typeof args.pages === 'string' && args.pages.trim() === 'all') {
        throw new HostDocumentError('INVALID_ARGS', 'text views accept a single page (e.g. pages="3"); omit pages to read the whole document, or use view="image" for multiple pages');
      }
      const parsed = parsePages(args.pages, caps.maxDocumentPages, 'inspect')!;
      if (parsed.length !== 1) {
        throw new HostDocumentError('INVALID_ARGS', 'text views accept a single page (e.g. pages="3"); omit pages to read the whole document, or use view="image" for multiple pages');
      }
      singlePage = parsed[0];
    }
  }
  const selection = args.sheet !== undefined || args.range !== undefined ? normalizeSelection('xlsx', args, caps) : undefined;
  if (image && selection && !caps.enableWorksheetRangeImages) {
    throw new HostDocumentError('INVALID_ARGS', 'worksheet-range images are not enabled', {
      stage: 'inspect', reason: 'worksheet-render-unavailable',
    });
  }
  const document = {
    args,
    format,
    isResource,
    ...(parsedResource ? { parsedResource } : {}),
    page: singlePage,
    pagesSelection,
    dpi,
    ...(args.recalculate !== undefined ? { recalculate: args.recalculate } : {}),
    selection,
  };
  if (pattern !== undefined) {
    return { kind: 'document-search', pattern, ...document };
  }
  return { kind: image ? 'document-image' : outline ? 'document-outline' : 'document-text', ...document };
}
