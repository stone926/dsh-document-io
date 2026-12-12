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
import { parsePageSelection, type PageSelection } from '../export-options.js';
import { isWorkbook } from '../document-formats.js';
import { readArgumentsV6 } from './schemas.js';
import { documentFormat, IMAGE_EXTENSIONS, looksLikeDocioPath } from './source.js';
import { quote } from '../presentation/escape.js';
import { HostDocumentError } from './errors.js';
import { isRecord } from './values.js';
import { planView, type TextQuery, type ViewPlan } from '../view/plan.js';

export interface ToolArgs extends TextQuery {
  format?: string;
  dpi?: number;
  output?: string;
  assets?: boolean | string;
  evidence?: boolean | string;
  command?: string;
  path?: string;
}

const EXPORT_ONLY_ARGS = new Set(['format', 'output', 'assets', 'evidence']);
const READ_ONLY_ARGS = new Set(['view', 'offset', 'limit', 'pattern', 'regex', 'context', 'before', 'after', 'field', 'lines', 'resume']);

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

type OrdinaryRead = { kind: 'ordinary-image'; args: ToolArgs } | { kind: 'ordinary-text'; args: ToolArgs; plan: ViewPlan };
type DocumentRead = {
  args: ToolArgs;
  format?: string;
  isResource: boolean;
  parsedResource?: ParsedResourceUri;
} & ({ kind: 'document-image'; pagesSelection?: PageSelection; selection?: Selection; dpi?: number }
  | { kind: 'document-text'; plan: ViewPlan });

export type ReadRequest = OrdinaryRead | DocumentRead;

const RENDERABLE_UNIT_TEXT_ROUTE = /^(pages\/[1-9]\d*|slides\/[1-9]\d*|(?:recalculated\/)?sheets\/[1-9]\d*(?:\/ranges\/[A-Z]+[1-9]\d*-[A-Z]+[1-9]\d*)?|layout\/pages\/[1-9]\d*)\/reading\.txt$/;
const PAGED_UNIT_PREFIX = /^(?:(?:pages|slides)|layout\/pages)\/([1-9]\d*)\//;
const SHEET_UNIT_PREFIX = /^((?:recalculated\/)?sheets\/[1-9]\d*(?:\/ranges\/[A-Z]+[1-9]\d*-[A-Z]+[1-9]\d*)?)\//;
const FIGURE_UNIT_PREFIX = /^((?:slides\/[1-9]\d*|(?:recalculated\/)?sheets\/[1-9]\d*|(?:binary\/)?(?:body|(?:headers|footers|footnotes|endnotes|comments|textboxes)\/-?\d+))\/figures\/[1-9]\d*)\//;

function baseVersionRoot(parsed: ParsedResourceUri): string {
  const suffix = `/${parsed.route}`;
  return parsed.canonicalUri.endsWith(suffix)
    ? parsed.canonicalUri.slice(0, -suffix.length)
    : parsed.rootUri;
}

function imageResourceErrorHint(parsed: ParsedResourceUri, dpi?: number): string {
  const dpiPart = dpi !== undefined ? { dpi } : {};
  const paged = PAGED_UNIT_PREFIX.exec(parsed.route);
  if (paged) {
    const suggested = { file_path: parsed.rootUri, view: 'image', pages: paged[1]!, ...dpiPart };
    return `view="image" does not apply to text resource "${parsed.route}". Try read ${JSON.stringify(suggested)}.`;
  }
  const sheet = SHEET_UNIT_PREFIX.exec(parsed.route);
  if (sheet) {
    const suggested = { file_path: `${baseVersionRoot(parsed)}/${sheet[1]!}/image.png`, ...dpiPart };
    return `view="image" does not apply to text resource "${parsed.route}". Try read ${JSON.stringify(suggested)}.`;
  }
  const figure = FIGURE_UNIT_PREFIX.exec(parsed.route);
  if (figure) {
    const suggested = { file_path: `${baseVersionRoot(parsed)}/${figure[1]!}/image.png`, ...dpiPart };
    return `view="image" does not apply to text resource "${parsed.route}". Try read ${JSON.stringify(suggested)}.`;
  }
  return `view="image" does not apply to text resource "${parsed.route}". Read ${JSON.stringify(parsed.rootUri)} with view="image" and a page, slide, or sheet selector.`;
}

function selectorConflictHint(parsed: ParsedResourceUri, args: ToolArgs): string {
  const selectorName = args.pages !== undefined ? 'pages' : args.sheet !== undefined ? 'sheet' : 'range';
  const noun = parsed.nodeLevel === 'B' ? 'unit' : 'leaf';
  if (args.range !== undefined && args.sheet === undefined) {
    return `${selectorName} cannot be combined with a ${noun} URI; pass both sheet and range on root URI ${JSON.stringify(parsed.rootUri)} (with range=${JSON.stringify(args.range)}).`;
  }
  const suggested: Record<string, unknown> = { file_path: parsed.rootUri };
  if (args.view && args.view !== 'auto') suggested.view = args.view;
  if (typeof args.pages === 'string' && args.pages.trim()) suggested.pages = args.pages;
  if (args.sheet?.length) suggested.sheet = args.sheet;
  if (typeof args.range === 'string' && args.range.trim()) suggested.range = args.range;
  if (typeof args.dpi === 'number' && Number.isSafeInteger(args.dpi) && args.dpi >= MIN_RENDER_DPI && args.dpi <= MAX_TOOL_RENDER_DPI) {
    suggested.dpi = args.dpi;
  }
  if (typeof args.recalculate === 'boolean') suggested.recalculate = args.recalculate;
  if (typeof args.pattern === 'string' && args.pattern.trim()) suggested.pattern = args.pattern.trim();
  for (const name of ['lines', 'regex', 'field', 'context', 'before', 'after'] as const) {
    if (args[name] !== undefined) suggested[name] = args[name];
  }
  if (typeof args.offset === 'number' && Number.isSafeInteger(args.offset) && args.offset >= 1) suggested.offset = args.offset;
  if (typeof args.limit === 'number' && Number.isSafeInteger(args.limit) && args.limit >= 1) suggested.limit = args.limit;
  return `${selectorName} cannot be combined with a ${noun} URI. Try read ${JSON.stringify(suggested)}.`;
}

export function parseReadRequest(input: unknown, caps: AdapterCaps): ReadRequest {
  const rawArgs = requireArguments(input, readArgumentsV6.properties);
  validatePath(rawArgs.file_path);
  const view = rawArgs.view ?? 'auto';
  if (!['auto', 'text', 'image', 'outline'].includes(view)) {
    throw new HostDocumentError('INVALID_ARGS', 'view must be auto, text, image or outline');
  }
  if (rawArgs.recalculate !== undefined && typeof rawArgs.recalculate !== 'boolean') {
    throw new HostDocumentError('INVALID_ARGS', 'recalculate must be a boolean');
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
  let args: ToolArgs = parsedResource ? { ...rawArgs, file_path: parsedResource.canonicalUri } : rawArgs;
  let route = parsedResource?.route;
  let imageRoute = route !== undefined && isImageResourceRoute(route);
  const format = isResource ? undefined : documentFormat(args.file_path);
  const imageFile = isResource ? imageRoute : IMAGE_EXTENSIONS.has(extname(args.file_path).toLowerCase());
  const image = view === 'image' || (view === 'auto' && imageFile);
  const selectors = args.pages !== undefined || args.sheet !== undefined || args.range !== undefined;
  const navigation = args.pattern !== undefined || args.regex !== undefined || view === 'outline';
  const enhanced = args.lines !== undefined || args.resume !== undefined || args.context !== undefined
    || args.before !== undefined || args.after !== undefined || args.field !== undefined;
  if ((image || imageRoute) && (enhanced || navigation)) {
    throw new HostDocumentError('INVALID_ARGS', 'search, outline and line selection require a text view');
  }
  if (route === VERSION_HISTORY_ROUTE && (enhanced || navigation || image || selectors || args.dpi !== undefined || args.recalculate !== undefined)) {
    throw new HostDocumentError('INVALID_ARGS', 'Version history requires a text read. Use offset or limit to select entries.');
  }
  if (!format && !isResource) {
    if (args.field !== undefined) throw new HostDocumentError('INVALID_ARGS', 'field requires a workbook text search');
    if (args.recalculate !== undefined) {
      throw new HostDocumentError('INVALID_ARGS', 'recalculate applies only to XLS and XLSX workbooks');
    }
    if (selectors || args.dpi !== undefined || (image && (args.limit !== undefined || args.offset !== undefined))) {
      throw new HostDocumentError('INVALID_ARGS', image
        ? 'offset, limit, pages, dpi, sheet and range do not apply to ordinary image files'
        : 'pages, dpi, sheet and range apply only to documents');
    }
    return image ? { kind: 'ordinary-image', args } : { kind: 'ordinary-text', args, plan: planView(args, caps) };
  }
  if (format && args.field !== undefined && !isWorkbook(format)) {
    throw new HostDocumentError('INVALID_ARGS', 'field requires a workbook text search');
  }
  if (format && args.recalculate !== undefined && !isWorkbook(format)) {
    throw new HostDocumentError('INVALID_ARGS', 'recalculate applies only to XLS and XLSX workbooks');
  }
  if (parsedResource && parsedResource.nodeLevel !== 'A' && selectors) {
    throw new HostDocumentError('INVALID_ARGS', selectorConflictHint(parsedResource, args));
  }
  if (parsedResource && view === 'image' && parsedResource.nodeLevel !== 'A' && !imageRoute) {
    const unitMatch = RENDERABLE_UNIT_TEXT_ROUTE.exec(parsedResource.route);
    if (unitMatch) {
      const siblingImageUri = `${baseVersionRoot(parsedResource)}/${unitMatch[1]!}/image.png`;
      parsedResource = parseResourceUri(siblingImageUri, {
        maxEmbeddedDepth: caps.maxEmbeddedDepth,
        preferImage: true,
      });
      args = { ...args, file_path: parsedResource.canonicalUri };
      route = parsedResource.route;
      imageRoute = true;
    } else {
      throw new HostDocumentError('INVALID_ARGS', imageResourceErrorHint(parsedResource, args.dpi));
    }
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
  if (args.pages !== undefined && (args.sheet !== undefined || args.range !== undefined)) {
    throw new HostDocumentError('INVALID_ARGS', 'pages and sheet/range are mutually exclusive');
  }
  const document = { args, format, isResource, parsedResource };
  if (!image) return { kind: 'document-text', plan: planView(args, caps), ...document };
  const dpi = args.dpi !== undefined ? validateDpi(args.dpi) : undefined;
  if (Array.isArray(args.sheet)) throw new HostDocumentError('INVALID_ARGS', 'image requires one sheet name');
  const pagesSelection = parsePageSelection(args.pages, caps.maxReadImages, 'inspect');
  const selection = args.sheet !== undefined || args.range !== undefined ? normalizeSelection('xlsx', args, caps) : undefined;
  if (selection && !caps.enableWorksheetRangeImages) {
    throw new HostDocumentError('INVALID_ARGS', 'worksheet-range images are not enabled', {
      stage: 'inspect', reason: 'worksheet-render-unavailable',
    });
  }
  return { kind: 'document-image', ...document, pagesSelection, dpi, selection };
}
