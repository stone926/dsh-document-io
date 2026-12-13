import { extname } from 'node:path';
import {
  isImageResourceRoute,
  parseResourceUri,
  VERSION_HISTORY_ROUTE,
  type ParsedResourceUri,
} from '../resource-uri.js';
import { fixedSelection, parseReferences, type WorksheetReference } from '../view/worksheet-reference.js';
import type { Selection } from '../service-types.js';
import { MAX_TOOL_RENDER_DPI, MIN_RENDER_DPI, validToolDpi, type AdapterCaps } from '../config.js';
import { imageSpec, imageView } from '../view/image-spec.js';
import { parsePageSelection, type PageSelection } from '../view/pages.js';
import { readArgumentsV6 } from './schemas.js';
import { documentFormat, IMAGE_EXTENSIONS, looksLikeDocioPath } from './source.js';
import { quote } from '../presentation/escape.js';
import { HostDocumentError } from './errors.js';
import { isRecord } from './values.js';
import { planView, type TextQuery, type ViewPlan } from '../view/plan.js';

export interface ToolArgs {
  file_path: string;
  pages?: string;
  range?: string;
  sheet?: string;
  recalculate?: boolean;
  format?: string;
  dpi?: number;
  output?: string;
  assets?: boolean | string;
  evidence?: boolean | string;
  command?: string;
  path?: string;
}

const EXPORT_ONLY_ARGS = new Set(['format', 'output', 'assets', 'evidence']);
const READ_ONLY_ARGS = new Set(['view', 'limit', 'find', 'context', 'lines', 'resume']);

export function requireArguments<T extends ToolArgs | TextQuery = ToolArgs>(input: unknown, declared?: object): T {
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

type OrdinaryRead = { kind: 'ordinary-image'; args: TextQuery } | { kind: 'ordinary-text'; args: TextQuery; plan: ViewPlan };
type DocumentRead = {
  args: TextQuery;
  format?: string;
  isResource: boolean;
  parsedResource?: ParsedResourceUri;
} & ({ kind: 'document-image'; pagesSelection?: PageSelection; selection?: Selection; references?: WorksheetReference[]; dpi?: number }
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
  const view = imageView(dpi);
  const paged = PAGED_UNIT_PREFIX.exec(parsed.route);
  if (paged) {
    const suggested = { file_path: parsed.rootUri, view, pages: paged[1]! };
    return `view="image" does not apply to text resource "${parsed.route}". Try read ${JSON.stringify(suggested)}.`;
  }
  const sheet = SHEET_UNIT_PREFIX.exec(parsed.route);
  if (sheet) {
    const suggested = { file_path: `${baseVersionRoot(parsed)}/${sheet[1]!}/image.png`, view };
    return `view="image" does not apply to text resource "${parsed.route}". Try read ${JSON.stringify(suggested)}.`;
  }
  const figure = FIGURE_UNIT_PREFIX.exec(parsed.route);
  if (figure) {
    const suggested = { file_path: `${baseVersionRoot(parsed)}/${figure[1]!}/image.png`, view };
    return `view="image" does not apply to text resource "${parsed.route}". Try read ${JSON.stringify(suggested)}.`;
  }
  return `view="image" does not apply to text resource "${parsed.route}". Read ${JSON.stringify(parsed.rootUri)} with view="image" and a page, slide, or sheet selector.`;
}

function selectorConflictHint(parsed: ParsedResourceUri, args: TextQuery): string {
  const selector = args.pages !== undefined ? 'pages' : 'range';
  const noun = parsed.nodeLevel === 'B' ? 'unit' : 'leaf';
  const { resume: _resume, ...suggested } = args;
  return `${selector} cannot be combined with a ${noun} URI. Try read ${JSON.stringify({ ...suggested, file_path: parsed.rootUri })}.`;
}

function parseView(view: unknown = 'auto') {
  if (view === 'auto' || view === 'text' || view === 'outline') return { kind: view };
  const image = imageSpec(view);
  if (image) return { kind: 'image', ...image };
  throw new HostDocumentError('INVALID_ARGS', `view must be auto, text, outline, image or image@DPI (${MIN_RENDER_DPI} to ${MAX_TOOL_RENDER_DPI}, e.g. image@200)`);
}

export function parseReadRequest(input: unknown, caps: AdapterCaps): ReadRequest {
  const rawArgs = requireArguments<TextQuery>(input, readArgumentsV6.properties);
  validatePath(rawArgs.file_path);
  const { kind: view, dpi } = parseView(rawArgs.view);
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
  let args: TextQuery = parsedResource ? { ...rawArgs, file_path: parsedResource.canonicalUri } : rawArgs;
  const route = parsedResource?.route;
  const imageRoute = route !== undefined && isImageResourceRoute(route);
  const format = isResource ? undefined : documentFormat(args.file_path);
  const imageFile = isResource ? imageRoute : IMAGE_EXTENSIONS.has(extname(args.file_path).toLowerCase());
  const image = view === 'image' || (view === 'auto' && imageFile);
  const selectors = args.pages !== undefined || args.range !== undefined;
  if (args.pages !== undefined && args.range !== undefined) {
    throw new HostDocumentError('INVALID_ARGS', 'pages and range are mutually exclusive');
  }
  const navigation = args.find !== undefined || args.context !== undefined || view === 'outline';
  if ((image || imageRoute) && (navigation || args.lines !== undefined || args.resume !== undefined || args.limit !== undefined)) {
    throw new HostDocumentError('INVALID_ARGS', 'find, context, outline, lines, limit and resume require a text view');
  }
  if (route === VERSION_HISTORY_ROUTE && (navigation || image || selectors || args.recalculate !== undefined)) {
    throw new HostDocumentError('INVALID_ARGS', 'Version history requires a text read. Use lines or limit to select entries.');
  }
  const plan = image ? undefined : planView(args, caps);
  if (!format && !isResource) {
    if (plan?.field) throw new HostDocumentError('INVALID_ARGS', 'find.field requires a workbook or a document with comment or link fields');
    if (args.recalculate !== undefined || args.range !== undefined) {
      throw new HostDocumentError('INVALID_ARGS', 'range and recalculate apply only to XLS and XLSX workbooks');
    }
    if (selectors || dpi !== undefined) throw new HostDocumentError('INVALID_ARGS', 'pages and image@DPI apply only to documents');
    return plan ? { kind: 'ordinary-text', args, plan } : { kind: 'ordinary-image', args };
  }
  const sheetScope = args.range !== undefined && route && /^(?:recalculated\/)?sheets\/[1-9]\d*\/(?:reading\.txt|image\.png)$/u.test(route);
  if (parsedResource && parsedResource.nodeLevel !== 'A' && selectors && !sheetScope) {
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
    } else {
      throw new HostDocumentError('INVALID_ARGS', imageResourceErrorHint(parsedResource, dpi));
    }
  }
  if (args.recalculate === true && image) {
    throw new HostDocumentError('INVALID_ARGS', 'recalculate applies only to workbook text views');
  }
  if (args.recalculate === false && parsedResource?.basis === 'recalculated') {
    throw new HostDocumentError('INVALID_ARGS', 'recalculate=false conflicts with a recalculated/ resource URI');
  }
  const document = { args, format, isResource, parsedResource };
  if (plan) return { kind: 'document-text', plan, ...document };
  const pagesSelection = args.pages === undefined ? undefined : parsePageSelection(args.pages, caps.maxReadImages, 'inspect');
  const refs = args.range === undefined ? undefined : parseReferences(args.range, caps);
  const selection = refs?.length === 1 && !sheetScope ? fixedSelection(refs[0]!) : undefined;
  if (refs && !caps.enableWorksheetRangeImages) {
    throw new HostDocumentError('INVALID_ARGS', 'worksheet-range images are not enabled', {
      stage: 'inspect', reason: 'worksheet-render-unavailable',
    });
  }
  return { kind: 'document-image', ...document, pagesSelection, dpi, selection, references: selection ? undefined : refs };
}
