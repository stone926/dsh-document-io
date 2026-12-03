import { extname } from 'node:path';
import { parseResourceUri } from '../resource-uri.js';
import { normalizeSelection } from '../selection.js';
import type { Selection } from '../service-types.js';
import type { AdapterCaps } from '../config.js';
import { readArgumentsV5 } from './schemas.js';
import { documentFormat, IMAGE_EXTENSIONS, looksLikeDocioPath } from './source.js';
import { codePointLength, quote } from '../presentation/escape.js';
import { isRevisionCursor, MALFORMED_CURSOR_MESSAGE } from '../reading-facts.js';
import { HostDocumentError } from './errors.js';
import { isRecord } from './values.js';

export interface ToolArgs {
  file_path: string;
  view?: string;
  page?: number;
  offset?: number;
  limit?: number;
  cursor?: string;
  pattern?: string;
  sheet?: string;
  range?: string;
  format?: string;
  pages?: string;
  include_assets?: boolean;
  output_dir?: string;
  command?: string;
  path?: string;
}

export function requireArguments(input: unknown, declared?: object): ToolArgs {
  if (!isRecord(input) || Array.isArray(input)) {
    throw new HostDocumentError('INVALID_ARGS', 'arguments must be an object');
  }
  const undeclared = declared && Object.keys(input).find(key => !Object.hasOwn(declared, key));
  if (undeclared !== undefined) {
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
  selection?: Selection;
} & ({ kind: 'document-text' | 'document-image' | 'document-outline' }
  | { kind: 'document-search'; pattern: string });

export type ReadRequest = OrdinaryRead | DocumentRead;

export function parseReadRequest(input: unknown, caps: AdapterCaps): ReadRequest {
  const args = requireArguments(input, readArgumentsV5.properties);
  validatePath(args.file_path);
  const view = args.view ?? 'auto';
  if (!['auto', 'text', 'image', 'outline'].includes(view)) {
    throw new HostDocumentError('INVALID_ARGS', 'view must be auto, text, image or outline');
  }
  let pattern: string | undefined;
  if (args.pattern !== undefined) {
    pattern = typeof args.pattern === 'string' ? args.pattern.trim() : '';
    if (!pattern || codePointLength(pattern) > 200) {
      throw new HostDocumentError('INVALID_ARGS', 'pattern must contain 1 to 200 characters after trimming');
    }
  }
  const outline = view === 'outline';
  if (pattern !== undefined && outline) {
    throw new HostDocumentError('INVALID_ARGS', 'pattern and view="outline" are mutually exclusive');
  }
  const isResource = looksLikeDocioPath(args.file_path);
  let imageRoute = false;
  let recalculate = false;
  if (isResource) {
    try {
      const parsed = parseResourceUri(args.file_path);
      imageRoute = IMAGE_EXTENSIONS.has(extname(parsed.route).toLowerCase());
      recalculate = parsed.recalculate === true;
    } catch {
      throw new HostDocumentError('INVALID_ARGS', 'file_path is not a valid absolute docio resource URI');
    }
  }
  const format = isResource ? undefined : documentFormat(args.file_path);
  const imageFile = isResource ? imageRoute : IMAGE_EXTENSIONS.has(extname(args.file_path).toLowerCase());
  const image = view === 'image' || view === 'auto' && imageFile;
  const selectors = args.page !== undefined || args.sheet !== undefined || args.range !== undefined;
  const navigation = pattern !== undefined || outline;
  if (navigation && (image || imageRoute)) {
    throw new HostDocumentError('INVALID_ARGS', 'search and outline require a document text view');
  }
  if (!format && !isResource) {
    if (navigation) {
      throw new HostDocumentError('INVALID_ARGS', 'search and outline apply only to documents');
    }
    if (selectors || args.cursor !== undefined || image && (args.limit !== undefined || args.offset !== undefined)) {
      throw new HostDocumentError('INVALID_ARGS', image
        ? 'offset, limit, page, sheet, range and cursor do not apply to ordinary image files'
        : 'page, sheet, range and cursor apply only to documents');
    }
    return { kind: image ? 'ordinary-image' : 'ordinary-text', args };
  }
  if (isResource && selectors) {
    throw new HostDocumentError('INVALID_ARGS', 'a docio resource URI already selects its page, sheet and range');
  }
  if (image && (args.offset !== undefined || args.limit !== undefined || args.cursor !== undefined)) {
    throw new HostDocumentError('INVALID_ARGS', 'offset, limit and cursor apply only to text views');
  }
  if (args.page !== undefined) positive(args.page, 'page');
  if (args.offset !== undefined) positive(args.offset, 'offset');
  if (args.limit !== undefined && positive(args.limit, 'limit') > caps.readLimit) {
    throw new HostDocumentError('INVALID_ARGS', `limit must be less than or equal to ${caps.readLimit}`);
  }
  if (args.cursor !== undefined && (typeof args.cursor !== 'string' || !isRevisionCursor(args.cursor))) {
    throw new HostDocumentError('INVALID_ARGS', MALFORMED_CURSOR_MESSAGE);
  }
  if (args.page !== undefined && (args.sheet !== undefined || args.range !== undefined)) {
    throw new HostDocumentError('INVALID_ARGS', 'page and sheet/range are mutually exclusive');
  }
  const selection = args.sheet !== undefined || args.range !== undefined ? normalizeSelection('xlsx', args, caps) : undefined;
  if (image && recalculate) {
    throw new HostDocumentError('INVALID_ARGS', 'recalculation applies only to XLSX text reads');
  }
  if (image && selection) {
    if (!caps.enableWorksheetRangeImages) {
      throw new HostDocumentError('INVALID_ARGS', 'worksheet-range images are not enabled', {
        stage: 'inspect', reason: 'worksheet-render-unavailable',
      });
    }
    if (!selection.sheet || !selection.range) {
      throw new HostDocumentError('INVALID_ARGS', 'worksheet images require an exact sheet and range', {
        reason: 'selector-required',
      });
    }
  }
  const document = { args, format, isResource, selection };
  if (pattern !== undefined) {
    return { kind: 'document-search', pattern, ...document };
  }
  return { kind: image ? 'document-image' : outline ? 'document-outline' : 'document-text', ...document };
}
