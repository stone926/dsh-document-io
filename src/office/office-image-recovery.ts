import { officeLayoutError } from './office-errors.js';
import { isPresentation, isWorkbook } from '../document-formats.js';
import { DocumentError } from '../errors.js';
import type { BoundResource } from '../resource-types.js';
import { isPrivateResourceMount, resourceUri } from '../resource-uri.js';
import type { ServiceArgs } from '../service-types.js';
import { formatIntervals, intervalsOf } from '../view/intervals.js';
import { isOpenPages } from '../view/pages.js';
import { formatReference } from '../view/worksheet-reference.js';

const layoutFailures = new Set([
  'DOCUMENT_BACKEND_UNAVAILABLE', 'DOCUMENT_CONVERSION_FAILED', 'DOCUMENT_RENDER_FAILED',
  'DOCUMENT_TIMEOUT', 'DOCUMENT_PAGE_MAPPING_UNAVAILABLE',
]);

function slidePages({ page, pages }: ServiceArgs) {
  if (page !== undefined) return String(page);
  if (!pages || typeof pages === 'string') return pages;
  if (!isOpenPages(pages)) return formatIntervals(intervalsOf(pages));
  if (pages.from === 1) return;
  return formatIntervals([...intervalsOf(pages.prefix), { start: pages.from, end: Infinity }]);
}

function queryPath(path: string): string {
  return /[\s|;()'"]/u.test(path) ? "'" + path.replaceAll("'", "''") + "'" : path;
}

// Preserve the selected source, not a renderer's page index in a printed workbook.
// A render job can be shared by callers with different public aliases.
export function officeImageFailure(error: unknown, bound: BoundResource, args: ServiceArgs): never {
  const { state, version } = bound;
  const mount = state.alias ?? state.mount;
  if (!args.modelRead || !(error instanceof DocumentError) || args.signal?.aborted ||
      error.details.recovery !== undefined || error.details.diagnosticDTO || isPrivateResourceMount(mount) ||
      !layoutFailures.has(error.code) && error.reason !== 'legacy-container-padding-unproven' ||
      !isPresentation(state.format) && !isWorkbook(state.format)) throw error;
  let query = queryPath(resourceUri(mount, '', version));
  if (isPresentation(state.format)) {
    const pages = slidePages(args);
    if (pages) query += ' | pages ' + pages;
  } else {
    const refs = args.worksheetReferences;
    const ref = refs ? refs.length === 1 && refs[0] : args.selection;
    if (ref && (ref.sheet || ref.range || 'axis' in ref || 'allSheets' in ref)) query += ' | range ' + formatReference(ref);
  }
  const recovery: Record<string, string> = { query };
  throw officeLayoutError(error, recovery);
}
