import { pageNumbers, parseIntervals } from './view/intervals.js';
import { DocumentError, sizeBudgetError } from './errors.js';

function invalid(message: string, stage = 'export'): never {
  throw new DocumentError('INVALID_ARGS', message, { stage });
}

export function checkedExportBytes(total: number, maximum: number) {
  if (total > maximum) throw sizeBudgetError('Export exceeds its total artifact byte budget', total, maximum, { stage: 'export' });
  return total;
}

export type PageSelection = 'all' | number[];

export function parsePageSelection(value: unknown, maximum = 200, stage = 'export'): PageSelection | undefined {
  if (value === undefined) return undefined;
  if (typeof value !== 'string' || !value.trim() || value.length > 4096) {
    invalid('pages must be a 1-based selection such as "3", "1,3-5", or "all"', stage);
  }
  if (value.trim() === 'all') return 'all';
  return parsePages(value, maximum, stage);
}

export function parsePages(value: unknown, maximum = 200, stage = 'export'): number[] | undefined {
  if (value === undefined) return undefined;
  return pageNumbers(parseIntervals(value, 'pages', stage, true), maximum, stage);
}

export function allImagePages(pageCount: number | undefined, maximum: number, stage = 'export'): number[] {
  if (pageCount === undefined || !Number.isSafeInteger(pageCount) || pageCount < 1) {
    throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'The renderer did not supply a valid page count.', { stage });
  }
  if (pageCount > maximum) {
    const suggestion = maximum === 1 ? '"1"' : `"1-${maximum}"`;
    throw new DocumentError('DOCUMENT_TOO_LARGE',
      stage === 'export'
        ? `Exporting all ${pageCount} pages exceeds the ${maximum}-page limit. Select individual pages or a shorter range such as ${suggestion}.`
        : `Document has ${pageCount} pages, exceeding the ${maximum}-image limit per read. Specify pages such as ${suggestion} or a single page.`,
      { stage, pageCount, maxDocumentPages: maximum });
  }
  return Array.from({ length: pageCount }, (_, index) => index + 1);
}
