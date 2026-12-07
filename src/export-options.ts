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
  if (typeof value !== 'string' || !value.trim() || value.length > 4096) {
    invalid('pages must be a 1-based selection such as "3" or "1,3-5"', stage);
  }
  const pages = new Set<number>();
  for (const part of value.split(',')) {
    const match = /^\s*([1-9]\d*)(?:\s*-\s*([1-9]\d*))?\s*$/.exec(part);
    if (!match) invalid('pages must contain positive page numbers and closed ranges', stage);
    const start = Number(match[1]), end = Number(match[2] ?? match[1]);
    if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || end < start || end - start + 1 > maximum) {
      invalid(`pages must be increasing ranges selecting at most ${maximum} pages`, stage);
    }
    for (let page = start; page <= end; page++) pages.add(page);
    if (pages.size > maximum) invalid(`pages must select at most ${maximum} pages`, stage);
  }
  return [...pages].sort((a, b) => a - b);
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
