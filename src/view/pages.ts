import { DocumentError } from '../errors.js';
import { pageNumbers, parseIntervals } from './intervals.js';

// Workers receive finite values. Only the last merged run can extend to an unknown page count.
export interface OpenPages { readonly prefix: readonly number[]; readonly from: number }
export type PageSelection = readonly number[] | OpenPages;
export const ENTIRE_DOCUMENT: OpenPages = Object.freeze({ prefix: Object.freeze([]), from: 1 });

export function isOpenPages(selection: PageSelection): selection is OpenPages {
  return !Array.isArray(selection);
}

export function parsePageSelection(value: unknown, maximum: number, stage = 'export'): PageSelection {
  const ranges = parseIntervals(value, 'pages', stage);
  const tail = ranges.at(-1)!;
  if (tail.end !== Infinity) return pageNumbers(ranges, maximum, stage);
  if (tail.start === 1) return ENTIRE_DOCUMENT;
  const prefix = pageNumbers(ranges.slice(0, -1), maximum, stage);
  if (prefix.length >= maximum) {
    throw new DocumentError('INVALID_ARGS', 'pages must select at most ' + maximum + ' pages', { stage });
  }
  return { prefix, from: tail.start };
}

export function resolvePages(selection: PageSelection, pageCount: number | undefined, maximum: number, stage = 'export'): number[] {
  if (!isOpenPages(selection)) return [...selection];
  if (pageCount === undefined || !Number.isSafeInteger(pageCount) || pageCount < 1) {
    throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Missing or invalid page count', { stage });
  }
  const { prefix, from } = selection;
  const count = prefix.length + pageCount - from + 1;
  if (count > maximum) {
    const first = prefix[0] ?? from;
    const suggestion = maximum === 1 || prefix.length ? `"${first}"` : `"${first}-${first + maximum - 1}"`;
    const noun = from === 1 ? 'Document' : 'Selection';
    const unit = stage === 'export' ? 'page' : 'image';
    throw new DocumentError('DOCUMENT_TOO_LARGE',
      `${noun} has ${count} pages, exceeding the ${maximum}-${unit} limit. Try pages=${suggestion}`,
      { stage, pageCount, maxDocumentPages: maximum });
  }
  return [...prefix, ...pageNumbers([{ start: from, end: Infinity }], maximum - prefix.length, stage, pageCount)];
}
