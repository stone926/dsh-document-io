import { DocumentError } from '../errors.js';

import { mergeRanges } from '../reading-facts.js';
import type { LineRange } from '../resource-types.js';

export type Interval = LineRange;

// Turn a strictly increasing sequence of positions into its contiguous runs.
export function intervalsOf(indices: readonly number[]): Interval[] {
  const ranges: Interval[] = [];
  for (const index of indices) {
    const last = ranges.at(-1);
    if (last?.end === index - 1) last.end = index;
    else ranges.push({ start: index, end: index });
  }
  return ranges;
}

export function parseIntervals(value: unknown, name: 'lines' | 'pages', stage = 'inspect'): Interval[] {
  const invalid = (reason: string): never => {
    throw new DocumentError('INVALID_ARGS', name + ' ' + reason, { stage });
  };
  if (typeof value !== 'string' || !value.trim() || value.length > 4096) {
    return invalid('must be a 1-based selection such as "3" or "1,3-5" (up to 4096 characters)');
  }
  const parsed = value.split(',').map(part => {
    const match = /^([1-9]\d*)?(?:\s*-\s*([1-9]\d*)?)?$/u.exec(part.trim());
    if (!match || (!match[1] && !match[2])) {
      return invalid('must use 1-based ranges, e.g. "3", "-5", "2,4-6", "8-" or "1-" for all');
    }
    const start = Number(match[1] ?? 1);
    const open = part.includes('-') && !match[2];
    const end = open ? Infinity : Number(match[2] ?? start);
    if (!Number.isSafeInteger(start) || !open && (!Number.isSafeInteger(end) || end < start)) {
      return invalid('must be increasing ranges with safe integer endpoints');
    }
    return { start, end };
  });
  return mergeRanges(parsed);
}

export function formatIntervals(ranges: readonly Interval[]): string {
  return ranges.map(({ start, end }) => start === end ? String(start)
    : start + '-' + (end === Infinity ? '' : end)).join(',');
}

export function pageNumbers(ranges: readonly Interval[], maximum: number, stage = 'inspect', total?: number): number[] {
  const pages: number[] = [];
  for (const { start, end } of ranges) {
    const last = end === Infinity ? total : end;
    if (last === undefined || (total !== undefined && (start > total || last > total))) {
      throw new DocumentError('DOCUMENT_PAGE_OUT_OF_RANGE', 'Page must be from 1 to ' + (total ?? maximum) + '.', { stage });
    }
    if (last - start + 1 > maximum - pages.length) {
      throw new DocumentError('INVALID_ARGS', 'pages must select at most ' + maximum + ' pages', { stage });
    }
    for (let n = start; n <= last; n++) pages.push(n);
  }
  return pages;
}

/**
 * Resolve a page selector against one concrete source. Unlike `pageNumbers`,
 * finite intervals that extend past the last available page are clipped to the
 * document's page count; ranges that start beyond the document still fail.
 */
function clippedPageIntervals(ranges: readonly Interval[], stage: string, total: number): Interval[] {
  const available: Interval[] = [];
  for (const { start, end } of ranges) {
    if (start > total) {
      throw new DocumentError('DOCUMENT_PAGE_OUT_OF_RANGE', 'Page must be from 1 to ' + total + '.', { stage });
    }
    available.push({ start, end: end === Infinity ? total : Math.min(end, total) });
  }
  return available;
}

export function availablePageNumbers(ranges: readonly Interval[], maximum: number, stage = 'inspect', total?: number): number[] {
  if (total === undefined) return pageNumbers(ranges, maximum, stage);
  return pageNumbers(clippedPageIntervals(ranges, stage, total), maximum, stage, total);
}

/** Clip each interval's end to the source's page count while keeping the caller's interval list shape. */
export function availablePageIntervals(ranges: readonly Interval[], stage = 'inspect', total: number): Interval[] {
  return clippedPageIntervals(ranges, stage, total);
}

/** Encode concrete page numbers as ascending, merged intervals. */
export function intervalsFromPageNumbers(numbers: readonly number[]): Interval[] {
  const intervals: Interval[] = [];
  for (const number of [...new Set(numbers)].sort((a, b) => a - b)) {
    const last = intervals.at(-1);
    if (last && last.end !== Infinity && last.end + 1 === number) last.end = number;
    else intervals.push({ start: number, end: number });
  }
  return intervals;
}
