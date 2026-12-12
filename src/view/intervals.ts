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

export function parseIntervals(value: unknown, name: 'lines' | 'pages', stage = 'inspect', closed = false): Interval[] {
  const invalid = (reason: string): never => {
    throw new DocumentError('INVALID_ARGS', name + ' ' + reason, { stage });
  };
  if (typeof value !== 'string' || !value.trim() || value.length > 4096) {
    return invalid('must be a 1-based selection such as "3" or "1,3-5" (up to 4096 characters)');
  }
  const parsed = value.split(',').map(part => {
    const match = /^([1-9]\d*)?(?:\s*-\s*([1-9]\d*)?)?$/u.exec(part.trim());
    if (!match || (!match[1] && !match[2]) || (closed && (!match[1] || (part.includes('-') && !match[2])))) {
      return invalid('must contain positive numbers and ' + (closed ? 'closed ' : '') + 'ranges');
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
