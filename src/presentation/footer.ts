import type { DocioTextValue, ReadingUnits } from '../read-window-types.js';
import { codePointLength, quote } from './escape.js';
import { resourcePart } from './header.js';

export interface ReadSelectors {
  page?: number;
  sheet?: string;
  range?: string;
}

export const FOOTER_LIMIT = 300;

function locator(units: ReadingUnits | undefined): string {
  if (!units?.spans.length) {
    return '';
  }
  const first = units.spans[0]!.unit;
  const last = units.spans.at(-1)!.unit;
  const label = first === last ? `${units.kind} ${first}` : `${units.kind}s ${first}-${last}`;
  return `, ${label} of ${units.total}`;
}

function keepSelectors(args: ReadSelectors): string {
  const keep: string[] = [];
  if (args.page !== undefined) {
    keep.push(`page=${args.page}`);
  }
  if (args.sheet !== undefined) {
    keep.push(`sheet=${quote(args.sheet)}`);
  }
  if (args.range !== undefined) {
    keep.push(`range=${quote(args.range)}`);
  }
  return keep.length ? ` (keep ${keep.join(' ')})` : '';
}

export function resumeArguments(offset: number, cursor: string): string {
  return `offset=${offset} cursor=${quote(cursor)}`;
}

export function withSelectors(args: ReadSelectors, before: string, after: string): string {
  const full = before + keepSelectors(args) + after;
  return codePointLength(full) <= FOOTER_LIMIT ? full : `${before} (keep the same selectors)${after}`;
}

export function renderFooter(
  args: ReadSelectors,
  value: Pick<DocioTextValue, 'source' | 'route' | 'part' | 'totalLines' | 'offset' | 'units' | 'window'>,
): string {
  const next = value.window.next;
  if (!next) {
    return `(End of ${resourcePart(value) ?? 'document'} - total ${value.totalLines} lines)`;
  }
  const capped = value.window.stop === 'cap' ? 'Output capped. ' : '';
  const start = `(${capped}Showing lines ${value.offset}-${next.offset - 1} of ${value.totalLines}`;
  return withSelectors(args,
    `${start}${locator(value.units)}. Use ${resumeArguments(next.offset, next.cursor)}`, ' to continue.)');
}
