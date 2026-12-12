import type { DocioTextValue, ReadingUnits } from '../read-window-types.js';
import type { TextQuery } from '../view/plan.js';
import { jsonLine } from '../line-escape.js';
import { codePointLength, quote } from './escape.js';
import { isDocumentReading } from './header.js';

export function footerLimit(uri?: string, find?: string): number {
  return 300 + (uri ? codePointLength(jsonLine(uri)) : 0) + (find ? codePointLength(jsonLine(find)) : 0);
}

export function nextHint(args: TextQuery): string {
  return 'Next: ' + jsonLine(args);
}

function locator(
  units: ReadingUnits | undefined,
  part?: Pick<DocioTextValue, 'part'>['part'],
): string {
  if (!units?.spans.length) {
    return '';
  }
  const first = units.spans[0]!.unit;
  const last = units.spans.at(-1)!.unit;
  if (part && units.kind === part.kind && first === part.index && last === part.index) {
    return '';
  }
  const label = first === last ? `${units.kind} ${first}` : `${units.kind}s ${first}-${last}`;
  return `, ${label} of ${units.total}`;
}

export function resumeArguments(uri: string, lines: string): string {
  return `file_path=${quote(uri)} lines=${quote(lines)}`;
}

export function renderFooter(
  value: Pick<DocioTextValue, 'source' | 'route' | 'part' | 'totalLines' | 'offset' | 'units' | 'window'>,
): string {
  const next = value.window.next;
  if (!next) {
    const subject = value.part?.range ? 'range' : value.part?.kind ?? (isDocumentReading(value) ? 'document' : 'resource');
    return `(End of ${subject} - total ${value.totalLines} line${value.totalLines === 1 ? '' : 's'})`;
  }
  const capped = value.window.stop === 'cap' ? 'Output capped. ' : '';
  const start = `(${capped}Lines ${value.offset}-${Number.parseInt(next.lines, 10) - 1} of ${value.totalLines}`;
  return `${start}${locator(value.units, value.part)}. ${nextHint(next)})`;
}
