import { escapeLine } from '../line-escape.js';
import type { ReadingLine, ReadingPart } from '../read-window-types.js';

interface CardGroup {
  totalLines: number;
  lines: ReadingLine[];
  part?: ReadingPart;
}

function marker(part: ReadingPart, text: string): string {
  if (part.kind === 'sheet') {
    if (text.startsWith('[Sheet ' + part.index + '/')) return '';
    return '[' + (part.label || 'Sheet ' + part.index) + (part.range ? '!' + part.range : '') + '] ';
  }
  const label = '[' + (part.kind === 'slide' ? 'Slide' : part.kind) + ' ' + part.index + ']';
  return text.startsWith(label) ? '' : label + ' ';
}

// A DSH read card has one strictly increasing line space. Concatenate the
// selected resources, preserving gaps within each. Query coordinates stay local.
export function readCardWindow(groups: readonly CardGroup[]) {
  const lines: Pick<ReadingLine, 'number' | 'text'>[] = [];
  let totalLines = 0;
  for (const group of groups) {
    for (const line of group.lines) {
      const prefix = groups.length > 1 && line === group.lines[0] && group.part ? marker(group.part, line.text) : '';
      lines.push({
        number: totalLines + line.number,
        text: escapeLine(prefix + line.text, { keepTab: true, embedded: true }),
      });
    }
    totalLines += group.totalLines;
  }
  return { offset: lines[0]?.number ?? 1, lines, totalLines };
}
