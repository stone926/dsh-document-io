import { CAPTION_SUFFIX } from '../office/object-caption.js';
import { IMAGE_RESOURCE_LEAF } from '../resource-uri.js';
import type { PreparedPicture, RubyLineSpan } from '../resource-types.js';
import type { EbookDocument, EbookTableCell } from './ebook-parser.js';
import { ebookNestedMarker, type PicturePosition } from './ebook-reading.js';

export function ebookImageAvailable(item: PreparedPicture | undefined):
  item is Extract<PreparedPicture, { evidenceKind: 'embedded-asset' }> {
  return item?.evidenceKind === 'embedded-asset' && !!(item.artifact || item.ebookSource);
}

export function ebookImageOccurrence(picture: Record<string, unknown>) {
  return picture.usage !== 'stylesheet' && picture.usage !== 'poster'
    && picture.kind !== 'audio' && picture.kind !== 'video';
}

type Mark = { start: number; occurrence: number };

// Asset validation runs after chapter packing. Only edit a producer-owned
// span, even when a quotation contains the exact same marker.
function qualify(source: string, marks: Mark[]) {
  const replacements: string[] = [], shifts: { end: number; delta: number }[] = [];
  let cursor = 0, delta = 0;
  for (const { start, occurrence } of marks) {
    const head = '[figure figures/' + occurrence;
    if (start < cursor || !source.startsWith(head, start)) continue;
    const display = '[image unavailable';
    replacements.push(source.slice(cursor, start), display);
    cursor = start + head.length;
    delta += display.length - head.length;
    shifts.push({ end: cursor, delta });
  }
  replacements.push(source.slice(cursor));
  function offset(position: number) {
    let lo = 0, hi = shifts.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (shifts[mid]!.end <= position) lo = mid + 1;
      else hi = mid;
    }
    return position + (shifts[lo - 1]?.delta ?? 0);
  }
  return { text: replacements.join(''), offset };
}

const marker = new RegExp(String.raw`^\[figure figures/(\d+)(?:${CAPTION_SUFFIX})?\]`, 'u');

function qualifyCell(cell: EbookTableCell, positions: Map<number, Mark>, missing: Set<number>) {
  const marks = cell.readingAtoms?.flatMap(atom => atom.pictures?.flatMap(id => positions.get(id) ?? []) ?? []);
  if (!marks?.length) return;
  const { text, offset } = qualify(cell.text, marks.filter(mark => missing.has(mark.occurrence)));
  for (const { occurrence, start } of marks) {
    if (missing.has(occurrence)) continue;
    const match = marker.exec(cell.text.slice(start));
    if (Number(match?.[1]) !== occurrence) continue;
    (cell.inlineImages ??= []).push({ start: offset(start), end: offset(start) + match![0].length,
      route: `figures/${occurrence}/${IMAGE_RESOURCE_LEAF}` });
  }
  cell.text = text;
  for (const span of cell.readingAtoms!) {
    span.start = offset(span.start);
    span.end = offset(span.end);
  }
  let start = 0;
  for (const part of cell.contentParts ?? []) {
    if ('table' in part) start += ebookNestedMarker(part.table).length;
    else {
      const end = start + part.text.length;
      part.text = text.slice(offset(start), offset(end));
      start = end;
    }
  }
}

export function qualifyEbookFigures(
  book: EbookDocument, lines: string[],
  index: { picturePositions?: PicturePosition[]; rubyLines?: Record<number, RubyLineSpan[]> },
  prepared: ReadonlyMap<number, PreparedPicture>,
) {
  const byLine = new Map<number, Mark[]>(), inCells = new Map<number, Mark>();
  const missing = new Set<number>();
  for (const [occurrence, line, start] of index.picturePositions ?? []) {
    const picture = book.pictures[occurrence - 1];
    if (!picture || !ebookImageOccurrence(picture) || picture.symbolOf) continue;
    if (!line) inCells.set(occurrence, { occurrence, start });
    if (ebookImageAvailable(prepared.get(occurrence - 1))) continue;
    if (!line) missing.add(occurrence);
    else {
      const marks = byLine.get(line) ?? [];
      marks.push({ occurrence, start });
      byLine.set(line, marks);
    }
  }
  for (const [line, marks] of byLine) {
    const { text, offset } = qualify(lines[line - 1]!, marks);
    lines[line - 1] = text;
    for (const span of index.rubyLines?.[line] ?? []) {
      span.start = offset(span.start);
      span.end = offset(span.end);
    }
  }
  if (inCells.size) for (const table of book.tables) {
    for (const cell of table.data?.table_cells ?? []) qualifyCell(cell, inCells, missing);
  }
}
