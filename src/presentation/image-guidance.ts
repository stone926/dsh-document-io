import { DEFAULT_HOST_MAX_READ_IMAGES } from '../config.js';
import type { ReadingNote } from '../read-window-types.js';
import { formatIntervals, intervalsOf, parseIntervals, type Interval } from '../view/intervals.js';
import { mergeRanges } from '../reading-facts.js';

export interface ImageGuidance {
  visibleImageUnits?: ReadonlySet<string>;
  imageLimit?: number;
  allowImageGuidance?: boolean;
}

export function pageRanges(indices: readonly number[]): string {
  const ranges = intervalsOf(indices);
  const locations = formatIntervals(ranges);
  if (locations.length <= 110) return locations;
  const first = ranges.slice(0, 8);
  const shown = first.reduce((count, range) => count + range.end - range.start + 1, 0);
  return formatIntervals(first) + ' +' + (indices.length - shown) + ' more';
}

// A displayed location can be abbreviated. Tool arguments use only complete,
// closed ranges computed from the actual units in the reading.
function selection(ranges: readonly Interval[], limit: number) {
  const selected: Interval[] = [];
  let length = 0;
  let count = 0;
  for (const { start, end } of ranges) {
    if (limit <= 0) break;
    const range = { start, end: start + Math.min(limit - 1, end - start) };
    length += formatIntervals([range]).length + Number(selected.length > 0);
    if (length > 160) break;
    selected.push(range);
    const span = range.end - start + 1;
    count += span;
    limit -= span;
  }
  const truncated = selected.length < ranges.length || selected.at(-1)?.end !== ranges.at(-1)?.end;
  return { pages: formatIntervals(selected), count, truncated };
}

export function imageGuidance(note: ReadingNote, options: ImageGuidance, noTextPages?: readonly number[]): ReadingNote {
  if (options.allowImageGuidance === false) {
    return { ...note, params: { ...note.params, imageHidden: true } };
  }
  const where = note.units ?? note.unit;
  const kind = where?.kind ?? (note.code === 'PDF_NO_NATIVE_TEXT' ? 'page' : undefined);
  if (kind !== 'page' && kind !== 'slide') return note;
  const indices = note.units?.indices ?? (note.unit ? [note.unit.index] : noTextPages);
  if (!indices?.length) return note;
  const visible = options.visibleImageUnits;
  const unseen = visible?.size ? indices.filter(n => !visible.has(kind + ':' + n)) : indices;
  if (!unseen.length) return { ...note, params: { ...note.params, imageVisible: true } };
  const limit = Math.min(options.imageLimit ?? Infinity, DEFAULT_HOST_MAX_READ_IMAGES);
  const subset = !where || unseen.length !== indices.length;
  if (!subset && limit === DEFAULT_HOST_MAX_READ_IMAGES) return note;
  // A root no-text summary has no unit list. Keep a runnable, bounded
  // selection separately from its human-readable (possibly elided) range.
  const saved = subset && selection(intervalsOf(unseen), limit);
  return { ...note, params: { ...note.params,
    ...(limit !== DEFAULT_HOST_MAX_READ_IMAGES && { imageLimit: limit }),
    ...(saved && { unseenPages: saved.pages }),
    ...(saved && saved.truncated && { moreImages: true }) } };
}

function candidates(note: ReadingNote): Interval[] {
  const saved = note.params?.unseenPages;
  if (typeof saved === 'string') {
    // Never expand page ranges supplied by a serialized result.
    if (!saved) return [];
    try {
      const ranges = parseIntervals(saved, 'pages');
      return ranges.every(range => Number.isFinite(range.end)) ? ranges : [];
    } catch {
      return [];
    }
  }
  return note.units ? intervalsOf(note.units.indices) : note.unit ? [{ start: note.unit.index, end: note.unit.index }] : [];
}

export function imageBatch(notes: readonly ReadingNote[]) {
  let limit = DEFAULT_HOST_MAX_READ_IMAGES;
  const ranges: Interval[] = [];
  let partial = false, more = false;
  for (const note of notes) {
    const kind = note.units?.kind ?? note.unit?.kind;
    if ((kind && kind !== 'page' && kind !== 'slide') || note.params?.imageVisible === true || note.params?.imageHidden === true) continue;
    const max = note.params?.imageLimit;
    limit = Math.min(limit, typeof max === 'number' ? max : DEFAULT_HOST_MAX_READ_IMAGES);
    if (note.params?.moreImages === true) more = true;
    if (note.params?.unseenPages !== undefined && (note.unit || note.units)) partial = true;
    for (const range of candidates(note)) ranges.push(range);
  }
  if (!ranges.length) return;
  const batch = selection(mergeRanges(ranges), limit);
  if (!batch.pages) return;
  const truncated = more || batch.truncated;
  return { pages: batch.pages, count: batch.count, partial: partial || truncated, truncated };
}
