import { DEFAULT_CONFIG } from '../config.js';
import type { ReadingNote } from '../read-window-types.js';
import { formatIntervals, intervalsOf } from '../view/intervals.js';

export interface ImageGuidance {
  visibleImageUnits?: ReadonlySet<string>;
  imageLimit?: number;
}

export function pageRanges(indices: readonly number[]): string {
  const ranges = intervalsOf(indices);
  return formatIntervals(ranges.slice(0, 8)).replaceAll(',', ', ') + (ranges.length > 8 ? ' +' + (ranges.length - 8) + ' more' : '');
}

export function pageSelectionArg(indices: readonly number[], limit = DEFAULT_CONFIG.maxReadImages): string {
  return formatIntervals(intervalsOf(indices.slice(0, Math.min(limit, DEFAULT_CONFIG.maxReadImages))));
}

// Suggested arguments come from actual unit identities, even when the human
// page list has been abbreviated. A visible image must meet the target DPI.
export function imageGuidance(note: ReadingNote, options: ImageGuidance, noTextPages?: readonly number[]): ReadingNote {
  const where = note.units ?? note.unit;
  const kind = where?.kind ?? (note.code === 'PDF_NO_NATIVE_TEXT' ? 'page' : undefined);
  if (kind !== 'page' && kind !== 'slide') return note;
  const indices = note.units?.indices ?? (note.unit ? [note.unit.index] : noTextPages);
  if (!indices?.length) return note;
  const visible = options.visibleImageUnits;
  const unseen = visible?.size ? indices.filter(n => !visible.has(kind + ':' + n)) : indices;
  if (!unseen.length) return { ...note, params: { ...note.params, imageVisible: true } };
  if (!where || unseen.length !== indices.length || unseen.length > (options.imageLimit ?? DEFAULT_CONFIG.maxReadImages)) {
    return { ...note, params: { ...note.params, unseenPages: pageSelectionArg(unseen, options.imageLimit) } };
  }
  return note;
}
