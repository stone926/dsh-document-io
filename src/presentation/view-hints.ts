import { displayRoute } from '../resource-uri.js';
import type { ExploreResource } from '../read-window-types.js';
import type { ViewGroup } from '../view/result.js';
import { intervalsOf, formatIntervals } from '../view/intervals.js';
import type { ImageGuidance } from './image-guidance.js';
import { renderNotes, sharedPageNotes, type selectNotes } from './notes.js';
import { renderExplore } from './related.js';
import type { SeenNotice } from './disclosed.js';

export type GroupHints = ReturnType<typeof selectNotes> & {
  explore: ExploreResource[];
  includeDiagnostics?: boolean;
};
export type ViewHints = Map<ViewGroup, GroupHints>;

interface Pointer {
  group: ViewGroup;
  item?: ExploreResource;
  hide: () => void;
}

// Factor repeated, genuine unit routes only. These are directions for using
// the versioned base, never a new docio URI syntax.
function sharedPointers(hints: ViewHints, seen?: SeenNotice): string[] {
  const grouped = new Map<string, { route: string; count?: number; pointers: Pointer[] }>();
  for (const [group, details] of hints) {
    const { part } = group;
    if (!part || part.range) continue;
    const add = (route: string, pointer: Pointer, count?: number) => {
      const parent = /^(layout\/|recalculated\/)?/u.exec(route)![0];
      const prefix = parent + part.kind + 's/';
      const at = prefix + part.index + '/';
      if (!route.startsWith(at)) return;
      const template = prefix + '<N>/' + route.slice(at.length);
      const key = JSON.stringify([template, pointer.item?.summary, count]);
      let bucket = grouped.get(key);
      if (!bucket) grouped.set(key, bucket = { route: template, count, pointers: [] });
      bucket.pointers.push(pointer);
    };
    for (const item of details.explore) {
      add(displayRoute(item.route), { group, item, hide: () => { details.explore = details.explore.filter(entry => entry !== item); } });
    }
    const { omitted } = details;
    if (!omitted.notes && omitted.diagnostics && omitted.diagnosticsRoute) {
      add(omitted.diagnosticsRoute, { group, hide: () => { omitted.diagnostics = 0; } }, omitted.diagnostics);
    }
  }
  const lines: string[] = [];
  for (const { route, pointers, count } of grouped.values()) {
    if (pointers.length < 2) continue;
    const first = pointers[0]!;
    const numbers = [...new Set(pointers.map(p => p.group.part!.index))].sort((a, b) => a - b);
    if (numbers.length < 2) continue;
    const indices = formatIntervals(intervalsOf(numbers));
    const target = route + ' (N=' + indices + ')';
    const line = count === undefined
      ? renderExplore([{ ...first.item!, route: target }])!
      : '(+' + count + ' diagnostic' + (count === 1 ? '' : 's') + ' each: ' + target + ')';
    if (line.length >= pointers.length * (route.length + 8)) continue;
    if (!seen?.('reading.txt', line)) lines.push(line);
    for (const pointer of pointers) pointer.hide();
  }
  return lines;
}

export function renderViewHints(hints: ViewHints, options: ImageGuidance, seen?: SeenNotice): string[] {
  const pages = [];
  for (const [group, item] of hints) {
    if (group.part?.kind === 'page' || group.part?.kind === 'slide') pages.push(item.notes);
  }
  const shared = sharedPageNotes(pages, options);
  if (hints.size > 1) shared.push(...sharedPointers(hints, seen));
  for (const [group, item] of hints) {
    const explore = renderExplore(item.explore);
    if (explore) group.hints.unshift(explore);
    group.hints.push(...renderNotes(item.notes, item.omitted, item.includeDiagnostics === true));
  }
  return shared;
}
