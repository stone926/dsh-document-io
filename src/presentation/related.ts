import type { SeenNotice } from './disclosed.js';
import type { ExploreResource, ReadingLine, RelatedResource } from '../read-window-types.js';
import type { ResourceReference, SourceDto } from '../resource-types.js';
import { rangeInWindow } from '../reading-facts.js';
import { displayRoute, isMetaRoute, parseResourceUri } from '../resource-uri.js';
import { codePointLength, escapeLine, quote, truncate } from './escape.js';

const RELATED_LIMIT = 6;
const RELATED_CHARACTERS = 400;
const EXPLORE_LIMIT = 4;
const EXPLORE_CHARACTERS = 420;

function isVisibleImageReference(ref: ResourceReference, visibleImageRoutes: ReadonlySet<string> | undefined): boolean {
  if (!visibleImageRoutes?.size || ref.kind !== 'image' || ref.status !== 'available') {
    return false;
  }
  try {
    return visibleImageRoutes.has(parseResourceUri(ref.uri).route);
  } catch {
    return false;
  }
}

function isEvidenceReference(ref: ResourceReference) {
  if (ref.kind !== 'data' || !ref.uri?.startsWith('docio://')) return false;
  try {
    return isMetaRoute(parseResourceUri(ref.uri).route);
  } catch {
    return false;
  }
}

export function relatedInWindow(
  references: readonly ResourceReference[],
  first: number,
  last: number,
  visibleImageRoutes?: ReadonlySet<string>,
  selected?: (range: { start: number; end: number }) => boolean,
): RelatedResource[] {
  const related = new Map<string, RelatedResource>();
  if (first > last) {
    return [];
  }
  for (const ref of references) {
    if (ref.status === 'available' && !ref.inline && ref.role === undefined && ref.scope !== 'document'
      && ref.lines?.some(range => selected?.(range) ?? rangeInWindow(range, first, last))
      && !isEvidenceReference(ref)
      && !isVisibleImageReference(ref, visibleImageRoutes)
      && !related.has(ref.uri)) {
      related.set(ref.uri, { label: ref.label, kind: ref.kind, uri: ref.uri });
    }
  }
  return [...related.values()];
}

export function renderRelated(
  root: string,
  related: readonly RelatedResource[],
  omitted: number,
): string | undefined {
  if (!related.length && !omitted) {
    return undefined;
  }
  const prefix = root.endsWith('/') ? root : `${root}/`;
  const parts = related.map(({ label, uri }) => {
    const path = uri.startsWith(prefix) ? displayRoute(uri.slice(prefix.length), 'read') : uri;
    return `${quote(label, 60)} ${escapeLine(path)}`;
  });
  if (omitted) {
    parts.push(`+${omitted} more`);
  }
  return `(Related: ${parts.join('; ')})`;
}

export function selectRelated(
  root: string,
  eligible: readonly RelatedResource[],
  characters: number = RELATED_CHARACTERS,
): { related: RelatedResource[]; omitted: number } {
  const cap = Math.min(characters, RELATED_CHARACTERS);
  const related: RelatedResource[] = [];
  for (const item of eligible) {
    if (related.length === RELATED_LIMIT) {
      break;
    }
    const next = [...related, item];
    const rendered = renderRelated(root, next, eligible.length - next.length)!;
    if (codePointLength(rendered) <= cap) {
      related.push(item);
    }
  }
  return { related, omitted: eligible.length - related.length };
}

export function renderExplore(explore: readonly ExploreResource[] | undefined): string | undefined {
  if (!explore?.length) {
    return undefined;
  }
  const parts = explore.map(({ route, summary }) =>
    escapeLine(displayRoute(route)) + (summary ? ` [${escapeLine(truncate(summary, 60))}]` : ''));
  return `(Explore: ${parts.join('; ')})`;
}

export function undisclosedExplore(reading: { route: string; explore?: ExploreResource[] }, seen?: SeenNotice,
  covers?: (start: number, end: number) => boolean, allowLayout = true) {
  const eligible: ExploreResource[] = [];
  for (const { coveredBy, ...item } of reading.explore ?? []) {
    if (!allowLayout && item.route.startsWith('layout/')) continue;
    if (coveredBy?.length && covers && coveredBy.every(span => covers(span.start, span.end))) continue;
    if (seen?.(reading.route, renderExplore([item])!)) continue;
    eligible.push(item);
  }
  const rank = (item: ExploreResource) => item.route.endsWith('issues.txt') ? 1
    : item.route === 'index.txt' || item.route.endsWith('layout/index.txt') ? 2 : 0;
  return eligible.sort((a, b) => rank(a) - rank(b));
}

export function selectExplore(
  eligible: readonly ExploreResource[] | undefined,
  characters: number = EXPLORE_CHARACTERS,
): ExploreResource[] {
  if (!eligible?.length || characters <= 0) {
    return [];
  }
  const cap = Math.min(characters, EXPLORE_CHARACTERS);
  const selected: ExploreResource[] = [];
  for (const item of eligible) {
    if (selected.length === EXPLORE_LIMIT) {
      break;
    }
    const next = [...selected, item];
    const rendered = renderExplore(next)!;
    if (codePointLength(rendered) <= cap) {
      selected.push(item);
    }
  }
  return selected;
}

// Only collapse standalone generated figure references. An exact title or a
// literal URI in the source must survive regardless of visible attachments.
export function compactSeenFigures<T extends ReadingLine>(lines: T[], references: readonly ResourceReference[] | undefined,
  visible: ReadonlySet<string> | undefined, source: SourceDto): T[] {
  if (!visible?.size || !references?.length || !lines.length) return lines;
  const bound = new Map<string, ResourceReference>();
  for (const ref of references) {
    if (!ref.inline || ref.kind !== 'image' || ref.status !== 'available' || !ref.lines?.length) continue;
    try {
      const { mount, version, route } = parseResourceUri(ref.uri);
      if (source.mount !== mount || version !== undefined && source.version !== version || !visible.has(route)) continue;
      const id = /^figures\/(\d+)\/image\.png$/u.exec(route)?.[1];
      if (id) bound.set(id, ref);
    } catch { /* A partial or external reference cannot prove identity. */ }
  }
  if (!bound.size) return lines;
  return lines.map(row => {
    const id = /^\[figure figures\/(\d+)\]$/u.exec(row.text)?.[1];
    return id && bound.get(id)?.lines?.some(span => span.start <= row.number && row.number <= span.end)
      ? { ...row, text: '[figure ' + id + ']' } : row;
  });
}
