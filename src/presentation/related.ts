import type { RelatedResource } from '../read-window-types.js';
import type { ResourceReference } from '../resource-types.js';
import { rangeInWindow } from '../reading-facts.js';
import { codePointLength, escapeLine, quote } from './escape.js';

const RELATED_LIMIT = 6;
const RELATED_CHARACTERS = 400;

export function relatedInWindow(
  references: readonly ResourceReference[],
  first: number,
  last: number,
): RelatedResource[] {
  const related = new Map<string, RelatedResource>();
  if (first > last) {
    return [];
  }
  for (const ref of references) {
    if (ref.status === 'available' && !ref.inline && ref.role === undefined
      && ref.lines?.some(range => rangeInWindow(range, first, last)) && !related.has(ref.uri)) {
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
  const parts = related.map(({ label, uri }) => {
    const path = uri.startsWith(root) ? uri.slice(root.length) : uri;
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
