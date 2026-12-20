import { cellLabels, cellLocation } from '../view/cell-matches.js';
import type { DocioNavigationValue } from '../read-window-types.js';
import type { FrozenReading } from '../reading-navigation.js';
import { createSearch, searchScopeAlerts, type SearchHit } from '../view/search.js';
import { planNavigation, type NavigationOptions, type NavigationHit, type NavigationScan } from './navigation.js';

import type { SearchMatchKind } from '../view/search-projection.js';
import { matchExcerpt } from './excerpt.js';

const SNIPPET_CHARACTERS = 160;

function kindSuffix(kind: SearchMatchKind): string {
  switch (kind) {
    case 'layout-controls': return 'matched ignoring layout controls';
    case 'dehyphenated': return 'matched dehyphenated';
    case 'ruby-base': return 'matched via ruby base';
    case 'ruby-reading': return 'matched via ruby reading';
    case 'math-symbol': return 'matched formula symbol';
    case 'cell-newline': return 'matched across cell newline';
    default: return '';
  }
}

function formatHitText(base: string, endLine: number | undefined, startLine: number, kind: SearchMatchKind): string {
  const parts: string[] = [];
  if (endLine !== undefined && endLine > startLine) {
    parts.push(`lines ${startLine}-${endLine}`);
  }
  const note = kindSuffix(kind);
  if (note) parts.push(note);
  return parts.length ? `${base} (${parts.join('; ')})` : base;
}

function buildHit(hit: SearchHit): NavigationHit {
  const { number, text: displayText, position, length, endNumber, kind } = hit;
  const labels = cellLabels(hit);
  const render = (characters: number, includeMeta: boolean) => {
    const excerpt = matchExcerpt(displayText, position, length, characters);
    const text = includeMeta ? formatHitText(excerpt, endNumber, number, kind) : excerpt;
    const named = hit.cell && !hit.matches && text.startsWith(hit.cell + '=') && hit.field === 'value'
      && !text.slice(hit.cell.length + 1).includes(' ');
    return labels && !named ? '(' + labels + ') ' + text : text;
  };
  return {
    number, ...cellLocation(hit),
    text: render(SNIPPET_CHARACTERS, true),
    shorter: fits => {
      for (const includeMeta of [true, false]) {
        for (let characters = SNIPPET_CHARACTERS >> 1; characters >= 1; characters >>= 1) {
          const candidate = render(characters, includeMeta);
          if (fits(candidate)) {
            return candidate;
          }
        }
      }
      return undefined;
    },
  };
}

function* excerpts(frozen: FrozenReading, pattern: string, offset: number): NavigationScan {
  for (const hit of createSearch(frozen, pattern)(offset)) {
    yield hit && buildHit(hit);
  }
}

export interface SearchOptions extends NavigationOptions {
  pattern: string;
}

export function planSearch(frozen: FrozenReading, options: SearchOptions): Promise<DocioNavigationValue> {
  const { pattern, offset } = options;
  const scopeAlerts = searchScopeAlerts(frozen, pattern);
  const augmented = scopeAlerts.length ? { ...frozen, alerts: [...frozen.alerts, ...scopeAlerts] } : frozen;
  return planNavigation(augmented, {
    kind: 'docio-search', mode: 'literal', find: pattern,
    hits: excerpts(frozen, pattern, offset),
  }, options);
}
