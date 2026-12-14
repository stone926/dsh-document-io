import type { SourceDto } from '../resource-types.js';
import { isResourceRoute, parseResourceUri, resourceUri, VERSION_HISTORY_ROUTE } from '../resource-uri.js';
import type { ViewGroup } from '../view/result.js';
import { resourcePart } from './header.js';

// These two exact containers resolve to their reading.txt leaf. Keep the
// address independent of any marker that happens to appear in the body.
const PAGE_CONTAINER = /^(?:pages|slides)\/[1-9]\d*$/u;
export function unitAddress(route: string, part: ViewGroup['part']): string | undefined {
  if (!part || part.range || (part.kind !== 'page' && part.kind !== 'slide')) return;
  const container = part.kind + 's/' + part.index;
  if (route === container + '/reading.txt' && PAGE_CONTAINER.test(container)) return container;
  return;
}

// The header names either the reading itself or the base for explicit leaves.
// Keep these distinct so a filtered-out Source line cannot credit the root.
export function viewAddress(source: SourceDto, groups: readonly ViewGroup[]) {
  const base = resourceUri(source.mount, '', source.version);
  const root = groups.length === 1 && groups[0]!.file_path === base + '/reading.txt';
  const part = groups[0]?.part;
  const common = part && (part.kind === 'page' || part.kind === 'slide') && groups.length > 1
    && groups.some(group => group.lines.length)
    && groups.every(group => group.part?.kind === part.kind && group.part.total === part.total);
  const extent = common && part.total ? ', ' + part.total + ' ' + part.kind + (part.total === 1 ? '' : 's') : '';
  return {
    header: extent + (root ? '; root ' : '; base ') + base,
    common,
    marker(group: ViewGroup) {
      if (root) return undefined;
      if (common && group.file_path.startsWith(base + '/')) {
        const short = unitAddress(group.file_path.slice(base.length + 1), group.part);
        if (short) return '(Source ' + short + ')';
      }
      const { route } = parseResourceUri(group.file_path);
      const address = route === VERSION_HISTORY_ROUTE ? group.file_path : route;
      const label = common ? undefined : resourcePart({ source, route, part: group.part });
      return '(Source ' + address + (label && label !== address ? ', ' + label : '') + ')';
    },
  };
}

const HEADER = /^\([a-z0-9]+ (text|outline|literal|regex)\b.* view(?:, \d+ (?:pages?|slides?))?; (root|base) (docio:\/\/[^\s)]+)\)$/mu;

export function deliveredView(text: string) {
  const match = HEADER.exec(text);
  if (!match) return;
  try {
    const { mount, version, route, rootUri } = parseResourceUri(match[3]!);
    if (!version || rootUri !== match[3] || route !== 'reading.txt') return;
    return { mount, version, body: match[1] === 'text', root: match[2] === 'root' };
  } catch {
    return;
  }
}

export function deliveredRoute(line: string): string | undefined {
  const route = /^\(Source ([^,\s)]+)(?:, .*)?\)$/u.exec(line)?.[1];
  if (route && PAGE_CONTAINER.test(route)) return route + '/reading.txt';
  return route && isResourceRoute(route) && route !== VERSION_HISTORY_ROUTE ? route : undefined;
}
