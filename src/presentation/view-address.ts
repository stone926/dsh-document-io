import type { SourceDto } from '../resource-types.js';
import { displayRoute, parseResourceUri, resourceUri, VERSION_HISTORY_ROUTE } from '../resource-uri.js';
import { isDocumentFormat } from '../document-formats.js';
import type { ViewGroup } from '../view/result.js';
import { baseHeader, resourcePart } from './header.js';

export function unitAddress(route: string, part: ViewGroup['part']): string | undefined {
  if (!part) return;
  const address = displayRoute(route);
  return address !== route ? address : undefined;
}

export function viewAddress(source: SourceDto, groups: readonly ViewGroup[]) {
  const part = groups[0]?.part;
  const common = part && !part.range && groups.length > 1 && groups.some(group => group.lines.length)
    && groups.every(group => group.part?.kind === part.kind && group.part.total === part.total && !group.part.range);
  const extent = common && part.total ? part.total + ' ' + part.kind + (part.total === 1 ? '' : 's') : '';
  const label = (group: ViewGroup) => {
    const { route, mount, version } = parseResourceUri(group.file_path);
    if (mount !== source.mount || version !== source.version) return group.file_path;
    return resourcePart({ source, route, part: group.part, lines: group.lines });
  };
  return {
    header(title: string) {
      const fields = title === 'text' ? [] : [title];
      if (extent) fields.push(extent);
      const total = groups.length === 1 && groups[0]!.showExtent && groups[0]!.facts?.unitTotal;
      if (total) fields.push(total + (total === 1 ? ' section' : ' sections'));
      const converted = groups.find(group => group.facts?.converted)?.facts?.converted;
      if (converted && !groups.some(group => group.hints.some(hint => hint.includes('Converted XLSX cache')))) {
        fields.push('via ' + converted.toUpperCase());
      }
      const derived = groups.find(group => group.facts?.converted || group.facts?.recalculated)?.facts;
      return baseHeader(source, groups.length === 1 ? label(groups[0]!) : 'selection', fields, derived);
    },
    common,
    marker(group: ViewGroup) {
      if (groups.length === 1) return;
      const address = label(group);
      return '(Source ' + (address || group.file_path) + ')';
    },
  };
}

function canonicalReading(address: string): string | undefined {
  if (address === VERSION_HISTORY_ROUTE) return address;
  try {
    const parsed = parseResourceUri('docio://reference/' + address);
    if (parsed.mount === 'reference' && !parsed.version) return parsed.route;
  } catch { /* Ignore invalid or truncated locations. */ }
}

// Read only the plugin's unnumbered location line, never document text.
const VIEW_MARKER = /^(?:outline|literal|regex|search)(?: |$)/u;

// The header tail is ` · `-separated segments; its first one carries the
// optional format word followed by the leaf address.
function readingAddress(token: string | undefined): string | undefined {
  if (!token) return undefined;
  return token === VERSION_HISTORY_ROUTE || token === 'selection' || token.startsWith('"')
    || token.includes('\\') || token.includes(':') || /^[a-z0-9]+\/\S*$/u.test(token) ? token : undefined;
}

export function deliveredView(text: string) {
  const header = /^\(Base (docio:\/\/[^\s)]+)(?: · (.*))?\)$/mu.exec(text);
  if (!header) return;
  try {
    const { mount, version, route } = parseResourceUri(header[1]!);
    if (header[1] !== resourceUri(mount, '', version) || route !== 'reading.txt') return;
    const segments = header[2] ? header[2].split(' · ') : [];
    const [first = '', second] = (segments[0] ?? '').split(' ');
    const address = isDocumentFormat(first) ? second || undefined : readingAddress(first);
    const grouped = address === 'selection';
    const leaf = !address ? 'reading.txt' : grouped ? undefined : canonicalReading(address);
    if (!grouped && !leaf) return;
    const body = !segments.some(segment => VIEW_MARKER.test(segment));
    return { mount, version, body, grouped, route: leaf, root: leaf === 'reading.txt' };
  } catch { return; }
}

export function deliveredRoute(line: string): string | undefined {
  const match = /^\(Source ([^\s)]+)(?: .*)?\)$/u.exec(line);
  return match && canonicalReading(match[1]!) || undefined;
}
