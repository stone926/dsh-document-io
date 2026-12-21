import type { SourceDto } from '../resource-types.js';
import { displayRoute, parseResourceUri, resourceUri, VERSION_HISTORY_ROUTE } from '../resource-uri.js';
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
    if (mount !== source.mount) return group.file_path;
    if (version !== undefined ? version !== source.version : source.versionRoot !== undefined) return group.file_path;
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
      return baseHeader(source, groups.length === 1 ? label(groups[0]!) : 'selection', fields);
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
export function deliveredView(text: string) {
  const header = /^\(Base (docio:\/\/[^\s)]+) · ([a-z0-9]+)(?: ([^·\s)]+))?([^\n]*)\)$/mu.exec(text);
  if (!header) return;
  try {
    const { mount, version, route } = parseResourceUri(header[1]!);
    if (header[1] !== resourceUri(mount, '', version) || route !== 'reading.txt') return;
    const address = header[3];
    const grouped = address === 'selection';
    const leaf = !address ? 'reading.txt' : grouped ? undefined : canonicalReading(address);
    if (!grouped && !leaf) return;
    const body = !/ · (?:outline(?: · |$)|(?:literal|regex|search) ")/u.test(header[4]!);
    return { mount, version, body, grouped, route: leaf, root: leaf === 'reading.txt' };
  } catch { return; }
}

export function deliveredRoute(line: string): string | undefined {
  const match = /^\(Source ([^\s)]+)(?: .*)?\)$/u.exec(line);
  return match && canonicalReading(match[1]!) || undefined;
}
