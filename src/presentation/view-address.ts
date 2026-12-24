import { isEbook, isPresentation, isWorkbook } from '../document-formats.js';
import type { SourceDto } from '../resource-types.js';
import type { ReadingNote } from '../read-window-types.js';
import { displayRoute, parseResourceUri } from '../resource-uri.js';
import type { ViewGroup } from '../view/result.js';
import { conversionField } from './disclosed.js';
import { baseHeader, hasConvertedFormulaNote, resourcePart } from './header.js';

function rootUnitLabel(format: string, total: number): string | undefined {
  const unit = format === 'pdf' ? 'page'
    : isWorkbook(format) ? 'sheet'
    : isEbook(format) ? 'section'
    : isPresentation(format) ? 'slide'
    : undefined;
  return unit ? `${total} ${unit}${total === 1 ? '' : 's'}` : undefined;
}

export function unitAddress(route: string, part: ViewGroup['part']): string | undefined {
  if (!part) return;
  const address = displayRoute(route);
  return address !== route ? address : undefined;
}

export function viewAddress(source: SourceDto, groups: readonly ViewGroup[], notes: readonly ReadingNote[] = []) {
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
      if (total) {
        const unit = rootUnitLabel(source.format, total);
        if (unit) fields.push(unit);
      }
      const converted = groups.find(group => group.facts?.converted)?.facts?.converted;
      if (converted && !hasConvertedFormulaNote(notes)) {
        fields.push(conversionField(converted));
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
