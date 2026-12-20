import type { TableIR } from '../grid-types.js';
import { counted } from './shape-labels.js';

export interface OutlineLabel { name: string; position: string; address?: string }

export function outlineReading(marks: readonly OutlineLabel[]) {
  const grouped = new Map<string, string[]>();
  for (const { name, position, address } of marks) {
    const locations = grouped.get(name) ?? [];
    locations.push(address ?? position);
    grouped.set(name, locations);
  }
  return Array.from(grouped, ([name, locations]) =>
    name + ' (' + counted(locations).join(', ') + ')');
}

export function tableOutlines(table: TableIR) {
  const marks = table.visualOverlays?.filter(s => s.outline)
    .sort((a, b) => a.bounds[1] - b.bounds[1] || a.bounds[0] - b.bounds[0]).map(s => s.outline!) ?? [];
  if (!marks.length) return [];
  const groups = outlineReading(marks);
  return ['[overlay · ' + groups.join(' · ') + ']'];
}
