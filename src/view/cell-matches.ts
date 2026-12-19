import { SEARCH_FIELDS, type SearchField } from './find.js';

export interface CellMatch {
  cell: string;
  field: SearchField;
}

export interface CellLocation extends Partial<CellMatch> {
  matches?: CellMatch[];
}

export const cellMatchKey = (cell: string, field: SearchField) => cell + ':' + field;

export function cellLocation({ cell, field, matches }: CellLocation): CellLocation {
  return cell && field ? { cell, field, ...(matches && { matches }) } : {};
}

export function validCellLocation(line: CellLocation & { role: string }): boolean {
  const { cell, field, matches } = line;
  if (cell === undefined && field === undefined && matches === undefined) return true;
  const valid = (item: CellLocation) => /^[A-Z]{1,3}[1-9]\d*$/u.test(item.cell ?? '')
    && item.field !== undefined && SEARCH_FIELDS.includes(item.field);
  if (line.role !== 'hit' || !valid(line)) return false;
  if (matches === undefined) return true;
  return matches.length >= 2 && matches.every(valid) && matches[0]!.cell === cell && matches[0]!.field === field
    && new Set(matches.map(m => cellMatchKey(m.cell, m.field))).size === matches.length;
}

export function cellLabels(line: CellLocation, field?: string): string {
  if (!line.cell) return '';
  return (line.matches ?? [line]).map(m => m.cell + (field === m.field ? '' : ' ' + m.field)).join(', ');
}
