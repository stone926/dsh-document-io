import { sizeBudgetError } from './errors.js';

export function checkedExportBytes(total: number, maximum: number) {
  if (total > maximum) throw sizeBudgetError('Export exceeds its total artifact byte budget', total, maximum, { stage: 'export' });
  return total;
}
