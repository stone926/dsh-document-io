import { RECALCULATED_WORKBOOK } from './xlsx/workbook-routes.js';

// Both the workbook's numbered legend and the worksheet notice use this
// vocabulary. A recalculated value is distinct from a converted XLS cache.
export const FORMULA_LEGEND_NOTE_CODE = 'WORKBOOK_FORMULA_LEGEND';
export const CACHED_LEGEND = 'Formulas shown as cachedValue{=FORMULA}';
export const RECALCULATED_LEGEND = 'Formulas shown as recalculatedValue{=FORMULA}';

export function formulaLegend({ recalculated, converted, workbook }: {
  recalculated: boolean; converted: boolean; workbook?: boolean;
}): string {
  if (recalculated) return RECALCULATED_LEGEND + ' (Office)';
  const refresh = workbook ? 'Read ' + RECALCULATED_WORKBOOK + 'reading.txt to refresh' : 'Refresh with recalculate=true';
  return CACHED_LEGEND + (converted ? ' (converted XLSX)' : '') + '. ' + refresh;
}

export function delimitedFormulaLegend(recalculated: boolean): string {
  return recalculated
    ? 'Formula fields contain recalculated values when available, otherwise stored expressions'
    : 'Formula fields contain stored expressions, not cached values';
}
