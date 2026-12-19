export const FORMULA_LEGEND_NOTE_CODE = 'WORKBOOK_FORMULA_LEGEND';
export const FORMULA_ORIGIN_NOTE_CODE = 'WORKBOOK_FORMULA_ORIGIN';
export const CACHED_LEGEND = 'cachedValue{=FORMULA}';
export const RECALCULATED_LEGEND = 'recalculatedValue{=FORMULA}';

type FormulaSource = { recalculated: boolean; converted: boolean };

export function formulaOrigin({ recalculated, converted }: FormulaSource): string {
  return recalculated ? 'Office recalculation' : (converted ? 'Converted XLSX cache' : 'Saved cache') + ' · freshness unverified';
}

export function formulaLegend(source: FormulaSource): string {
  return formulaOrigin(source) + ' · ' + (source.recalculated ? RECALCULATED_LEGEND : CACHED_LEGEND);
}

export function delimitedFormulaLegend(recalculated: boolean): string {
  return recalculated
    ? 'Formula fields contain recalculated values when available, otherwise stored expressions'
    : 'Formula fields contain stored expressions, not cached values';
}
