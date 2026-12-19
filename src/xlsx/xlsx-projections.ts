import { worksheetObjectNeedsDiagnostic } from '../grid.js';
import type { WorkbookIR, WorksheetIR } from '../grid-types.js';

export function unselectedWorksheet<T extends WorksheetIR>(header: T) {
  return { ...header, expanded: false, coverage: 'not-selected' };
}

export function workbookWarnings(book: WorkbookIR) {
  const source = book.valueOrigin === 'source-file';
  const records = book.sheets;
  const hasFormulas = records.some(sheet => sheet.expanded && sheet.cells?.some(cell => cell.kind === 'formula'));
  const hasUninterpretedObjects = records.some(sheet => (sheet.coverage === 'chartsheet-unresolved')
    || (sheet.expanded && sheet.objects?.some(worksheetObjectNeedsDiagnostic)));
  const warnings: string[] = [];
  if (hasFormulas) {
    warnings.push(source
      ? 'Formula caches are saved results with unverified freshness; no recalculation was performed.'
      : 'Normalized artifact caches have unverified freshness; no explicit recalculation was requested, but import/export may change caches.');
  }
  if (hasUninterpretedObjects) {
    warnings.push('Some workbook objects require visual inspection. Worksheet readings identify affected object types and record available drawing anchors.');
  }
  return warnings;
}

// Share immutable inventory records. Only the selected sheet contributes
// cells or objects to any per-sheet JSON, diagnostic or source map.
export function* worksheetSelections(book: WorkbookIR) {
  const inventory = book.sheets.map(({ name, state, sheetId, order, type, sourceChartSheet }) =>
    unselectedWorksheet({ name, state, ...(sheetId && { sheetId }), order, type, ...(sourceChartSheet && type !== 'chartsheet' && { sourceChartSheet }) }));
  for (const [i, sheet] of book.sheets.entries()) {
    if (!sheet.expanded) continue;
    const sheets: WorksheetIR[] = inventory.slice();
    sheets[i] = sheet;
    const selection = { sheet: sheet.name };
    yield { ...book, selection, sheets };
  }
}
