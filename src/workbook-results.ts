import type { WorkbookIR, WorkbookCell } from './grid-types.js';
import { DocumentError } from './errors.js';

export function mergeRecalculatedWorkbook(source: WorkbookIR, output: WorkbookIR, metadata: Record<string, unknown>): WorkbookIR {
  const invalid = (): never => { throw new DocumentError('DOCUMENT_INVALID_OUTPUT', 'Recalculated workbook cannot be mapped to the source worksheets and formulas.', { stage: 'recalculate', reason: 'workbook-mapping-changed' }); };
  const sheets = new Map(output.sheets.map(sheet => [sheet.name, sheet]));
  if (sheets.size !== output.sheets.length || source.sheets.length !== output.sheets.length || source.dateSystem !== output.dateSystem) invalid();
  return { ...source, valueOrigin: 'recalculated-file', recalculation: { ...metadata, engineCalculationSettings: output.calculationSettings },
    formulaPolicy: 'source expressions with Office-recalculated results; original saved caches retained separately',
    sheets: source.sheets.map(sheet => {
      const next = sheets.get(sheet.name);
      if (!next || sheet.expanded !== next.expanded) return invalid();
      if (!sheet.expanded) return structuredClone(sheet);
      const originals = new Map((sheet.cells ?? []).map(cell => [cell.address, cell]));
      const calculated = new Map((next.cells ?? []).map(cell => [cell.address, cell]));
      if (calculated.size !== (next.cells ?? []).length) invalid();
      for (const cell of originals.values()) if (cell.kind === 'formula' && calculated.get(cell.address)?.kind !== 'formula') invalid();
      const cells: WorkbookCell[] = (next.cells ?? []).map(cell => {
        const original = originals.get(cell.address);
        if (cell.kind !== 'formula') return structuredClone(cell);
        const result = { ...structuredClone(cell.cached ?? { status: 'missing' }), origin: 'recalculated-file', freshness: 'at-calculation' };
        if (original?.kind === 'formula') return { ...structuredClone(original), recalculated: result };
        return { ...structuredClone(cell), recalculated: result };
      });
      for (const cell of originals.values()) if (!calculated.has(cell.address) && cell.kind === 'blank') cells.push(structuredClone(cell));
      return { ...structuredClone(next), order: sheet.order, cells };
    }),
    coverage: { ...source.coverage, formulaEvaluation: 'office-engine', cacheFreshness: 'source-cache-unverified', resultOrigin: 'recalculated-file' },
  };
}
