import type { WorkbookIR, WorkbookCell, Rectangle } from '../grid-types.js';
import { DocumentError } from '../errors.js';
import { columnName, parseAddress, parseRange } from '../grid.js';

function commentExtent(range: string | undefined, cells: WorkbookCell[]) {
  if (!range) return range;
  let extent: Rectangle | undefined;
  for (const cell of cells) {
    if (!cell.comments?.length) continue;
    const { row, col } = parseAddress(cell.address);
    extent ??= parseRange(range);
    extent.firstRow = Math.min(extent.firstRow, row);
    extent.lastRow = Math.max(extent.lastRow, row);
    extent.firstCol = Math.min(extent.firstCol, col);
    extent.lastCol = Math.max(extent.lastCol, col);
  }
  if (!extent) return range;
  const first = `${columnName(extent.firstCol)}${extent.firstRow}`, last = `${columnName(extent.lastCol)}${extent.lastRow}`;
  return first === last ? first : `${first}:${last}`;
}

export function mergeFrozenRangeCells(source: readonly WorkbookCell[], calculated: readonly WorkbookCell[]): WorkbookCell[] {
  const cells = new Map(source.map(cell => [cell.address, cell]));
  for (const result of calculated) {
    const original = cells.get(result.address);
    if (original?.kind === 'formula') {
      if (result.recalculated) cells.set(result.address, { ...original, recalculated: result.recalculated });
    } else {
      cells.set(result.address, original?.comments ? { ...result, comments: original.comments } : result);
    }
  }
  return [...cells.values()];
}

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
        const copy = structuredClone(original?.kind === 'formula' ? original : cell);
        if (cell.kind === 'formula') {
          copy.recalculated = { ...structuredClone(cell.cached ?? { status: 'missing' }), origin: 'recalculated-file', freshness: 'at-calculation' };
        }
        if (original?.comments?.length) copy.comments = structuredClone(original.comments);
        else delete copy.comments;
        return copy;
      });
      for (const cell of originals.values()) {
        if (!calculated.has(cell.address) && (cell.kind === 'blank' || cell.comments?.length)) cells.push(structuredClone(cell));
      }
      return { ...structuredClone(next), order: sheet.order, cells, objects: structuredClone(sheet.objects),
        ...(sheet.sourceChartSheet && { sourceChartSheet: true as const }),
        formulaRanges: structuredClone(sheet.formulaRanges ?? next.formulaRanges),
        contentRange: commentExtent(next.contentRange, cells) };
    }),
    coverage: { ...source.coverage, formulaEvaluation: 'office-engine', cacheFreshness: 'source-cache-unverified', resultOrigin: 'recalculated-file' },
  };
}
