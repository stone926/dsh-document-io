import { projectTable } from '../grid.js';
import type { GridOptions, TableIR, TableCell } from '../grid-types.js';
import { gridCoverageAlert } from '../reading-semantics.js';
import type { TextResource } from '../resource-types.js';

interface Series extends Partial<NonNullable<TableIR['chart']>> {
  columns: string[];
  rows: string[][];
  valueSource?: string;
}

function isSeries(raw: unknown): raw is Series {
  const series = raw as Partial<Series> | null;
  const columns = series?.columns;
  return Array.isArray(columns) && columns.length > 0 && columns.every(name => typeof name === 'string')
    && Array.isArray(series?.rows) && series.rows.length > 0 && series.rows.every(row =>
      Array.isArray(row) && row.length <= columns.length && row.every(value => typeof value === 'string'));
}

// A chart's series are already formatted by the OOXML parser. Keep the full
// strings here, including fields that were shortened or escaped for display.
function chartTableData(raw: unknown, source: string): TableIR | undefined {
  if (!isSeries(raw)) return;
  const cells: TableCell[] = [];
  for (const [row, fields] of [raw.columns, ...raw.rows].entries()) {
    for (const [col, text] of fields.entries()) {
      cells.push({ row: row + 1, col: col + 1, text, headerScope: row === 0 ? 'col' : undefined });
    }
  }
  return { data: { num_rows: raw.rows.length + 1, num_cols: raw.columns.length, table_cells: cells },
    chart: { axes: raw.axes, analysis: raw.analysis, chartTypes: raw.chartTypes ?? [], grouping: raw.grouping, formulas: raw.formulas },
    sourceObject: source, reconstruction: { method: 'chart-series-data' },
    cellHeaderPolicy: 'explicit', valueOrigin: raw.valueSource };
}

export function chartGrid(raw: unknown, source: string, options: GridOptions): TextResource | undefined {
  const table = chartTableData(raw, source);
  if (!table) return;
  const grid = projectTable(table, options);
  const lastHeader = grid.tableRows.filter(row => row.row === 1).at(-1)?.line ?? 1;
  const tableContexts = [{ startLine: 1, endLine: grid.lines.length, header: { startLine: 1, endLine: lastHeader } }];
  return { type: 'text', representation: 'table-cell-records', selection: source, lines: grid.lines, blocks: grid.index.blocks,
    tableFormat: grid.format, tableContexts, raw: table, references: [], alerts: grid.warnings.map(gridCoverageAlert),
    processedUnits: 1, totalUnits: 1, sealed: true };
}
