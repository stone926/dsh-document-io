import { formatOoxmlChartSummary, ooxmlChartData, ooxmlChartTitle, type OoxmlChartData, type OoxmlChartOptions } from '../office/ooxml-charts.js';
import { tableCell, tableRecord } from './pptx-tables.js';
import { paragraphText } from './pptx-text.js';
import type { PptxBox, PptxTable, PptxTableCell } from './pptx-types.js';
import type { XmlNode } from '../word/word-xml.js';

export function chartTitle(root: XmlNode): string {
  return ooxmlChartTitle(root, paragraph => paragraphText(paragraph));
}

export function chartSummary(data: Pick<OoxmlChartData, 'chartTypes' | 'grouping' | 'axes'> | undefined): string {
  return formatOoxmlChartSummary(data);
}

export function chartTable(
  root: XmlNode,
  page: number,
  box: PptxBox | null,
  sourceObject: string,
  options?: OoxmlChartOptions,
): { table: PptxTable; data: OoxmlChartData } | undefined {
  const data = ooxmlChartData(root, options);
  if (!data) return;
  const cells: PptxTableCell[] = [];
  for (let col = 0; col < data.columns.length; col++) {
    cells.push(tableCell(0, col, data.columns[col]!, 1, 1, {
      row_header: false,
      sourceObject: `${sourceObject}/r1c${col + 1}`,
    }));
  }
  for (let row = 0; row < data.rows.length; row++) {
    const values = data.rows[row]!;
    for (let col = 0; col < values.length; col++) {
      cells.push(tableCell(row + 1, col, values[col]!, 1, 1, {
        row_header: col === 0 && data.hasCategoryAxis,
        sourceObject: `${sourceObject}/r${row + 2}c${col + 1}`,
      }));
    }
  }
  const table = tableRecord(page, box, data.rows.length + 1, data.columns.length, cells, sourceObject, {
    reconstruction: { method: 'chart-series-data' }, geometryTrusted: false, valueOrigin: data.valueSource,
  });
  const { analysis, axes, chartTypes, grouping, formulas } = data;
  table.chart = { embedded: true, title: ooxmlChartTitle(root, paragraph => paragraphText(paragraph), options?.resolveFormula),
    analysis, axes, chartTypes, grouping, formulas };
  return { table, data };
}
