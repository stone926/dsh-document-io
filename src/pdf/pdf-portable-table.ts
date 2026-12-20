import type { TableCell } from '../grid-types.js';
import { tableHtml } from '../portable-text.js';
import { escapeHtml } from '../resource-projection-utils.js';
import { escapePdfControls } from './pdf-native-diagnostics.js';
import { pdfTableCellProjector, pdfTableValues, renderPdfTableRow, type PdfTableRow } from './pdf-native-ruled-table.js';
import { pdfReadingReplacements, type PdfPuaAudit } from './pdf-native-pua.js';
import type { PdfGlyphReading } from './pdf-native-glyph-readings.js';

interface TableMapping extends PdfTableRow {
  puaMappings?: PdfPuaAudit['mappings'];
  glyphReadings?: PdfGlyphReading[];
}

// The native table has geometry but no heading roles. Preserve the
// original span grid in both formats, including empty and merged cells.
export function portablePdfTable(rows: { text: string; map: unknown }[], source: string, lines: string[], offsets: number[]) {
  const cells: TableCell[] = [], notes: string[] = [];
  let count = 0, cols = 0;
  for (const entry of rows) {
    const row = entry.map as TableMapping;
    if (!Array.isArray(row.cells) || !row.cells.length || cols && row.cells.length !== cols) return;
    cols = row.cells.length;
    const empty = row.emptyRowsBefore ?? 0;
    if (!Number.isSafeInteger(empty) || empty < 0 || empty > 254 || count + empty > 255) return;
    for (let i = 0; i < empty; i++) {
      for (let col = 0; col < cols; col++) cells.push({ text: '', start_row_offset_idx: count,
        start_col_offset_idx: col, col_span: 1, row_span: 1 });
      count++;
    }
    const project = pdfTableCellProjector(offsets, pdfReadingReplacements(source, { mappings: row.puaMappings ?? [] }, row.glyphReadings));
    if (renderPdfTableRow(row, lines, project) !== entry.text) return;
    for (const { index, columns, rows, segments } of pdfTableValues(row, lines, project)) {
      const text = segments.map(s => (s.newLine ? '\n' : '') + escapePdfControls(s.text)).join('');
      cells.push({ text, start_row_offset_idx: count, start_col_offset_idx: index, row_span: rows, col_span: columns });
    }
    count++;
    if (row.aside) {
      const [line, start, end] = row.aside.span;
      const note = project(lines[line - 1]!.slice(start, end), row.aside.span);
      notes.push('[right of row ' + count + '] ' + escapeHtml(escapePdfControls(note)));
    }
  }
  const table = tableHtml({ num_rows: count, num_cols: cols, table_cells: cells, cellHeaderPolicy: 'explicit' });
  return { table, notes };
}
