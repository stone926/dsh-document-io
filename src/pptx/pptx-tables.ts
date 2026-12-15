import { A, R, child, children, descendants, get, isXml, qattr, xmlInteger } from './pptx-xml.js';
import { joinedParagraphs, SCRIPT_READING_TOKENS } from './pptx-text.js';
import { pptxProvenance } from './pptx-types.js';
import type { PptxBox, PptxTable, PptxTableCell } from './pptx-types.js';
import { annotateTableSemantics } from '../table-semantics.js';
import type { XmlNode } from '../word/word-xml.js';
import type { XlsxRelationship } from '../xlsx/xlsx-opc.js';

export function tableCellReading(text: string): Pick<PptxTableCell, 'text' | 'rawText' | 'readingAtoms'> {
  const readingAtoms = Array.from(text.matchAll(SCRIPT_READING_TOKENS), match => ({ start: match.index!, end: match.index! + match[0].length }));
  return { text, rawText: text, ...(readingAtoms.length && { readingAtoms }) };
}

export function tableCell(row: number, column: number, text: string, rowSpan = 1, colSpan = 1,
  facts: Partial<PptxTableCell> = {}): PptxTableCell {
  return { row_span: rowSpan, col_span: colSpan, start_row_offset_idx: row, end_row_offset_idx: row + rowSpan,
    start_col_offset_idx: column, end_col_offset_idx: column + colSpan, ...tableCellReading(text),
    column_header: row === 0, row_header: false, row_section: false, ...facts };
}

export function tableRecord(page: number, box: PptxBox | null, rows: number, columns: number, cells: PptxTableCell[], source: string,
  facts: Partial<PptxTable> = {}): PptxTable {
  const table: PptxTable = { label: 'table', content_layer: 'body', prov: [pptxProvenance(page, box)],
    data: { num_rows: rows, num_cols: columns, table_cells: cells }, sourceObject: source, ...facts };
  annotateTableSemantics(table);
  return table;
}

export function isTableFormula(text: string): boolean {
  return text.startsWith('$') && text.endsWith('$');
}

function cellImages(cell: XmlNode, relationships: ReadonlyMap<string, XlsxRelationship>): Record<string, unknown>[] {
  const images = [];
  for (const blip of descendants(cell, A, 'blip')) {
    const relId = qattr(blip, R, 'embed') || qattr(blip, R, 'link');
    const relation = relId ? relationships.get(relId) : undefined;
    images.push({ relationshipId: relId ?? null, ...(relation && { part: relation.part ?? relation.target, external: relation.external }) });
  }
  return images;
}

function isSpanned(source: XmlNode): boolean {
  return ['hMerge', 'vMerge'].some(key => ['1', 'true'].includes(get(source, key) ?? ''));
}

export function nativeTable(element: XmlNode, page: number, box: PptxBox | null, source: string, geometryTrusted: boolean,
  relationships: ReadonlyMap<string, XlsxRelationship> = new Map(), slideNumber?: number): PptxTable {
  const data = child(child(element, A, 'graphic'), A, 'graphicData');
  const native = isXml(element, A, 'tbl') ? element : child(data, A, 'tbl');
  const tblPr = child(native, A, 'tblPr');
  const firstRowAttr = get(tblPr, 'firstRow');
  const hasFirstRowStyle = firstRowAttr === '1' || firstRowAttr === 'true';
  const cols = children(child(native, A, 'tblGrid'), A, 'gridCol'), rows = children(native, A, 'tr');
  const cells: PptxTableCell[] = [];
  for (const [row, record] of rows.entries()) {
    const rowCells = children(record, A, 'tc');
    for (const [column, sourceCell] of rowCells.entries()) {
      if (column >= cols.length) break;
      if (isSpanned(sourceCell)) continue;
      const text = joinedParagraphs(child(sourceCell, A, 'txBody'), slideNumber);
      const sourceObject = `${source}/r${row + 1}c${column + 1}`;
      const imageSources = cellImages(sourceCell, relationships);
      const rowSpan = xmlInteger(get(sourceCell, 'rowSpan')) ?? 1, colSpan = xmlInteger(get(sourceCell, 'gridSpan')) ?? 1;
      cells.push(tableCell(row, column, text, rowSpan, colSpan, { sourceObject,
        column_header: (hasFirstRowStyle || !tblPr) && row === 0,
        ...(text && { associationConfidence: 'native-cell' }), ...(isTableFormula(text) && { formulaSource: sourceObject }),
        ...(imageSources.length > 0 && { imageSources }) }));
    }
  }
  return tableRecord(page, box, rows.length, cols.length, cells, source, {
    columnWidths: cols.map(column => xmlInteger(get(column, 'w')) ?? 0),
    rowHeights: rows.map(row => xmlInteger(get(row, 'h')) ?? 0), geometryTrusted,
    ...(hasFirstRowStyle && { firstRowStyle: true }),
    ...(tblPr && !hasFirstRowStyle && { cellHeaderPolicy: 'explicit' }),
  });
}
