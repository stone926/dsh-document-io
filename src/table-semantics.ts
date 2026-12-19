import type { Rectangle, TableCell, TableIR } from './grid-types.js';

export function markdownTableCell(text: string, alreadyFormatted = false): string {
  const normalized = text.replace(/\r\n?/g, '\n').replace(/\t/g, '    ');
  const escaped = alreadyFormatted ? normalized : normalized
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/\\(?=[!"#$%&'()*+,\-./:;<=>?@[\\\]^_`{|}~])/g, '\\\\');
  return escaped.replace(/(\\*)\|/g, (match: string, slashes: string) => alreadyFormatted && slashes.length % 2 ? match : `${slashes}\\|`).replace(/\n/g, '<br>');
}

export function markdownTableRow(cells: readonly string[]): string { return `| ${cells.join(' | ')} |`; }
export function markdownTableSeparator(columns: number): string { return markdownTableRow(Array(columns).fill('---')); }
export const IMAGE_CELL_MARKER = '[image cell]';

export function tableCellText(cell: TableCell): string {
  if (cell.visualOnly && !cell.text.trim()) {
    const routes = [...new Set((cell.imageSources ?? []).map(img => typeof img.route === 'string' ? img.route : '').filter(Boolean))];
    return routes.length ? `[image cell ${routes.join(', ')}]` : IMAGE_CELL_MARKER;
  }
  return cell.text;
}

export function tableHeaderLayout(table: TableIR): 'unknown' | 'none' | 'first-row' | 'other' {
  if (table.cellHeaderPolicy !== 'explicit') return 'unknown';
  const data = table.data ?? table;
  let firstRow = 0;
  for (const cell of data.table_cells ?? data.cells ?? []) {
    if (!cell.headerScope) continue;
    const row = cell.row ?? (cell.start_row_offset_idx ?? -1) + 1;
    if (row !== 1 || cell.headerScope !== 'auto' && cell.headerScope !== 'col') return 'other';
    firstRow++;
  }
  if (!firstRow) return 'none';
  return firstRow === (data.num_cols ?? data.colCount) ? 'first-row' : 'other';
}

export function tableContextRows(headerLayout: ReturnType<typeof tableHeaderLayout>, format: 'pipe' | 'text' | 'records',
  rows: number, merges: readonly Rectangle[],
  cells: ReadonlyMap<string, { row: number; col: number; text: string }>): number {
  // A visual first-row style alone does not establish column headings. Keep
  // the first tiers of grouped labels as context when they cross actual rows.
  let headerRows = format === 'pipe' || headerLayout === 'first-row' ? 1 : 0;
  if (format === 'records' && rows > 2) {
    const groupEnd = merges.reduce((end, area) =>
      area.firstRow === 1 && area.lastRow <= 3 ? Math.max(end, area.lastRow) : end, 1);
    if (groupEnd > 1 && groupEnd < rows) {
      const lowerLabels = new Set<number>();
      for (const cell of cells.values()) {
        if (cell.row === groupEnd && /\p{L}/u.test(cell.text)) lowerLabels.add(cell.col);
      }
      if (lowerLabels.size >= 2 && merges.some(a => {
        if (a.firstRow !== 1 || a.firstCol === a.lastCol) return false;
        let count = 0;
        for (let col = a.firstCol; col <= a.lastCol; col++) if (lowerLabels.has(col) && ++count === 2) return true;
        return false;
      })) headerRows = groupEnd;
    }
  }
  return headerRows;
}

export function annotateTableSemantics(table: TableIR & {
  data: { table_cells: (TableCell & { start_row_offset_idx: number; start_col_offset_idx: number })[] };
}): void {
  const images: NonNullable<TableIR['imageCells']> = [];
  let semanticText = false;
  for (const cell of table.data.table_cells) {
    const text = cell.rawText ??= cell.text === IMAGE_CELL_MARKER ? '' : cell.text;
    const hasText = Boolean(text.trim()), sources = cell.imageSources;
    semanticText ||= hasText;
    cell.visualOnly = Boolean(sources?.length) && !hasText;
    if (sources?.length) {
      images.push({ row: cell.start_row_offset_idx, column: cell.start_col_offset_idx,
        sourceObject: cell.sourceObject, imageSources: sources });
      if (!hasText) cell.text = IMAGE_CELL_MARKER;
    }
  }
  table.imageCells = images;
  table.visualOnly = images.length > 0 && !semanticText;
}
export function publicTableId(table: TableIR, explicit?: string): string {
  if (explicit) return explicit;
  const index = /^#\/tables\/(\d+)$/.exec(table.self_ref ?? '');
  return index ? String(Number(index[1]) + 1) : table.self_ref ?? 'table';
}
export function tableVisualWarnings(table: TableIR): string[] {
  const cells = (table.data ?? table).table_cells ?? (table.data ?? table).cells ?? [];
  const count = table.imageCells?.length ?? cells.filter(cell => cell.visualOnly || cell.imageSources?.length).length;
  if (!count) return [];
  return [`${table.visualOnly ? 'TABLE_VISUAL_ONLY' : 'TABLE_IMAGE_CELLS'}: ${count} image cell(s); image content requires the source image; cell source mappings remain in table data.`];
}

export const TABLE_MARKDOWN_CONTRACT = { format: 'markdown', syntheticHeader: false,
  sourceHeader: true, headerPolicy: 'first-source-row; semantic-header-role-unverified',
  latexEscaping: 'single-backslash-commands; markdown-punctuation-escaped', coordinates: 'table-data-and-source-map' };
export const TABLE_COORDINATE_LEGEND = 'rNcM="text" · rNcM:rPcQ merged · omitted cells empty';
export const TABLE_GRID_CONTRACT = { format: 'records', syntheticHeader: false, sourceHeader: false,
  coordinates: 'table-local rNcM', latexEscaping: 'quoted-record' };
