import type { TableCell, TableIR } from './grid-types.js';

export function markdownTableCell(text: string, alreadyFormatted = false): string {
  const normalized = text.replace(/\r\n?/g, '\n').replace(/\t/g, '    ');
  const escaped = alreadyFormatted ? normalized : normalized
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/\\(?=[!"#$%&'()*+,\-./:;<=>?@[\\\]^_`{|}~])/g, '\\\\');
  return escaped.replace(/(\\*)\|/g, (match: string, slashes: string) => alreadyFormatted && slashes.length % 2 ? match : `${slashes}\\|`).replace(/\n/g, '<br>');
}

export function markdownTableRow(cells: readonly string[]): string { return `| ${cells.join(' | ')} |`; }
export function markdownTableSeparator(columns: number): string { return markdownTableRow(Array(columns).fill('---')); }
export function tableCellText(cell: TableCell): string { return cell.visualOnly && !cell.text.trim() ? '[image cell]' : cell.text; }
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
export const TABLE_GRID_CONTRACT = { format: 'records', syntheticHeader: false, sourceHeader: false,
  coordinates: 'table-local rNcM', latexEscaping: 'quoted-record' };
