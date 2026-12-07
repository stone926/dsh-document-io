import { escapeHtml } from './resource-projection-utils.js';
import type { TableIR } from './grid-types.js';
import { markdownTableCell, markdownTableRow, markdownTableSeparator, tableCellText, tableHeaderLayout } from './table-semantics.js';

export function renderPlainHtmlDocument(text: string, title = 'Document export'): string {
  return `<!doctype html>\n<html><head><meta charset="utf-8"><title>${escapeHtml(title)}</title></head><body>\n<pre>${escapeHtml(text)}</pre>\n</body></html>\n`;
}

export function renderFencedTextMarkdown(text: string): string {
  let fenceLength = 3;
  for (const match of text.matchAll(/`+/g)) fenceLength = Math.max(fenceLength, match[0].length + 1);
  const fence = '`'.repeat(fenceLength);
  const body = text.endsWith('\n') ? text : `${text}\n`;
  return `${fence}text\n${body}${fence}\n`;
}

function escapeHtmlText(value: string): string {
  return value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
}

const PORTABLE_MD_PRESERVE = /\$\$[\s\S]*?\$\$|\$(?!\s)(?:\\.|[^$\\])+(?<!\s)\$|(?<!\\)<(?:\/?(?:sub|sup|strong|em|u)|\/span|span (?:style="color:red"|data-pdf-encoding="unverified"))>/gu;
const PORTABLE_TABLE_MD_PRESERVE = /\$\$[\s\S]*?\$\$|\$(?!\s)(?:\\.|[^$\\])+(?<!\s)\$|(?<!\\)<(?:\/?(?:sub|sup|strong|em|u)|\/span|span (?:style="color:red"|data-pdf-encoding="unverified")|br)>/gu;

function escapePortableMarkdownLine(line: string): string {
  const quote = /^([ ]{0,3}(?:>[ ]?)+)(.*)$/u.exec(line);
  const prefix = quote ? quote[1]! : '';
  const body = quote ? quote[2]! : line;
  const pattern = !prefix && /^\|.*\|$/u.test(body.trim()) ? PORTABLE_TABLE_MD_PRESERVE : PORTABLE_MD_PRESERVE;
  let out = '';
  let last = 0;
  for (const match of body.matchAll(pattern)) {
    const index = match.index ?? 0;
    if (index > last) out += escapeHtmlText(body.slice(last, index));
    out += match[0];
    last = index + match[0].length;
  }
  if (last < body.length) out += escapeHtmlText(body.slice(last));
  return prefix + out;
}

export function escapePortableMarkdown(value: unknown): string {
  return String(value).split('\n').map(escapePortableMarkdownLine).join('\n');
}

export function canRenderTableAsMarkdown(table: TableIR): boolean {
  const data = table.data ?? table;
  const rows = data.num_rows ?? 0;
  const cols = data.num_cols ?? 0;
  const cells = data.table_cells ?? data.cells ?? [];
  if (rows <= 0 || cols <= 0 || cols > 256 || !cells.length) return false;
  const layout = tableHeaderLayout(table);
  if (layout === 'none' || layout === 'other') return false;
  const seen = new Set<string>();
  for (const cell of cells) {
    const row = cell.start_row_offset_idx;
    const col = cell.start_col_offset_idx;
    if (typeof row !== 'number' || typeof col !== 'number' || row < 0 || row >= rows || col < 0 || col >= cols) return false;
    if ((cell.row_span ?? 1) > 1 || (cell.col_span ?? 1) > 1) return false;
    const parts = (cell as typeof cell & { contentParts?: ({ text: string } | { table: string })[] }).contentParts;
    if (parts?.some(part => 'table' in part)) return false;
    const key = `${row}:${col}`;
    if (seen.has(key)) return false;
    seen.add(key);
  }
  return true;
}

export function tableMarkdown(table: TableIR): string {
  const data = table.data ?? table;
  const rows = data.num_rows ?? 0;
  const cols = data.num_cols ?? 0;
  const cells = data.table_cells ?? data.cells ?? [];
  const grid = Array.from({ length: rows }, () => Array<string>(cols).fill(''));
  for (const cell of cells) {
    const r = cell.start_row_offset_idx!;
    const c = cell.start_col_offset_idx!;
    grid[r]![c] = markdownTableCell(tableCellText(cell));
  }
  const lines: string[] = [];
  for (let r = 0; r < rows; r++) {
    lines.push(markdownTableRow(grid[r]!));
    if (r === 0) lines.push(markdownTableSeparator(cols));
  }
  return lines.join('\n');
}
