import { MIN_RENDER_DPI, MAX_TOOL_RENDER_DPI } from '../config.js';

const PAGES = '1-based pages/slides, e.g. "-2,5,8-" or "1-" for all';
const DPI = `${MIN_RENDER_DPI}–${MAX_TOOL_RENDER_DPI} DPI`;
const SHEET = 'Exact Excel sheet name. Excludes pages';
const RANGE = 'Closed A1 cell/range on sheet';
const SIDECAR = 'New directory path for file output, boolean otherwise';

export const SYSTEM_PROMPT_GUIDANCE =
  'Use read first for PDF and Office files, e.g. read(file_path="report.pdf")';

export const READ_TOOL_DESCRIPTION =
  'Read or search PDF, Word (DOC/DOCX), Excel (XLS/XLSX), PowerPoint (PPT/PPTX), ebooks (EPUB/MOBI/AZW3) and UTF-8 text files';

export const READ_PARAMETER_DESCRIPTIONS = Object.freeze({
  file_path: 'Path, file URI or docio:// URI (root or base + /relative/path)',
  view: `auto (default), text, outline, image or image@200 (${DPI})`,
  pages: PAGES + '. Word uses Office layout. Excludes range',
  range: "Excel sheets or references, e.g. Sales, 'Q 1'!A1:F20, Sales!B:D, Sales!3:5. With find, * includes hidden sheets",
  lines: '1-based per resource, e.g. "-5,8,12-". Bounds matches and context',
  find: 'Literals ignore case. RE2 regex honors case unless (?i). normalize applies NFKC and joins layout breaks. field selects Excel values/formulas or comments/links in Excel, PDF, Word and slides',
  context: 'Lines around matches, e.g. 2 or {"before":2,"after":1}',
  recalculate: 'Recompute Excel formulas for text reads',
  resume: 'Copy only as part of the complete Next object',
});

export function readLimitDescription(documentMaxLimit: number): string {
  return `Total lines (1–${documentMaxLimit}). Defaults to a byte budget`;
}

export function imageToolDescription(original: string, ranges: boolean): string {
  return original + (ranges ? ' Also renders document pages and Excel areas' : ' Also renders document pages');
}

export const IMAGE_PARAMETER_DESCRIPTIONS = Object.freeze({
  pages: PAGES + '. Includes hidden slides',
  dpi: DPI,
  sheet: SHEET + '. Omit range for used area',
  range: RANGE + '. Large areas may split across images',
});

export const EXPORT_TOOL_DESCRIPTION =
  'Export a document or docio resource to a new file or directory. Office conversions cover the whole document';

export const EXPORT_PARAMETER_DESCRIPTIONS = Object.freeze({
  file_path: 'Native/provider path or absolute docio URI',
  format: 'Convert Office to pdf, docx/odt, xlsx/ods or pptx/odp. Extract text/markdown/html/json/csv/tsv (including chart grid.txt). Render png. Save original (document/media) or xml (Word object)',
  output: 'Matching extension for a file, trailing "/" or other path for a directory. Default under .agents/docio/export/',
  pages: PAGES + '. Copies PDF pages with format="pdf". PNG defaults to all within limits',
  sheet: SHEET,
  range: RANGE + ' (sheet required)',
  dpi: 'PNG only, ' + DPI,
  recalculate: 'Recompute formulas for compatible Excel exports',
  assets: 'text/markdown/html/json only. ' + SIDECAR + '. Default on for non-PDF markdown/html directories',
  evidence: 'Manifest and audit files. ' + SIDECAR + '. Default off',
});
