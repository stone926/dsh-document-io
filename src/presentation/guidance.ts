import { MIN_RENDER_DPI, MAX_TOOL_RENDER_DPI } from '../config.js';

const PAGES = '1-based pages/slides, e.g. "-2,5,8-" or "1-" for all';
const DPI = `${MIN_RENDER_DPI}–${MAX_TOOL_RENDER_DPI} DPI`;
const RANGE_MULTI = "Excel sheets or areas, e.g. Sales, 'Q 1'!A1:F20, Sales!B:D, Sales!3:5, or * for all sheets including hidden";
const RANGE_SINGLE = "Single Excel sheet or area, e.g. Sales, 'Q 1'!A1:F20, Sales!B:D, Sales!3:5";
const SIDECAR = 'New directory path for file output, boolean otherwise';

export const SYSTEM_PROMPT_GUIDANCE =
  'Use read for text, structure and search in PDF, Office and ebook files (for long files, start with view="outline" or find, then narrow with pages, range or lines). '
  + 'Use read_image to inspect rendered pages, charts, scans, figures or Excel areas. '
  + 'Use export to convert formats or save files to disk.';

export const READ_TOOL_DESCRIPTION =
  'Read or search text in PDF, Word (DOC/DOCX), Excel (XLS/XLSX), PowerPoint (PPT/PPTX), ebooks (EPUB/MOBI/AZW3) and UTF-8 text files. Results use lines with source-local numbers';

export const READ_PARAMETER_DESCRIPTIONS = Object.freeze({
  file_path: 'Path, file URI or docio:// URI (root or base + /relative/path)',
  view: 'text (default) or outline',
  content: 'visible (default, clean text), hidden (hidden/deleted items only), or all (visible and hidden inline)',
  pages: PAGES + '. Word uses Office layout. Excludes range',
  range: RANGE_MULTI + '. Excludes pages',
  lines: '1-based per resource, e.g. "-5,8,12-". Bounds matches and context',
  find: 'Literals ignore case. RE2 regex honors case unless (?i). normalize applies NFKC and joins layout breaks. field selects Excel values/formulas or comments/links in Excel, PDF, Word and slides',
  context: 'Matching context lines before and after each hit (requires find)',
  recalculate: 'Recompute Excel formulas for text reads',
  resume: 'Pass the complete Next object unchanged (window.next in programs, null at end)',
});

export function readLimitDescription(documentMaxLimit: number): string {
  return `Total lines (1–${documentMaxLimit}). Defaults to a byte budget`;
}

export function imageToolDescription(original: string): string {
  return original + ' Also renders document pages, figures and Excel areas. In programs multiple images form one labeled overview; request one page or small area for detail';
}

export const IMAGE_PARAMETER_DESCRIPTIONS = Object.freeze({
  pages: PAGES + '. Includes hidden slides. Excludes range',
  dpi: DPI,
  range: RANGE_MULTI + '. Excludes pages. Large areas may split across images',
});

export const EXPORT_TOOL_DESCRIPTION =
  'Export a document or docio resource to a new file or directory. Office conversions cover the whole document';

export const EXPORT_PARAMETER_DESCRIPTIONS = Object.freeze({
  file_path: 'Native/provider path or absolute docio URI',
  format: 'Convert Office to pdf, docx/odt, xlsx/ods or pptx/odp. Extract text/markdown/html/json/csv/tsv (including chart grid.txt). Render png. Save original (document/media) or xml (Word object)',
  output: 'Matching extension for a file, trailing "/" or other path for a directory. Default under .agents/docio/export/',
  pages: PAGES + '. Copies PDF pages with format="pdf". PNG defaults to all within limits. Excludes range',
  range: RANGE_SINGLE + '. Excludes pages',
  dpi: 'PNG only, ' + DPI,
  recalculate: 'Recompute formulas for compatible Excel exports',
  content: 'text/markdown/html/json/csv/tsv only: visible (default), hidden, or all',
  assets: 'text/markdown/html/json only. ' + SIDECAR + '. Default on for non-PDF markdown/html directories',
  evidence: 'Manifest and audit files. ' + SIDECAR + '. Default off',
});
