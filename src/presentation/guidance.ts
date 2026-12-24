import { MIN_RENDER_DPI, MAX_TOOL_RENDER_DPI } from '../config.js';

const PAGES = 'Pages/slides from 1, e.g. "-2,5,8-" or "1-" for all';
const DPI = `${MIN_RENDER_DPI}–${MAX_TOOL_RENDER_DPI} DPI`;
const RANGE_MULTI = "Excel sheets/areas, e.g. 'Q 1'!A1:F20, Sales!B:D, * includes hidden sheets";
const RANGE_SINGLE = "One Excel sheet or area, e.g. 'Q 1'!A1:F20";
const SIDECAR = 'Directory path for files, boolean for directories';

export const SYSTEM_PROMPT_GUIDANCE =
  'Use read (not cat, sed, head, tail, or ad-hoc scripts) to inspect text files and documents, read_image for visuals, and export for converted files. read and read_image are concurrency-safe';

export const READ_TOOL_DESCRIPTION =
  'Read or search text in PDF, DOC/DOCX, XLS/XLSX, PPT/PPTX, EPUB/MOBI/AZW3 and UTF-8 files. Line numbers are local to each resource (groups[line.group] on multi-part views)';

export const NATIVE_READ_TOOL_DESCRIPTION =
  'Read or search text in PDF, DOC/DOCX, XLS/XLSX, PPT/PPTX, EPUB/MOBI/AZW3 and UTF-8 files. Line numbers are local to each resource';

export function readToolDescription(nativeMode = false): string {
  return nativeMode ? NATIVE_READ_TOOL_DESCRIPTION : READ_TOOL_DESCRIPTION;
}

export const READ_PARAMETER_DESCRIPTIONS = Object.freeze({
  file_path: 'Path, file URI or docio:// URI (join relative paths to root / Base)',
  view: 'text (default) or outline',
  content: 'visible (default), hidden (hidden/deleted only), or all',
  pages: PAGES + '. Word uses Office layout. Excludes range',
  range: RANGE_MULTI + '. Excludes pages',
  lines: '1-based per resource, e.g. "-5,8,12-". Bounds matches and context',
  find: 'Case-insensitive text or case-sensitive RE2 (use (?i) to ignore case). normalize joins layout breaks and applies NFKC. value/formula are Excel-only',
  context: 'Lines around each find hit',
  recalculate: 'Recompute Excel formulas for text reads',
  cells: 'Attach typed cells[] on workbook and table lines for programmatic use. Excludes outline',
  resume: 'Pass the complete Next object unchanged (window.next in programs, null at end)',
});

export const NATIVE_READ_PARAMETER_DESCRIPTIONS = Object.freeze({
  ...READ_PARAMETER_DESCRIPTIONS,
  file_path: 'Path, file URI or docio:// URI (join relative paths to Base)',
  resume: 'Pass the complete Next object unchanged',
});

export function readLimitDescription(documentMaxLimit: number): string {
  return `Total lines (1–${documentMaxLimit}). Defaults to a byte budget`;
}

export function imageToolDescription(original: string, nativeMode = false): string {
  return nativeMode
    ? original + ' Also renders pages, figures and Excel areas. Set overview=true to combine multiple pages or areas into one labeled overview image'
    : original + ' Also renders pages, figures and Excel areas. Multi-page calls can combine panels into one labeled overview image';
}

export const IMAGE_PARAMETER_DESCRIPTIONS = Object.freeze({
  file_path: 'Image or document path, or docio:// URI',
  pages: PAGES + '. Includes hidden slides. Excludes range',
  dpi: DPI,
  range: RANGE_MULTI + '. Excludes pages. Large areas may split across images',
  overview: 'Combine multiple selected pages, slides or sheets into one labeled overview image',
});

export const EXPORT_TOOL_DESCRIPTION =
  'Export to a new file or directory. Office conversions cover the whole document';

export const EXPORT_PARAMETER_DESCRIPTIONS = Object.freeze({
  file_path: 'Native/provider path or absolute docio URI',
  format: 'Office to pdf, Word to docx/odt, Excel to xlsx/ods, PowerPoint to pptx/odp. Also extraction, png, original bytes or Word object xml',
  output: 'Matching extension for files, otherwise a directory. Default under .agents/docio/export/',
  pages: PAGES + '. Copies PDF pages with format="pdf". PNG defaults to all within limits. Excludes range',
  range: RANGE_SINGLE + '. Excludes pages',
  dpi: 'PNG only, ' + DPI,
  recalculate: 'Recompute formulas for compatible Excel exports',
  content: 'text/markdown/html/json/csv/tsv only: visible (default), hidden, or all',
  assets: 'text/markdown/html/json only. ' + SIDECAR + '. Default on for non-PDF markdown/html directories',
  evidence: 'Manifest and audit files. ' + SIDECAR + '. Default off',
});
