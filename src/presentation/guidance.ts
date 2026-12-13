const PAGES = '1-based pages or slides, e.g. "-2,5,8-" or "1-" for all';

export const SYSTEM_PROMPT_GUIDANCE =
  'Inspect files with read first. Pass PDFs and Office files directly, e.g. read(file_path="report.pdf"). No prior text extraction needed';

export const READ_TOOL_DESCRIPTION =
  'Read or search PDF, Word (DOC/DOCX), Excel (XLS/XLSX), PowerPoint (PPT/PPTX), ebooks (EPUB/MOBI/AZW3) and UTF-8 text files';

export const READ_PARAMETER_DESCRIPTIONS = Object.freeze({
  file_path: 'Original path, file URI or docio:// URI (root or base + /relative/path)',
  view: 'auto (default), text, outline, image or image@200 (24–600 DPI)',
  pages: PAGES + '. Word uses Office layout. Excludes range',
  range: "Excel sheet or A1 reference, e.g. Sales, 'Q 1'!A1:F20, Sales!B:D, Sales!3:5. Lists allowed. With find, * searches every sheet including hidden sheets",
  lines: '1-based per resource, e.g. "-5,8,12-". Also bounds matches and context',
  find: 'Literals ignore case. RE2 regex is case-sensitive unless prefixed with (?i). normalize enables NFKC and layout joins. field selects Excel values, formulas, comments or links. PDF, Word and slides expose comment and link records',
  context: 'Lines around each match, e.g. 2 for both sides or {"before":2,"after":1}',
  recalculate: 'Recompute Excel formulas for a text read',
  resume: 'Only when returned in Next. Copy the entire Next object',
});

export function readLimitDescription(documentMaxLimit: number): string {
  return `Max lines across results (1–${documentMaxLimit}). Defaults to a byte budget`;
}

export function imageToolDescription(original: string, _ranges: boolean): string {
  return original + ' For documents, renders pages or workbook areas. Set dpi for resolution';
}

export interface ImageParameterDescriptions {
  pages: string;
  dpi: string;
  sheet: string;
  range: string;
}

export const IMAGE_PARAMETER_DESCRIPTIONS: Readonly<ImageParameterDescriptions> = Object.freeze({
  pages: PAGES + '. Includes hidden slides. Excludes sheet/range',
  dpi: 'Render resolution, 24-600 DPI',
  sheet: 'XLSX/XLS exact worksheet name; omit range for used area. Excludes pages',
  range: 'XLSX/XLS closed A1 cell/range on sheet; large ranges may split into multiple images',
});

export const EXPORT_TOOL_DESCRIPTION =
  'Export a document or docio resource to a new file or directory (target must not already exist). '
  + 'Office conversions export the whole document. Use format="pdf" with pages to copy selected PDF pages';

export interface ExportParameterDescriptions {
  file_path: string;
  format: string;
  output: string;
  pages: string;
  sheet: string;
  range: string;
  dpi: string;
  recalculate: string;
  assets: string;
  evidence: string;
}

export const EXPORT_PARAMETER_DESCRIPTIONS: Readonly<ExportParameterDescriptions> = Object.freeze({
  file_path: 'Native/provider path or an absolute docio resource URI',
  format: 'Convert: pdf/docx/odt (Word), pdf/xlsx/ods (Excel), pdf/pptx/odp (PowerPoint). Extract: text/markdown/html/json/csv/tsv (including chart grid.txt). Image: png. Raw: original (document or media file)/xml',
  output: 'Matching extension: single file. Trailing "/" or other path: new directory. Omit for managed placement under .agents/docio/export/',
  pages: PAGES + '. Select physical pages for PDF-to-PDF export. Omit on png to render all within limits',
  sheet: 'XLSX/XLS exact worksheet name. Excludes pages',
  range: 'XLSX/XLS closed A1 cell/range; requires sheet',
  dpi: 'PNG exports only: 24-600 DPI',
  recalculate: 'XLSX/XLS only: recalculate formulas before compatible workbook exports',
  assets: 'text/markdown/html/json only. File output: new directory path (omit/false to skip). Directory/omitted output: boolean (defaults true for non-PDF markdown/html)',
  evidence: 'Manifest and audit files. File output: new directory path (omit/false to skip). Directory/omitted output: boolean (default false)',
});
