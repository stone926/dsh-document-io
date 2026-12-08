const READ_DESCRIPTION_SUFFIX =
  ' Documents return numbered lines ("N: text"); parenthesized lines are tool notes and never document text. '
  + 'Continue reading with the file_path and offset from the footer. '
  + 'Navigate with view="outline", literal pattern search, or by reading <root>/index.txt for structure, hidden sheets, non-body stories, and sub-resources. '
  + 'Inspect visual layout, scans, charts, or uncertain formulas with view="image" (use pages="3", "1-5", or "all", optional dpi 24-600; for workbooks use sheet and optional A1 range). '
  + 'For relative paths in [markers] or (Explore/Related), append /<path> to the printed root. '
  + 'Embedded document docio:// URIs and /versions/N roots accept all read/export selectors (pages, sheet, range, view, dpi, recalculate).';

export function readToolDescription(originalDescription: string, _navigation = false): string {
  return originalDescription + READ_DESCRIPTION_SUFFIX;
}

export interface ReadParameterDescriptions {
  file_path: string;
  offset: string;
  view: string;
  pages: string;
  dpi: string;
  sheet: string;
  range: string;
  pattern: string;
  recalculate: string;
}

export const READ_PARAMETER_DESCRIPTIONS: Readonly<ReadParameterDescriptions> = Object.freeze({
  file_path: 'Native/provider path, supported file URI, or an absolute docio resource URI.',
  offset: 'Positive 1-based offset within the selected text view.',
  view: 'auto reads native text/images or document text; image returns one or more rendered images; outline lists document headings and units.',
  pages:
    '1-based page or slide selection such as "3", "1-5", "1,3,5", or "all". Text views accept a single page (e.g. "3"); '
    + 'image views accept single pages, ranges, or "all" (omitting renders the whole document within image limits).',
  dpi: 'Image views only: rasterization resolution from 24 to 600 DPI (defaults to configured renderDpi).',
  sheet: 'Exact XLSX/XLS worksheet name.',
  range: 'Closed A1 cell/range; requires sheet. Omit in image views to render the worksheet used area.',
  pattern: 'Literal text to find in document reading lines, matched without regard to case.',
  recalculate: 'XLSX/XLS text views only: recalculate workbook formulas via Office and read the recalculated/ view in one step.',
});

export function readLimitDescription(documentMaxLimit: number): string {
  return `Maximum number of reading lines (up to ${documentMaxLimit} for documents). `
    + 'When omitted, documents use a byte target and ordinary text follows the host default.';
}

export function imageToolDescription(original: string, _ranges: boolean): string {
  return original + ' For documents this is equivalent to read with view="image" (supports pages, optional dpi 24-600, and workbook sheet/range).';
}

export interface ImageParameterDescriptions {
  pages: string;
  dpi: string;
  sheet: string;
  range: string;
}

export const IMAGE_PARAMETER_DESCRIPTIONS: Readonly<ImageParameterDescriptions> = Object.freeze({
  pages:
    '1-based document pages or source slides (including hidden slides), such as "3", "1-5", "1,3,5", or "all". '
    + 'Omit to render all pages within image limits, or for workbooks to render visible worksheet areas. Excludes sheet/range.',
  dpi: 'Rasterization resolution from 24 to 600 DPI (defaults to configured renderDpi).',
  sheet: 'XLSX/XLS only: exact worksheet name for a saved-grid image; omit range for the used area. Excludes pages.',
  range:
    'XLSX/XLS only: closed A1 rectangle or single cell; requires sheet. Large selections may split into multiple images within image limits.',
});

export const EXPORT_TOOL_DESCRIPTION =
  'Export a source document or docio resource to a single file or a new directory for ordinary tools. '
  + 'Supports full-document Office format conversion (Word: pdf, docx, odt; Excel: pdf, xlsx, ods; PowerPoint: pdf, pptx, odp), '
  + 'clean structured extraction (text, markdown, html, json, csv, tsv), visual rendering (png), and raw source/XML extraction (original, xml). '
  + 'Pass output with a matching file extension for a single file (no wrapper folder or extra JSON), or pass a directory path (no matching extension or ending with "/") for multi-file outputs. '
  + 'Set recalculate=true on Excel workbooks (XLS or XLSX) to refresh formulas before exporting. '
  + 'Assets and evidence are physically separated: for file outputs pass explicit directory paths for assets/evidence (omit to exclude); '
  + 'for directory outputs or omitted output pass booleans (assets defaults to true for markdown/html, false for text/json; evidence defaults to false and contains manifest.json, assets.json, and source sidecars). '
  + 'Targets must not already exist.';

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
  file_path: 'Native/provider path or an absolute docio resource URI.',
  format: 'Conversion (pdf, docx, odt, xlsx, ods, pptx, odp), extraction (text, markdown, html, json, csv, tsv), visual render (png), or raw bytes/XML (original, xml).',
  output: 'Target file path (matching format extension, no trailing "/") or new directory path (trailing "/" or non-matching/no extension). Omit for managed placement under .agents/docio/export/.',
  pages: 'Select paginated source units such as "3", "1,3-5", or "all". Omit on png to render all pages or visible worksheets within budget.',
  sheet: 'XLSX/XLS only: exact worksheet name. Excludes pages.',
  range: 'XLSX/XLS only: closed A1 cell or rectangle; requires sheet.',
  dpi: 'PNG exports only: rasterization resolution from 24 to 600 DPI.',
  recalculate: 'XLSX/XLS only: recalculate workbook formulas before exporting xlsx, ods, pdf, csv, tsv, text, markdown, html, or json.',
  assets: 'text/markdown/html/json only. File output: pass an explicit new directory path to export media (omit/false to skip). Directory/omitted output: boolean (defaults true for markdown/html, false for text/json; stored in <output>/assets).',
  evidence: 'All formats. File output: pass an explicit new directory path to emit manifest.json and audit JSON (omit/false to skip). Directory/omitted output: boolean (defaults false; stored in <output>/evidence).',
});

export const SYSTEM_PROMPT_GUIDANCE =
  'Read documents as numbered text with the read tool, and resume with the file_path and offset from the footer. '
  + 'Use view="image" (with pages="1", pages="1-5", or omitting pages for whole short documents) to verify visual content or layout, '
  + 'and use export to save single converted/extracted files or clean multi-file directories directly into the workspace.';
