const READ_DESCRIPTION_SUFFIX =
  ' Documents return numbered lines ("N: text"); parenthesized lines are tool notes, never document text. '
  + 'Continue with the footer file_path and offset; navigate with view="outline" or literal pattern. '
  + 'Resolve relative paths under the printed docio root. Embedded and /versions/N roots accept all selectors.';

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
  offset: 'Positive 1-based line offset within the selected text view.',
  view: 'auto: native text/images or document text; image: rendered images; outline: document headings and units.',
  pages: '1-based page/slide selector. Text: one page (e.g. "3"). Image: "3", "1-5", "1,3,5", or "all" (omit to render all within limits).',
  dpi: 'Image views only: 24-600 DPI.',
  sheet: 'Exact XLSX/XLS worksheet name.',
  range: 'Closed A1 cell/range on sheet; omit in image views for the used area.',
  pattern: 'Case-insensitive literal search in the selected document text.',
  recalculate: 'XLSX/XLS text views only: recalculate formulas via Office before reading.',
});

export function readLimitDescription(documentMaxLimit: number): string {
  return `Max reading lines (up to ${documentMaxLimit} for documents; omitted uses a byte target).`;
}

export function imageToolDescription(original: string, _ranges: boolean): string {
  return original + ' For documents, matches read(view="image") with pages, dpi, and workbook sheet/range.';
}

export interface ImageParameterDescriptions {
  pages: string;
  dpi: string;
  sheet: string;
  range: string;
}

export const IMAGE_PARAMETER_DESCRIPTIONS: Readonly<ImageParameterDescriptions> = Object.freeze({
  pages: '1-based pages or slides (including hidden slides): "3", "1-5", "1,3,5", or "all"; omit to render all within limits. Excludes sheet/range.',
  dpi: 'Render resolution, 24-600 DPI.',
  sheet: 'XLSX/XLS exact worksheet name; omit range for used area. Excludes pages.',
  range: 'XLSX/XLS closed A1 cell/range on sheet; large ranges may split into multiple images.',
});

export const EXPORT_TOOL_DESCRIPTION =
  'Export a document or docio resource to a new file or directory (target must not already exist). '
  + 'Office conversions export the whole document.';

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
  format: 'Convert: pdf/docx/odt (Word), pdf/xlsx/ods (Excel), pdf/pptx/odp (PowerPoint). Extract: text/markdown/html/json/csv/tsv. Image: png. Raw: original/xml.',
  output: 'Matching extension: single file. Trailing "/" or other path: new directory. Omit for managed placement under .agents/docio/export/.',
  pages: '1-based page/slide selector ("3", "1,3-5", or "all"); omit on png to render all within limits.',
  sheet: 'XLSX/XLS exact worksheet name. Excludes pages.',
  range: 'XLSX/XLS closed A1 cell/range; requires sheet.',
  dpi: 'PNG exports only: 24-600 DPI.',
  recalculate: 'XLSX/XLS only: recalculate formulas before compatible workbook exports.',
  assets: 'text/markdown/html/json only. File output: new directory path (omit/false to skip). Directory/omitted output: boolean (defaults true for non-PDF markdown/html).',
  evidence: 'Manifest and audit files. File output: new directory path (omit/false to skip). Directory/omitted output: boolean (default false).',
});

export const SYSTEM_PROMPT_GUIDANCE =
  'Read documents as numbered text or rendered images with read, and save converted or extracted outputs with export.';
