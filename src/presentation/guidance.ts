const READ_DESCRIPTION_SUFFIX =
  ' Reading returns numbered lines ("N: text"); parenthesized lines are tool notes, never document text. '
  + 'Use lines for ranges or to expand repeated notes and page markers, find to search, and copy Next to continue. '
  + 'Resolve relative paths under the printed docio root or base. Embedded and /versions/N roots accept all selectors.';

export function readToolDescription(originalDescription: string, _navigation = false): string {
  return originalDescription + READ_DESCRIPTION_SUFFIX;
}

export const READ_PARAMETER_DESCRIPTIONS = Object.freeze({
  file_path: 'Native/provider path, supported file URI, or an absolute docio resource URI.',
  view: 'auto (default), text, outline (including Markdown headings), image or image@200 for a specific DPI (24–600).',
  pages: 'Page/slide numbers, e.g. "3", "1-5,9", "3-" or "all". Word uses derived Office layout. Excludes range.',
  range: "XLS/XLSX sheet or A1 reference, e.g. Sales, 'Q 1'!A1:F20, Sales!B:D, Sales!3:5, or a list. Quote cell-like names. Omit the sheet only if unambiguous.",
  lines: '1-based lines per selected resource, e.g. "1-5,12,30-", "-8". Restricts both matches and context.',
  find: 'Case-insensitive literal or {text, field?} or {regex, field?, normalize?}. RE2 is case-sensitive unless (?i). Use normalize for NFKC and layout joins. Field selects workbook cell content.',
  context: 'Surrounding lines per match, e.g. 2 for both sides or {"before":2,"after":1}. Omitted sides default to zero.',
  recalculate: 'XLSX/XLS text views only: recalculate formulas via Office before reading.',
  resume: 'Copy Next exactly to continue this query.',
});

export function readLimitDescription(documentMaxLimit: number): string {
  return `Max reading lines (up to ${documentMaxLimit} across the view; omitted uses a byte target).`;
}

export function imageToolDescription(original: string, _ranges: boolean): string {
  return original + ' For documents, renders pages or workbook areas. Set dpi for resolution.';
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
  'Use read for text files and documents. Select lines with lines (e.g. \"20-40\" or \"41-\"), search with find, and copy Next to continue. Use view=\"image\" for document images and export to save files.';
