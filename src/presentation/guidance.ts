const READ_DESCRIPTION_SUFFIX =
  ' Reading returns numbered lines ("N: text"); parenthesized lines are tool notes, never document text. '
  + 'Use lines for ranges, pattern or regex to find text, and copy Next to continue. '
  + 'Resolve relative paths under the printed docio root. Embedded and /versions/N roots accept all selectors.';

export function readToolDescription(originalDescription: string, _navigation = false): string {
  return originalDescription + READ_DESCRIPTION_SUFFIX;
}

export interface ReadParameterDescriptions {
  file_path: string;
  offset: string;
  lines: string;
  regex: string;
  field: string;
  context: string;
  before: string;
  after: string;
  resume: string;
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
  offset: '1-based starting line of a single resource. Excludes lines.',
  lines: '1-based lines per selected resource, e.g. "1-5,12,30-", "-8". Restricts both matches and context.',
  regex: 'Case-sensitive RE2 search per line or cell field. Use (?i) to ignore case. Excludes pattern.',
  field: 'Workbook search field, e.g. formula or value. Defaults to any.',
  context: 'Lines before and after a search hit.',
  before: 'Leading context lines, overriding context.',
  after: 'Trailing context lines, overriding context.',
  resume: 'Copy Next exactly to continue this query.',
  view: 'auto: native text/images or document text; image: rendered images; outline: document headings and units or Markdown headings in text files.',
  pages: '1-based page/slide selector. "3", "1-5", "1,3,5", or "all". Word pages use derived Office layout.',
  dpi: 'Image views only: 24-600 DPI.',
  sheet: 'Exact XLSX/XLS worksheet name, or a list of names for text views.',
  range: 'Closed A1 cell/range on sheet; omit in image views for the used area.',
  pattern: 'Case-insensitive literal search in the selected text.',
  recalculate: 'XLSX/XLS text views only: recalculate formulas via Office before reading.',
});

export function readLimitDescription(documentMaxLimit: number): string {
  return `Max reading lines (up to ${documentMaxLimit} across the view; omitted uses a byte target).`;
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
