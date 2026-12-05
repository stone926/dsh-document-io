
import { IMAGE_RESOURCE_LEAF } from '../resource-uri.js';

const READ_DESCRIPTION_SUFFIX =
  ' Documents return numbered reading lines. Parenthesized lines are tool notes and only N: lines carry '
  + 'document text. A marker with a path refers to content outside this text. Open it with the resource root '
  + 'plus that path, copying the root exactly as printed because it is already percent-encoded. To continue, '
  + 'repeat the same call with the offset and cursor from the footer. A docio leaf URI with offset and cursor '
  + 'also works. Use the revision root shown in the reading when a follow-up must match the same source revision. '
  + '[table RxC] starts a table of R rows and C columns. Its rows follow as pipe rows, as plain '
  + 'lines for one column, or as rNcM="text" records, where rNcM is row N, column M, rNcM:rPcQ is a merged '
  + 'area and a position without a record is empty. In a cell record, … marks characters left out and a '
  + 'final [+N chars path] gives their count and the resource of the complete cell. '
  + 'Use view="image" and page=N for a physical page or slide. PDF [page N] marks the physical '
  + 'page. Native PDF text can lose tables, formulas or layout, so verify them with the page image. For a '
  + 'workbook, select the exact sheet name and optionally an A1 range. Use the recalculated/ route prefix '
  + 'for XLSX recalculated results. Worksheet and range readings have raw.json for extracted records and '
  + 'data.json for audit details in the same directory. For source evidence, read data.json, source-map.json, '
  + 'and diagnostics.txt or issues.txt where available. Word offers index.txt (including stories outside '
  + 'the body), layout/index.txt, coverage.json, review/reading.txt, and DOC legacy/fields/index.txt. PDF '
  + 'offers page-index.json. Use the slide image to verify visual layout, chart styling and SmartArt connections. '
  + 'Presentations can include compatibility-audit.json. A marker leaf can have '
  + `sibling evidence, such as data.json next to ${IMAGE_RESOURCE_LEAF}. Ebook reading follows section order, and its `
  + 'index.txt lists the navigation entries and sections with their URIs. '
  + `An ebook [image N] or [inline image N] marker uses body/figures/N/${IMAGE_RESOURCE_LEAF} under the resource root when available.`;

const NAVIGATION_DESCRIPTION =
  ' Use pattern to search reading lines, or view="outline" to list units and styled headings. PDF outlines list pages. '
  + 'Both print the line numbers of the text reading, and their footers give the offset and cursor to read from an entry '
  + 'or to continue the list.';

export function readToolDescription(originalDescription: string, navigation = false): string {
  return originalDescription + READ_DESCRIPTION_SUFFIX + (navigation ? NAVIGATION_DESCRIPTION : '');
}

export interface ReadParameterDescriptions {
  file_path: string;
  offset: string;
  view: string;
  page: string;
  sheet: string;
  range: string;
  cursor: string;
  pattern: string;
}

export const READ_PARAMETER_DESCRIPTIONS: Readonly<ReadParameterDescriptions> = Object.freeze({
  file_path: 'Native/provider path, supported file URI, or an absolute docio resource URI.',
  offset: 'Positive 1-based offset within the selected text view.',
  view: 'auto reads native text/images or document text; image returns one image; outline lists document headings and units.',
  page:
    '1-based physical PDF page (including covers and blank/scanned pages), source slide, or rendered Office '
    + 'page; PDF [page n] uses this same physical sequence.',
  sheet: 'Exact XLSX/XLS worksheet name.',
  range: 'Closed A1 cell/range; requires sheet.',
  cursor: 'Revision token from the footer of the previous result of the same reading; pass it unchanged so a '
    + 'changed file fails instead of returning shifted lines. Omit it on a first read.',
  pattern: 'Literal text to find in document reading lines, matched without regard to case.',
});

export function readLimitDescription(documentMaxLimit: number): string {
  return `Maximum number of reading lines (up to ${documentMaxLimit} for documents). `
    + 'When omitted, documents use a byte target and ordinary text follows the host default.';
}

export function imageToolDescription(original: string, ranges: boolean): string {
  return original + ' For documents this is read with view="image"; use page=N for a rendered page or slide.'
    + (ranges ? ' A workbook image can select an exact sheet and A1 range.' : '');
}

export interface ImageParameterDescriptions {
  page: string;
  sheet: string;
  range: string;
}

export const IMAGE_PARAMETER_DESCRIPTIONS: Readonly<ImageParameterDescriptions> = Object.freeze({
  page:
    '1-based document page or source slide (including hidden slides); required for print/export view, and '
    + 'for multi-page documents.',
  sheet: 'XLSX/XLS only: exact worksheet name for a saved-grid image; requires range and excludes page.',
  range:
    'XLSX/XLS only: closed A1 rectangle or single cell; requires sheet. One-image limit; shrink range if too '
    + 'large.',
});

export const EXPORT_TOOL_DESCRIPTION =
  'Export a source document or docio resource to a new persistent bundle for ordinary tools. Returns '
  + 'committed paths and manifest. Text preserves selected reading content with portable references and '
  + 'diagnostics; markdown/html/json/csv/tsv/png provide other representations. Source saves original Word '
  + 'bytes or a selected XML fragment. The destination directory must not exist. The result lists the main file, payload files and manifest.';

export interface ExportParameterDescriptions {
  file_path: string;
  output_dir: string;
  pages: string;
}

export const EXPORT_PARAMETER_DESCRIPTIONS: Readonly<ExportParameterDescriptions> = Object.freeze({
  file_path: 'Native/provider path or an absolute docio resource URI.',
  output_dir: 'New destination directory; must not already exist.',
  pages: 'Select paginated source units such as 3 or 1,3-5; all explicitly selects every page.',
});

export const SYSTEM_PROMPT_GUIDANCE =
  'Read documents as numbered text with the read tool, and resume with the offset and cursor from the footer. '
  + 'Use the relevant page image to verify visual content or layout.';
