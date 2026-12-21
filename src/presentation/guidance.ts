import { MIN_RENDER_DPI, MAX_TOOL_RENDER_DPI } from '../config.js';

const DPI = `${MIN_RENDER_DPI}–${MAX_TOOL_RENDER_DPI} DPI`;
const SIDECAR = 'Directory path for files, boolean for directories';

export const SYSTEM_PROMPT_GUIDANCE =
  "Use read for text, read_image for images, export for files. Start with paths, globs, {a,b} or exact docio:// URIs. Quote spaces and operators with '...'. Quoted chars are literal: 'Annual Reports'/*.pdf; !pattern excludes; {1..5} sequences. Each | stage applies per input. Group with (A; B), e.g. (a.pdf | pages 1-3; b.pdf | pages 5) | rg risk. No shell";

export const READ_TOOL_DESCRIPTION =
  'Read or search text in PDF, DOC/DOCX, XLS/XLSX, PPT/PPTX, EPUB/MOBI/AZW3 and UTF-8 files. Line numbers are local to each result group';

export const SHARED_QUERY_GUIDANCE = SYSTEM_PROMPT_GUIDANCE;

export const READ_PARAMETER_DESCRIPTIONS = Object.freeze({
  query:
    "Optional stages in order are recalc (Excel), visible (default)/hidden/all, outline, pages 1,3-5,8- or range 'Q 1'!A1:F20, lines 2-9 per resource, rg [flags] PATTERN. E.g. a.docx b.docx | (outline; all). Paths accept globs, [a-z] classes, {1..5} sequences and !pattern exclusions; quoted characters are literal. RE2, -F literal, -i ignore case, -A/-B/-C N context, --field value|formula|comment|link, --raw disables normalization and layout joins",
  limit: 'Total lines across groups. Defaults to a byte budget',
  resume: 'Replay Next as given. Provide either query or resume',
});

export function readLimitDescription(documentMaxLimit: number): string {
  return `Total lines across groups (1–${documentMaxLimit}). Defaults to a byte budget`;
}

export function imageToolDescription(original: string): string {
  return original + ' Also renders pages, figures and Excel areas. Programs receive one labeled overview for multiple images';
}

export const IMAGE_PARAMETER_DESCRIPTIONS = Object.freeze({
  query: 'Paths (globs and !pattern exclusions apply), pages 1-3 or Excel range Sales!A1:F20 only. One image batch. Excel pages are print pages',
  dpi: DPI,
});

export const EXPORT_TOOL_DESCRIPTION =
  'Export files: whole artifacts or extractions selected by a unified query. Office conversions cover the whole document';

export const EXPORT_PARAMETER_DESCRIPTIONS = Object.freeze({
  query:
    'Whole artifacts; paths accept globs, [a-z] classes, {1..5} sequences and !pattern exclusions, and quoted characters are literal. pages for PDF copy, slide/PDF extraction or PNG. range for Excel extraction or PNG. Extraction supports content layers. outline for text/markdown/html/json. recalc for compatible Excel formats. Batches use directory output',
  format: 'Office to pdf, Word to docx/odt, Excel to xlsx/ods, PowerPoint to pptx/odp. Also extraction, png, original bytes or Word object xml',
  output: 'Matching extension for files, otherwise a directory. Default under .agents/docio/export/',
  dpi: 'PNG only, ' + DPI,
  assets: 'text/markdown/html/json only. ' + SIDECAR + '. Default on for non-PDF markdown/html directories',
  evidence: 'Manifest and audit files. ' + SIDECAR + '. Default off',
});
