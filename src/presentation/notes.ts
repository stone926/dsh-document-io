import { imageGuidance, pageRanges, pageSelectionArg, type ImageGuidance } from './image-guidance.js';
import { pdfUnknownGlyphMarker } from '../pdf-native-glyph-readings.js';
import { sheetReference } from '../view/worksheet-reference.js';
import type { ReadingNote, ReadingPart, ReadingUnits, ReadingOmissions, WindowCandidate } from '../read-window-types.js';
import type { SeenNotice } from './disclosed.js';
import type { ResourceAlert, UnitKind } from '../resource-types.js';
import { mergeRanges, rangeInWindow } from '../reading-facts.js';
import { readingAlertPriority } from '../reading-semantics.js';
import { codePointLength, escapeLine, quote, truncate } from './escape.js';
import { resourceRoute } from './header.js';
import { isPresentation, isWord } from '../document-formats.js';

const NOTES_LIMIT = 6;
const NOTES_CHARACTERS = 900;
const unknownGlyph = pdfUnknownGlyphMarker('…');

export interface NoteContext {
  format: string;
  part?: ReadingPart;
  unitTotal?: number;
}

interface ImageNote { verify: string }
type NoteText = (note: ReadingNote) => string | ImageNote;
const onImage = (verify: string): ImageNote => ({ verify });

interface Policy {
  audience: 'reader' | 'diagnostics' | 'header';
  scope: 'document' | 'unit' | 'located';
  text?: NoteText;
  applies?: (alert: ResourceAlert, context: NoteContext) => boolean;
}

const diagnostics: Policy = { audience: 'diagnostics', scope: 'document' };
const header: Policy = { audience: 'header', scope: 'document' };

function reader(scope: Policy['scope'], text: NoteText, applies?: Policy['applies']): Policy {
  return { audience: 'reader', scope, text, applies };
}

function textParam(note: ReadingNote, parameter: string): string | undefined {
  const value = note.params?.[parameter];
  return typeof value === 'string' ? value : undefined;
}

function numberParam(note: ReadingNote, parameter: string): number | undefined {
  const value = note.params?.[parameter];
  return Number.isSafeInteger(value) && typeof value === 'number' && value >= 0 ? value : undefined;
}

function counted(note: ReadingNote, singular: string, plural: string): string {
  return note.count === undefined ? `Some ${plural}` : `${note.count} ${note.count === 1 ? singular : plural}`;
}

function formulasPartial(note: ReadingNote): string {
  const count = note.count ?? numberParam(note, 'partialMath');
  return count === 1 ? '1 formula was converted only partially'
    : `${count ?? 'Some'} formulas were converted only partially`;
}

function formulasUnread(note: ReadingNote): string {
  return note.count === 1 ? '1 formula has no readable source and was not converted'
    : `${note.count ?? 'Some'} formulas have no readable source and were not converted`;
}

function worksheetRevealed(note: ReadingNote): string {
  const visibility = textParam(note, 'visibility');
  const rows = numberParam(note, 'rows'), columns = numberParam(note, 'columns');
  const { defaultRowsHidden, defaultColumnsHidden, worksheetFilterRemoved } = note.params ?? {};
  const sentences: string[] = [];
  if (visibility === 'hidden' || visibility === 'veryHidden') {
    sentences.push(`The selected worksheet is ${visibility === 'hidden' ? 'hidden' : 'very hidden'} in the source workbook`);
  }
  const dimensions: string[] = [];
  if (rows) dimensions.push(`${rows} hidden ${rows === 1 ? 'row' : 'rows'}`);
  if (columns) dimensions.push(`${columns} hidden column ${columns === 1 ? 'span' : 'spans'}`);
  if (dimensions.length) sentences.push(`The image reveals ${dimensions.join(' and ')}`);
  if (defaultRowsHidden === true || defaultColumnsHidden === true) {
    const axes = defaultRowsHidden === true && defaultColumnsHidden === true ? 'rows and columns' : defaultRowsHidden === true ? 'rows' : 'columns';
    sentences.push(`The image shows ${axes} hidden by default`);
  }
  if (worksheetFilterRemoved === true) sentences.push('The image includes rows affected by the saved worksheet filter');
  return sentences.join('. ') || 'The worksheet image includes saved hidden content';
}

const AGGREGATABLE_UNIT_KINDS = new Set<UnitKind>(['page', 'slide', 'section']);

function unitPlural(kind: UnitKind): string {
  if (kind === 'page') return 'pages';
  if (kind === 'slide') return 'slides';
  if (kind === 'section') return 'sections';
  if (kind === 'sheet') return 'sheets';
  return `${kind}s`;
}

function outsideTableMarker(alert: ResourceAlert, context: NoteContext): boolean {
  return !(isPresentation(context.format) && alert.source?.startsWith('#/tables/') && alert.lines?.length);
}

const wordMaterial = (alert: ResourceAlert) => alert.impact === 'blocking' || alert.impact === 'degraded';
const mathGap = reader('located', formulasPartial);
const mathUnread = reader('located', formulasUnread);
const wordMathGap = reader('document', formulasPartial, wordMaterial);
const fontGap = reader('located', note =>
  `${counted(note, 'character appears', 'characters appear')} as [U+XXXX] because no verified Unicode mapping is available`);

export const QUERY_SCOPED_NOTE_CODES: ReadonlySet<string> = new Set([
  'SEARCH_UNREAD_SHEET_MATCH',
  'SEARCH_SCANNED_SHEETS',
  'SEARCH_WORKBOOK_PROJECTION',
]);

export const FORMULA_LEGEND_NOTE_CODE = 'WORKBOOK_FORMULA_LEGEND';

export function isQueryScopedNote(code: string): boolean {
  return QUERY_SCOPED_NOTE_CODES.has(code);
}

const POLICY: Readonly<Record<string, Policy>> = {
  COVERAGE_LAYERS: diagnostics,
  OFFICE_SUBPROCESS_DISABLED: diagnostics,
  LEGACY_NORMALIZATION: header,
  WORD_NORMALIZED_SOURCE: header,
  WORD_LAYOUT_WARNING: header,

  PDF_NO_NATIVE_TEXT: reader('document', note => {
    if (note.unit?.kind === 'page' || note.units?.kind === 'page') {
      return onImage('no extractable text');
    }
    const pages = textParam(note, 'pages');
    const total = numberParam(note, 'pageTotal');
    const count = note.count !== undefined && total !== undefined && note.count !== total ? ` (${note.count} of ${total})` : '';
    const where = pages ? `page${note.count === 1 ? '' : 's'} ${quote(pages, 120).slice(1, -1)}` : 'some pages';
    if (note.params?.imageVisible === true) {
      return `No extractable text on ${where}${count}; page ${note.count === 1 ? 'image' : 'images'} already in context`;
    }
    const suggest = textParam(note, 'unseenPages') ?? pages ?? '1';
    return `No extractable text on ${where}${count}; read with view="image", pages="${suggest}"`;
  }),
  OFFICE_MISSING_FONTS: reader('document', note => {
    const fonts = textParam(note, 'fonts');
    return fonts
      ? `Fonts not installed and substituted: ${escapeLine(truncate(fonts, 240), { embedded: true })}`
      : 'Some requested fonts are not installed and were substituted';
  }),
  PDF_REPLACEMENT_CHARACTERS: reader('located', note => onImage(`${counted(note,
    'character could not be decoded and appears', 'characters could not be decoded and appear')} as U+FFFD; `
    + 'verify the page image')),
  PDF_UNICODE_MAPPING_ERRORS: reader('located', note => onImage(`${counted(note,
    'character has an uncertain Unicode mapping', 'characters have uncertain Unicode mappings')}; verify the page image`)),
  PDF_PUA_UNMAPPED: fontGap,
  TEXT_PUA_UNDECODED: fontGap,
  PDF_NONCHARACTERS: reader('located', note => onImage(`${counted(note,
    'Unicode noncharacter appears', 'Unicode noncharacters appear')} as \\uXXXX; verify the page image`)),
  PDF_CONTROL_CHARACTERS: reader('located', note => onImage(`${counted(note,
    'control character appears', 'control characters appear')} as \\uXXXX; verify the page image`)),
  PDF_INLINE_GRAPHICS: reader('located', () => onImage('inline vector shapes marked [graphic] may contain text or symbols')),
  PDF_VISUAL_GRAPHICS_PRESENT: reader('located', note => {
    if (note.unit?.kind === 'page' || note.units?.kind === 'page') {
      return onImage('graphics outside the text layer');
    }
    const pages = textParam(note, 'pages');
    const where = pages ? `page${note.count === 1 ? '' : 's'} ${quote(pages, 120).slice(1, -1)}` : 'some pages';
    if (note.params?.imageVisible === true) {
      return `Visual graphics appear outside the text layer on ${where}; page ${note.count === 1 ? 'image' : 'images'} already in context`;
    }
    const suggest = textParam(note, 'unseenPages') ?? pages ?? '1';
    return `Visual graphics appear outside the text layer on ${where}; inspect with view="image", pages="${suggest}"`;
  }),
  PDF_VECTOR_GEOMETRY_INCOMPLETE: reader('located', () =>
    onImage('vector geometry analysis reached its spatial budget; inspect the page image')),
  PDF_SPARSE_TEXT_OVER_IMAGE: reader('located', note => {
    const percent = numberParam(note, 'percent');
    const coverage = percent ? ` (${percent}% of page)` : '';
    return onImage(`a full-page image${coverage} covers this page with little extractable text; read the page image`);
  }),
  PDF_FONT_ENCODING_UNVERIFIED: reader('located', note => onImage(`${counted(note,
    'text position has an unresolved font code (' + unknownGlyph + ') or questionable Unicode declaration',
    'text positions have unresolved font codes (' + unknownGlyph + ') or questionable Unicode declarations')}; verify against the page image`)),
  PDF_SCANNED_TEXT_LAYER: reader('located', () => onImage(
    'this page combines a full-page scan image with an extracted text layer; verify numbers and symbols against the page image')),
  SEARCH_UNREAD_SHEET_MATCH: reader('document', note => {
    const sheet = textParam(note, 'sheet');
    return sheet
      ? `Sheet ${quote(sheet, 80)} is not in this reading; read it explicitly with range=${quote(sheetReference(sheet), 80)}`
      : 'A matching worksheet is hidden or not selected in this reading';
  }),
  SEARCH_SCANNED_SHEETS: reader('document', note => {
    const scanned = numberParam(note, 'scanned');
    const total = numberParam(note, 'total');
    const unread = numberParam(note, 'unread');
    return scanned !== undefined && total !== undefined
      ? `Searched ${scanned} of ${total} worksheets (${unread ?? Math.max(0, total - scanned)} hidden or unselected not searched)`
      : 'Some hidden or unselected worksheets were not searched';
  }),
  SEARCH_WORKBOOK_PROJECTION: reader('document', () =>
    'Search covers the selected worksheet reading only. Check cell or worksheet JSON for content outside the displayed records and previews'),
  PPTX_OLE_SLIDE_UNVERIFIED: reader('unit', () => onImage(
    'original PPT equations could not be matched to the converted slide; verify equations in the slide image')),
  PPT_SOURCE_SYMBOL_CONFLICT: reader('unit', () => onImage(
    'original and converted PowerPoint font bindings disagree; inspect the affected symbol in the slide image')),
  PPT_BULLET_SYMBOL_UNMAPPED: reader('unit', note =>
    `${counted(note, 'unresolved bullet symbol uses', 'unresolved bullet symbols use')} a plain list marker`),
  TABLE_OVERLAY_SHAPES: reader('located', () => onImage(
    'positioned drawing shapes overlap the table; inspect the slide image')),
  TABLE_OVERLAP_DETECTED: reader('located', () => onImage(
    'overlapping tables share visual layout on this slide; inspect the slide image')),
  PPTX_DIAGRAM_LAYOUT: reader('unit', () => onImage(
    'connected diagram shapes require the slide image to verify relationships')),
  PDF_DIRECTION_CONTROLS: diagnostics,
  PDF_DECLARATION_COVERAGE: diagnostics,

  DOCUMENT_FORMAT_DETECTED: reader('document', note => {
    const declared = textParam(note, 'declaredFormat');
    const detected = textParam(note, 'detectedFormat');
    return declared && detected
      ? `The file name ends in ${quote('.' + declared, 60)} but the content is ${quote(detected.toUpperCase(), 60)}`
      : 'The file name extension differs from the detected content format';
  }),
  PARTIAL_DOCUMENT: reader('document', () =>
    'This reading covers part of the source; read or export explicit pages for the remainder'),
  KNOWN_LOSS: reader('located', (note) => textParam(note, 'condition') === 'table'
    ? onImage('Table cells or spans are unverified; inspect the source image')
    : 'Some source content is missing or only partially represented'),
  PPTX_COMPAT_NORMALIZED: reader('document', formulasPartial, alert => Number(alert.params?.partialMath) > 0),
  PPTX_COMPAT_FAILED: reader('document', () =>
    'Some source tables or equations could not be normalized; inspect the slide image when needed'),
  PPTX_EMBEDDED_WORD_LIMIT: reader('document', () => 'Embedded Word objects reached the reading budget'),
  PPTX_EMBEDDED_WORD_PARTIAL: reader('unit', () => onImage('embedded Word table content requires visual evidence')),
  PPTX_EMBEDDED_WORD_UNAVAILABLE: reader('unit', () => onImage('an embedded Word package could not be read')),
  PPTX_EMBEDDED_DOCUMENT_LIMIT: reader('document', () => 'Some embedded Office objects exceed the extraction budget'),
  PPTX_EMBEDDED_DOCUMENT_UNAVAILABLE: reader('unit', () => onImage('an embedded Office object could not be read as structured content')),
  PRESENTATION_SLIDES_TRUNCATED: reader('document', note => {
    const omitted = numberParam(note, 'omittedSlides');
    return omitted ? `${omitted} source slides are outside this reading`
      : 'Some source slides are outside this reading';
  }),
  PRESENTATION_SLIDE_MAP_UNAVAILABLE: reader('document', () =>
    'Source slide order or hidden-slide metadata is unverified'),
  SOURCE_SLIDE_HIDDEN: reader('document', note => {
    const slide = numberParam(note, 'slide');
    return slide ? `Slide ${slide} is hidden in the source presentation` : 'The slide is hidden in the source presentation';
  }),
  WORKSHEET_HIDDEN_CONTENT: reader('document', worksheetRevealed),
  WORKBOOK_FORMULA_LEGEND: reader('document', note => {
    if (note.params?.recalculated === true) {
      return 'Formulas shown as recalculatedValue{=FORMULA} (recalculated by Office)';
    }
    const copy = note.params?.converted === true ? ' (from converted XLSX copy)' : '';
    return `Formulas shown as cachedValue{=FORMULA}${copy}; pass recalculate=true to refresh`;
  }),
  WORKSHEET_SELECTION_DETAILS: reader('unit', note => {
    const details = textParam(note, 'details');
    return details
      ? escapeLine(truncate(details, 240), { embedded: true })
      : 'The selected range has additional worksheet metadata';
  }),
  PICTURES_DISCARDED: diagnostics,

  WORD_BINARY_FALLBACK: reader('document', () =>
    'Original DOC text and selected fields. Superscripts and subscripts may be flattened. Layout and unbound objects unresolved. '
    + 'See provenance.json'),
  WORD_ORIGINAL_BINARY_SOURCE: reader('document', () =>
    'Original DOC main story with selected fields and previews. Superscripts and subscripts may be flattened. Revision visibility unverified'),
  WORD_IMAGE_ONLY_TEXT: reader('document', () =>
    'No usable source text was extracted; rendered pages and derived reading are listed in layout/index.txt'),
  WORD_EXTERNAL_STORIES: reader('document', note => {
    const characters = numberParam(note, 'characters');
    const amount = characters === undefined ? '' : ` (${characters} reading character${characters === 1 ? '' : 's'})`;
    return `${counted(note, 'story is', 'stories are')} outside the body reading${amount}; see index.txt`;
  }),
  DRAWING_CONTENT_UNSUPPORTED: reader('document', () =>
    'Some drawing content requires the rendered pages in layout/index.txt. Text boxes and available picture previews are listed separately', wordMaterial),
  DOC_BINARY_OTHER_STORIES: reader('document', () =>
    'Other DOC stories remain in the source streams', wordMaterial),
  DOC_INLINE_OBJECT_UNMAPPED: reader('document', note =>
    `${counted(note, 'inline object was', 'inline objects were')} retained as source evidence`,
  wordMaterial),
  DOC_FIELD_MATH_PARTIAL: wordMathGap,
  AXMATH_LATEX_PARTIAL: wordMathGap,
  EMBEDDED_MATH_PARTIAL: wordMathGap,
  OMML_SOURCE_UNSUPPORTED: wordMathGap,
  MATH_SOURCE_UNSUPPORTED: mathGap,
  MATH_SOURCE_INVALID: mathUnread,
  MATH_SOURCE_EMPTY: mathUnread,
  MATH_SOURCE_UNRESOLVED: mathUnread,
  MATH_CONVERSION_FAILED: wordMathGap,
  MATH_OBJECT_PARTIAL: reader('located', note =>
    onImage(`${counted(note, 'equation object was', 'equation objects were')} partially decoded`)),
  MATH_OBJECT_NOT_DECODED: reader('located', note =>
    onImage(`${counted(note, 'equation object was', 'equation objects were')} not decoded`)),
  MATH_KNOWN_ERROR: reader('located', note =>
    `${counted(note, 'source equation is', 'source equations are')} marked with a mathematical error`),
  EQ_FIELD_PARTIAL: wordMathGap,
  EQ_FIELD_STRUCTURE_UNRESOLVED: diagnostics,
  SYMBOL_PUA_CONFLICT: reader('located', note => {
    const selected = textParam(note, 'selected'), alternatives = textParam(note, 'alternatives');
    if (selected && alternatives) {
      const used = escapeLine(truncate(selected, 100), { embedded: true });
      const competing = escapeLine(truncate(alternatives, 140), { embedded: true });
      const disagreement = note.count && note.count > 1 ? `Font mappings disagree for ${note.count} characters. For one occurrence, reading uses`
        : 'Font mappings disagree. Reading uses';
      return `${disagreement} ${used}. Other candidates include ${competing}`;
    }
    return 'Font mappings disagree for the same source character. Reading uses the selected mapping';
  }),
  SYMBOL_PUA_UNMAPPED: fontGap,

  TABLE_GEOMETRY_UNVERIFIED: reader('unit', () => onImage("the table's position on the slide could not be verified")),
  TABLE_STRUCTURE_UNVERIFIED: reader('located', () => onImage('table structure is unverified'), outsideTableMarker),
  TABLE_IMAGE_CELLS: reader('located', note =>
    onImage(`${counted(note, 'table cell contains', 'table cells contain')} visual content`), outsideTableMarker),
  TABLE_VISUAL_ONLY: reader('located', () =>
    onImage('table interpretation requires the source image'), outsideTableMarker),
  TABLE_NATIVE_RECONSTRUCTION: reader('located', () =>
    onImage('table rows were reconstructed from native characters; verify the page image')),
  TABLE_SPAN_OVERLAP_REPAIRED: reader('located', () =>
    onImage('overlapping table spans were repaired; verify the source layout')),

  EBOOK_ACTIVE_CONTENT_OMITTED: reader('located', note => {
    const elements = textParam(note, 'elements');
    return elements ? `embedded elements were omitted (${quote(elements, 60)})`
      : 'active or embedded content was omitted';
  }, alert => alert.params?.scriptOnly !== true),
  WORD_EMBEDDED_SOURCE_EXPORT_FAILED: reader('document', () => 'An embedded source could not be exported; see evidence/issues.json'),
  WORD_EVIDENCE_EXPORT_FAILED: reader('document', () => 'Some source evidence could not be exported; see evidence/issues.json'),
  WORD_PREVIEW_EXPORT_FAILED: reader('document', () => 'Some picture previews could not be exported; enable evidence for assets.json'),
  OPTIONAL_ASSET_UNAVAILABLE: reader('document', () => 'Some assets could not be exported; enable evidence for assets.json'),
  PDF_PAGE_SELECTION: reader('document', () => 'Copied physical pages. Bookmarks, form behavior, signatures and cross-page links may change.'),
  WORD_LINK_TARGET_UNRESOLVED: reader('document', note => counted(note, 'Word hyperlink target could not be verified',
    'Word hyperlink targets could not be verified')),
  PDF_STRUCTURE_INCOMPLETE: reader('document', () => 'Some PDF bookmarks, fields or annotations could not be inspected.'),
  ASSETS_OMITTED: reader('document', note =>
    `${counted(note, 'image asset was', 'image assets were')} not exported; pass assets=true (for directory exports) or an assets directory path (for file exports) to include them`),
  EBOOK_EXPORT_SOURCE_HTML_UNAVAILABLE: reader('document', () =>
    'The original HTML of a selected chapter is missing; its exported file contains a diagnostic'),
  EBOOK_EXPORT_RESOURCE_UNAVAILABLE: reader('document', () =>
    'A referenced resource is missing from the offline book; enable evidence for ebook-chapters.json'),
  EBOOK_EXPORT_SOURCE_RESOURCE_MISSING: reader('document', () =>
    'The source archive is missing a referenced stylesheet; chapter styling is incomplete'),
  EBOOK_EXPORT_STYLESHEET_UNAVAILABLE: reader('document', () => 'A stylesheet could not be retained in the export'),
  EBOOK_EXPORT_LINK_TARGET_OMITTED: reader('document', () => 'An exported link points outside the selected chapters'),
  EBOOK_EXPORT_LINK_TARGET_UNAVAILABLE: reader('document', () => 'A source anchor is missing from the exported HTML'),
  EBOOK_EXPORT_LINK_UNRESOLVED: reader('document', () => 'An internal link has no verified destination in the export'),
  EBOOK_EXPORT_IMAGE_UNAVAILABLE: reader('document', () => 'An embedded picture is unavailable in the export'),
  EBOOK_EMPTY_SECTION: reader('located', () => 'this section produced no reading text; it may be image-only'),
  EBOOK_FORMULA_UNVERIFIED: reader('located', () => 'formula text has unverified mathematical structure'),
  EBOOK_NESTED_TABLE_FLATTENED: reader('located', () => 'nested tables were flattened into the reading'),
  EBOOK_TABLE_IMAGES_OMITTED: reader('located', () => 'images in table cells were omitted from the reading'),
  EBOOK_CONTROL_CHARACTERS_REMOVED: reader('located', () =>
    'invisible or direction-changing source controls were removed'),
  EBOOK_NO_READABLE_CONTENT: reader('document', () => 'The selected book content produced no readable text'),
  EBOOK_IMAGE_UNAVAILABLE: reader('located', () => 'Some embedded images are unavailable; see data.json'),
  EBOOK_MEDIA_STATIC_PLACEHOLDER: reader('located', () => 'Embedded media appear as text placeholders'),
  EBOOK_MULTIPLE_RENDITIONS: reader('document', () =>
    'Only the selected package rendition is included in this reading'),
};

const DIAGNOSTIC_CODES = [
  'CFB_METADATA_RECOVERED', 'CFB_TAIL_PADDED', 'CONDITIONAL_TABLE_STYLE_UNRESOLVED', 'DOCX_INLINE_AUDIT',
  'DOC_BOOKMARK_CANDIDATES_DEGRADED', 'DOC_BOOKMARK_CANDIDATES_TRUNCATED', 'DOC_BOOKMARK_ENDPOINT_TIE',
  'DOC_BOOKMARK_PREPARATION_UNAVAILABLE', 'DOC_EQ_NESTED_COMPOSITION_UNPROVED', 'DOC_EQ_NESTED_PREFIX_STYLE_UNSUPPORTED',
  'DOC_BINARY_READING_LIMITATIONS', 'DOC_BINARY_TEXT_UNAVAILABLE', 'DOC_CFB_RECOVERY',
  'DOC_COMPRESSED_ENCODING_UNVERIFIED', 'DOC_FIELD_BINDING_UNAVAILABLE', 'DOC_FIELD_CONTROL_INVALID',
  'DOC_FIELD_PICTURE_UNAVAILABLE', 'DOC_FIELD_SOURCE_EVIDENCE',
  'DOC_NORMALIZATION_UNAVAILABLE', 'DOC_STORAGE_MATH_EVIDENCE', 'DOC_STORAGE_MATH_PARTIAL', 'DOC_UTF16_INVALID',
  'DRAWING_COMPOSITION_UNRESOLVED', 'DRAWING_LAYOUT_NOT_RECONSTRUCTED', 'EMBEDDED_OBJECTS_UNINTERPRETED',
  'EXTRACTION_COVERAGE', 'FONT_COVERAGE_UNVERIFIED', 'GRID_CELL_PREVIEWS', 'GRID_COVERAGE', 'GRID_MERGED_FOLLOWERS',
  'GRID_CELL_BUDGET', 'GRID_DRAWING_PREVIEWS', 'IMAGE_BUDGET_EXCEEDED', 'LEGACY_IMPORT_UNVERIFIED', 'MATH_EXCLUDED_SOURCE',
  'NATIVE_TEXT_ONLY', 'NORMALIZED_STYLE_BLANKS', 'NO_STRUCTURAL_TEXT', 'OCR_DISABLED',
  'PACKAGE_PART_UNEXPLAINED', 'PDF_FORMULA_TEXT_ONLY', 'PDF_TABLE_REBUILT', 'PROVENANCE_WRAPPED',
  'READING_ORDER_ANCHORED', 'RENDER_WARNING', 'SPREADSHEET_FORMULAS', 'SYMBOL_PUA_DECODED',
  'TABLE_ASSOCIATION_UNAVAILABLE', 'TABLE_FORMULA_CELLS_ATTACHED', 'TABLE_HMERGE_UNSUPPORTED',
  'TABLE_MERGED_CELLS_EXPLICIT', 'TABLE_MERGE_ORPHAN', 'TABLE_STRUCTURE',
  'THEME_FONT_UNRESOLVED', 'WORD_CELL_PREVIEW', 'WORD_CONTAINER_RECOVERED',
  'WORD_CURRENT_CONTENT_VIEW',
  'WORD_REPRINT_IMAGE', 'WORD_RESERIALIZED_SOURCE', 'WORD_RUBY_UNSUPPORTED',
  'WORD_SOURCE_PREVIEW_UNAVAILABLE', 'WORD_VISUAL_LIMITATION', 'WORKBOOK_CACHE_UNVERIFIED',
  'WORKBOOK_OBJECTS_UNINTERPRETED',
  'EBOOK_EXPORT_ACTIVE_CONTENT_DISABLED', 'EBOOK_EXPORT_ACTIVE_CSS_DISABLED', 'EBOOK_EXPORT_CSS_IMPORT_UNAVAILABLE',
  'EBOOK_EXPORT_CSS_RESOURCE_FUNCTION_UNAVAILABLE', 'EBOOK_EXPORT_EXTERNAL_RESOURCE_DISABLED',
  'EBOOK_EXPORT_RESOURCE_ATTRIBUTE_UNAVAILABLE', 'EBOOK_EXPORT_STYLESHEET_ENCODING_INVALID',
  'EBOOK_EXPORT_STYLESHEET_TYPE_UNAVAILABLE',
  'EBOOK_DUPLICATE_MANIFEST_ITEM_IGNORED', 'EBOOK_FONT_RESOURCE', 'EBOOK_IMAGE_EXTRACTION',
  'EBOOK_FONT_DEOBFUSCATION_FAILED', 'EBOOK_FONT_RESOURCE_MISSING',
  'EBOOK_IMAGE_PIXELS_DEFERRED', 'EBOOK_LINKED_RESOURCE_INCLUDED', 'EBOOK_MEDIA_RESOURCE', 'EBOOK_MIMETYPE_MISSING',
  'EBOOK_MEDIA_RESOURCE_MISSING', 'EBOOK_MEDIA_TYPE_UNAVAILABLE',
  'EBOOK_NONLINEAR_SPINE_INCLUDED', 'EBOOK_STYLESHEET_IMAGE_UNAVAILABLE', 'EBOOK_VISUAL_CONTENT_OMITTED',
] as const;

const POLICIES = new Map<string, Policy>([
  ...DIAGNOSTIC_CODES.map(code => [code, diagnostics] as const),
  ...Object.entries(POLICY),
]);

export function hasNotePolicy(code: string): boolean {
  return POLICIES.has(code);
}

const NOTE_PARAMETERS: Readonly<Record<string, readonly string[]>> = {
  DOCUMENT_FORMAT_DETECTED: ['declaredFormat', 'detectedFormat'],
  EBOOK_ACTIVE_CONTENT_OMITTED: ['elements', 'scriptOnly'],
  KNOWN_LOSS: ['condition'],
  OFFICE_MISSING_FONTS: ['fonts'],
  PDF_NO_NATIVE_TEXT: ['pages', 'pageTotal'],
  PDF_VISUAL_GRAPHICS_PRESENT: ['pages', 'percent'],
  PDF_SPARSE_TEXT_OVER_IMAGE: ['percent'],
  PPTX_COMPAT_NORMALIZED: ['partialMath'],
  PRESENTATION_SLIDES_TRUNCATED: ['omittedSlides'],
  SEARCH_UNREAD_SHEET_MATCH: ['sheet'],
  SEARCH_SCANNED_SHEETS: ['scanned', 'total', 'unread'],
  SOURCE_SLIDE_HIDDEN: ['slide'],
  SYMBOL_PUA_CONFLICT: ['selected', 'alternatives'],
  WORKBOOK_FORMULA_LEGEND: ['recalculated', 'converted'],
  WORKSHEET_HIDDEN_CONTENT: ['visibility', 'rows', 'columns', 'defaultRowsHidden', 'defaultColumnsHidden', 'worksheetFilterRemoved'],
  WORKSHEET_SELECTION_DETAILS: ['details'],
  WORD_EXTERNAL_STORIES: ['characters'],
};

function asNote(alert: ResourceAlert, scope: ReadingNote['scope']): ReadingNote {
  const needed = NOTE_PARAMETERS[alert.code] ?? [];
  const params = Object.fromEntries(Object.entries(alert.params ?? {}).filter(([key]) => needed.includes(key)));
  return {
    code: alert.code, severity: alert.severity, scope,
    ...(scope === 'unit' && alert.unit ? { unit: { ...alert.unit } } : {}),
    ...(alert.impact ? { impact: alert.impact } : {}),
    ...(alert.count !== undefined ? { count: alert.count } : {}),
    ...(Object.keys(params).length ? { params } : {}),
  };
}

function stripTrailingImagePrompt(verify: string): string {
  return verify.replace(/;\s*(?:read|verify|inspect)\b[^;]*$/iu, '');
}

function withImageHint(note: ReadingNote, options: ImageGuidance, noTextPages?: readonly number[]): ReadingNote {
  const rendered = POLICIES.get(note.code)?.text?.(note);
  if (note.code === 'PDF_NO_NATIVE_TEXT' || rendered && typeof rendered !== 'string') {
    return imageGuidance(note, options, noTextPages);
  }
  return note;
}

export function noteText(note: ReadingNote, identifyUnit = false): string | undefined {
  const text = POLICIES.get(note.code)?.text?.(note);
  if (!text) {
    return undefined;
  }
  if (note.units) {
    const range = pageRanges(note.units.indices);
    const prefix = `${unitPlural(note.units.kind)} ${range}: `;
    if (typeof text === 'string') {
      return prefix + text;
    }
    if (note.params?.imageVisible === true && (note.units.kind === 'slide' || note.units.kind === 'page')) {
      return `${prefix}${stripTrailingImagePrompt(text.verify)}; ${note.units.kind} images already in context`;
    }
    return note.units.kind === 'slide' || note.units.kind === 'page'
      ? `${prefix}${text.verify} - view="image", pages="${textParam(note, 'unseenPages') ?? pageSelectionArg(note.units.indices)}"`
      : `${prefix}${text.verify}`;
  }
  const located = note.unit ? `${note.unit.kind} ${note.unit.index}: ` : '';
  if (typeof text === 'string') {
    return located + text;
  }
  if (note.params?.imageVisible === true && (note.unit?.kind === 'slide' || note.unit?.kind === 'page')) {
    return `${located}${stripTrailingImagePrompt(text.verify)}; ${note.unit.kind} image already in context`;
  }
  return note.unit?.kind === 'slide' || note.unit?.kind === 'page'
    ? `${identifyUnit ? located : ''}${text.verify} - view="image", pages="${note.unit.index}"`
    : `${located}${text.verify}`;
}

export interface NoteWindows extends ImageGuidance {
  selected?: (range: { start: number; end: number }) => boolean;
  first: number;
  last: number;
  units?: ReadingUnits;
  part?: ReadingPart;
  showDocument: boolean;
  showFormulaLegend?: boolean;
}

function matchesWindow(alert: ResourceAlert, window: NoteWindows, visibleUnits: ReadonlySet<number>): boolean {
  const { part, units } = window;
  if (part && alert.unit) {
    if (part.kind !== alert.unit.kind || part.index !== alert.unit.index) {
      return false;
    }
    if (alert.lines?.length) {
      return alert.lines.some(range => window.selected?.(range) ?? rangeInWindow(range, window.first, window.last));
    }
    return true;
  }
  if (alert.lines?.some(range => window.selected?.(range) ?? rangeInWindow(range, window.first, window.last))) {
    return true;
  }
  return !!alert.unit && alert.unit.kind === units?.kind && visibleUnits.has(alert.unit.index);
}

function located(alert: ResourceAlert): boolean {
  return Boolean(alert.unit || alert.lines?.length);
}

function condition(alert: ResourceAlert): string {
  const identity = [alert.code, alert.impact ?? null, alert.params?.condition ?? null];
  return alert.code.startsWith('EBOOK_')
    ? JSON.stringify([...identity, alert.source ?? null, alert.params?.elements ?? null])
    : JSON.stringify(identity);
}

function groupKey(alert: ResourceAlert): string {
  if (alert.unit) {
    return JSON.stringify([condition(alert), alert.unit.kind, alert.unit.index]);
  }
  return JSON.stringify([condition(alert), alert.lines ?? null, alert.params ?? null]);
}

function mergeAlerts(first: ResourceAlert, next: ResourceAlert): ResourceAlert {
  const count = first.count !== undefined || next.count !== undefined
    ? (first.count ?? 0) + (next.count ?? 0)
    : undefined;
  const lines = mergeRanges([...(first.lines ?? []), ...(next.lines ?? [])]);
  const severity = [first.severity, next.severity].includes('error') ? 'error'
    : [first.severity, next.severity].includes('warning') ? 'warning'
    : first.severity;
  return {
    ...first, severity,
    ...(count !== undefined ? { count } : {}),
    ...(lines.length ? { lines } : {}),
  };
}

function pageNote(alerts: readonly ResourceAlert[], pages: number[], context: NoteContext): ResourceAlert | undefined {
  const first = alerts[0];
  if (!first) {
    return undefined;
  }
  if (context.part?.kind === 'page') {
    return alerts.find(alert => alert.unit?.index === context.part!.index);
  }
  return {
    ...first,
    unit: undefined,
    count: pages.length || undefined,
    params: {
      ...(pages.length ? { pages: pageRanges(pages) } : {}),
      ...(context.unitTotal !== undefined ? { pageTotal: context.unitTotal } : {}),
    },
  };
}

interface ScopedAlert {
  alert: ResourceAlert;
  scope: ReadingNote['scope'];
}

export interface NotePool {
  groups: ScopedAlert[];
  diagnostics: number;
  noTextPages?: number[];
}

export function prepareNotes(alerts: readonly ResourceAlert[], context: NoteContext): NotePool {
  const groups = new Map<string, ScopedAlert>();
  const noTextPages: ResourceAlert[] = [];
  const word = isWord(context.format);
  const applicable = (alert: ResourceAlert) => {
    const policy = POLICIES.get(alert.code);
    return policy?.audience === 'reader' && (!policy.applies || policy.applies(alert, context))
      && !(word && alert.impact === 'none') ? policy : undefined;
  };
  const withLocation = new Set(alerts.filter(alert => located(alert) && applicable(alert)).map(condition));
  let diagnosticsCount = 0;
  for (const alert of alerts) {
    if (alert.code === 'PDF_NO_NATIVE_TEXT') {
      noTextPages.push(alert);
      continue;
    }
    const hasLocation = located(alert);
    if (POLICIES.get(alert.code)?.audience === 'header') {
      continue;
    }
    const policy = applicable(alert);
    if (!policy || (!hasLocation && (policy.scope === 'unit' || withLocation.has(condition(alert))))) {
      diagnosticsCount += 1;
      continue;
    }
    const key = groupKey(alert);
    const existing = groups.get(key);
    if (existing) {
      existing.alert = mergeAlerts(existing.alert, alert);
      continue;
    }
    const wordGroup = word && wordMaterial(alert) && !alert.unit && !!alert.count;
    const scope = policy.scope === 'unit' || (policy.scope === 'located' && hasLocation && !wordGroup)
      ? 'unit' : 'document';
    groups.set(key, { alert, scope });
  }
  const pages = [...new Set(noTextPages.flatMap(alert => alert.unit?.kind === 'page' ? [alert.unit.index] : []))]
    .sort((a, b) => a - b);
  const aggregated = pageNote(noTextPages, pages, context);
  if (aggregated) {
    groups.set('PDF_NO_NATIVE_TEXT', { alert: aggregated, scope: context.part?.kind === 'page' ? 'unit' : 'document' });
  }
  const entries = [...groups.values()].sort((a, b) => readingAlertPriority(a.alert) - readingAlertPriority(b.alert));
  return {
    groups: entries,
    ...(pages.length && { noTextPages: pages }),
    diagnostics: diagnosticsCount,
  };
}

type NoteSource = Pick<WindowCandidate, 'source' | 'part' | 'facts' | 'units' | 'route' | 'diagnosticsRoute' | 'alerts'>;

export function readingNotes(reading: NoteSource, seen?: SeenNotice): NotePool {
  const { source, part, route, diagnosticsRoute } = reading;
  const pool = prepareNotes(reading.alerts, { format: source.format, part,
    unitTotal: reading.facts.unitTotal ?? reading.units?.total });
  if (!seen) return pool;
  const diagnostics = omittedLine({ notes: 0, diagnostics: pool.diagnostics, diagnosticsRoute }, true);
  if (diagnostics && seen(route, diagnostics)) pool.diagnostics = 0;
  pool.groups = pool.groups.filter(({ alert, scope }) => {
    if (scope !== 'document' || alert.code !== 'WORD_EXTERNAL_STORIES') return true;
    const text = noteLine(asNote(alert, scope));
    return !text || !seen(route, text);
  });
  return pool;
}

function higherSeverity(first: string, next: string): string {
  if (first === 'error' || next === 'error') return 'error';
  if (first === 'warning' || next === 'warning') return 'warning';
  return first;
}

function aggregateCrossUnitNotes(notes: readonly ReadingNote[]): ReadingNote[] {
  const decodingByPage = new Map<number, number>();
  for (const note of notes) {
    if (note.unit?.kind === 'page' && PDF_DECODING_NOTES.has(note.code)) {
      decodingByPage.set(note.unit.index, (decodingByPage.get(note.unit.index) ?? 0) + 1);
    }
  }
  const keyFor = (note: ReadingNote): string | undefined => {
    if (note.scope !== 'unit' || !note.unit || !AGGREGATABLE_UNIT_KINDS.has(note.unit.kind)) {
      return undefined;
    }
    if (note.unit.kind === 'page' && PDF_DECODING_NOTES.has(note.code)
      && (decodingByPage.get(note.unit.index) ?? 0) >= 2) {
      return undefined;
    }
    return JSON.stringify([note.code, note.unit.kind, note.impact ?? null, note.params ?? null]);
  };
  const grouped = new Map<string, ReadingNote[]>();
  for (const note of notes) {
    const key = keyFor(note);
    if (!key) continue;
    const list = grouped.get(key) ?? [];
    list.push(note);
    grouped.set(key, list);
  }
  const emitted = new Set<string>();
  const result: ReadingNote[] = [];
  for (const note of notes) {
    const key = keyFor(note);
    if (!key) {
      result.push(note);
      continue;
    }
    if (emitted.has(key)) continue;
    const members = grouped.get(key)!;
    const indices = [...new Set(members.map(member => member.unit!.index))].sort((a, b) => a - b);
    if (indices.length < 2) {
      result.push(note);
      continue;
    }
    emitted.add(key);
    let count: number | undefined;
    let severity = members[0]!.severity;
    for (const member of members) {
      if (member.count !== undefined) count = (count ?? 0) + member.count;
      severity = higherSeverity(severity, member.severity);
    }
    const { unit: _unit, ...rest } = members[0]!;
    result.push({
      ...rest,
      severity,
      units: { kind: members[0]!.unit!.kind, indices },
      ...(count !== undefined ? { count } : {}),
    });
  }
  return result;
}

// Scope and budget each leaf before combining unit notes. A shared notice
// always carries its page/slide address, even for just one affected page.
export function sharedPageNotes(selections: ReadingNote[][], options: ImageGuidance): string[] {
  const lifted: ReadingNote[] = [];
  for (const selection of selections) {
    const local: ReadingNote[] = [];
    for (const note of selection) {
      if (note.unit?.kind !== 'page' && note.unit?.kind !== 'slide') local.push(note);
      else if (selections.length === 1) local.push(withImageHint(note, options));
      else lifted.push(note);
    }
    selection.splice(0, selection.length, ...local);
  }
  return formatNoteLines(aggregateCrossUnitNotes(lifted).map(note => withImageHint(note, options)), true);
}

export function notesInWindow(pool: NotePool, window: NoteWindows): ReadingNote[] {
  const visibleUnits = new Set(window.units?.spans.map(span => span.unit));
  const merged = new Map<string, ReadingNote>();
  const ordered: ReadingNote[] = [];
  for (const { alert, scope } of pool.groups) {
    let visible: boolean;
    if (isQueryScopedNote(alert.code)) {
      visible = true;
    } else if (alert.code === FORMULA_LEGEND_NOTE_CODE) {
      visible = window.showFormulaLegend ?? true;
    } else {
      visible = scope === 'document' ? window.showDocument
        : matchesWindow(alert, window, visibleUnits);
    }
    if (!visible) continue;
    const note = asNote(alert, scope);
    const key = JSON.stringify([note.code, note.scope, note.unit ?? null, note.impact ?? null, note.params ?? null]);
    const existing = merged.get(key);
    if (existing) {
      if (existing.count !== undefined || note.count !== undefined) {
        existing.count = (existing.count ?? 0) + (note.count ?? 0);
      }
      existing.severity = higherSeverity(existing.severity, note.severity);
      continue;
    }
    merged.set(key, note);
    ordered.push(note);
  }
  const result = window.part ? ordered : aggregateCrossUnitNotes(ordered);
  return result.map(note => withImageHint(note, window, pool.noTextPages));
}

type OmittedNotes = Pick<ReadingOmissions, 'notes' | 'diagnostics' | 'diagnosticsRoute'>;

const PDF_DECODING_NOTES = new Set([
  'PDF_REPLACEMENT_CHARACTERS',
  'PDF_CONTROL_CHARACTERS',
  'PDF_NONCHARACTERS',
  'PDF_UNICODE_MAPPING_ERRORS',
  'PDF_FONT_ENCODING_UNVERIFIED',
]);

function decodingPart(note: ReadingNote): string {
  switch (note.code) {
    case 'PDF_REPLACEMENT_CHARACTERS':
      return `${counted(note, 'U+FFFD character', 'U+FFFD characters')}`;
    case 'PDF_CONTROL_CHARACTERS':
      return `${counted(note, 'control character', 'control characters')} as \\uXXXX`;
    case 'PDF_NONCHARACTERS':
      return `${counted(note, 'Unicode noncharacter', 'Unicode noncharacters')} as \\uXXXX`;
    case 'PDF_UNICODE_MAPPING_ERRORS':
      return `${counted(note, 'uncertain Unicode mapping', 'uncertain Unicode mappings')}`;
    case 'PDF_FONT_ENCODING_UNVERIFIED':
      return `${counted(note, 'text position', 'text positions')} with unresolved font codes (${unknownGlyph}) or questionable Unicode declarations`;
    default:
      return note.code;
  }
}

function noteLine(note: ReadingNote, identifyUnit = false): string | undefined {
  const text = noteText(note, identifyUnit);
  return text ? `(Note: ${text})` : undefined;
}

function graphicCoveredByScan(note: ReadingNote, notes: readonly ReadingNote[]): string | undefined {
  if (note.code !== 'PDF_VISUAL_GRAPHICS_PRESENT') return;
  const pages = note.units?.indices ?? (note.unit ? [note.unit.index] : []);
  if (!pages.length) return;
  const covered = notes.some(other => {
    if (other.code !== 'PDF_NO_NATIVE_TEXT') return false;
    if (other.unit) return pages.length === 1 && other.unit.index === pages[0];
    if (other.units) {
      const scans = new Set(other.units.indices);
      return pages.every(page => scans.has(page));
    }
    return !!other.count && other.count === other.params?.pageTotal;
  });
  if (covered) return '(Note: Graphics on ' + (pages.length === 1 ? 'page ' : 'pages ') + pageRanges(pages) + ')';
}

function formatNoteLines(notes: readonly ReadingNote[], identifyUnit = false): string[] {
  const decodingByPage = new Map<number, ReadingNote[]>();
  for (const note of notes) {
    if (note.unit?.kind === 'page' && PDF_DECODING_NOTES.has(note.code)) {
      const list = decodingByPage.get(note.unit.index) ?? [];
      list.push(note);
      decodingByPage.set(note.unit.index, list);
    }
  }
  const emittedPages = new Set<number>();
  const lines: string[] = [];
  for (const note of notes) {
    if (note.unit?.kind === 'page' && PDF_DECODING_NOTES.has(note.code)) {
      const group = decodingByPage.get(note.unit.index)!;
      if (group.length >= 2) {
        if (emittedPages.has(note.unit.index)) continue;
        emittedPages.add(note.unit.index);
        const summary = group.map(decodingPart).join(', ');
        const allVisible = group.every(item => item.params?.imageVisible === true);
        lines.push(allVisible
          ? `(Note: page ${note.unit.index} has text decoding issues (${summary}); page image already in context)`
          : `(Note: page ${note.unit.index} has text decoding issues (${summary}); verify the page image - view="image", pages="${note.unit.index}")`);
        continue;
      }
    }
    const line = graphicCoveredByScan(note, notes) ?? noteLine(note, identifyUnit);
    if (line) lines.push(line);
  }
  return lines;
}

function omittedLine(omitted: OmittedNotes, includeDiagnostics: boolean): string | undefined {
  const counts = [];
  if (omitted.notes) counts.push(`${omitted.notes} more note${omitted.notes === 1 ? '' : 's'}`);
  if (includeDiagnostics && omitted.diagnosticsRoute && omitted.diagnostics) {
    counts.push(`${omitted.diagnostics} diagnostic${omitted.diagnostics === 1 ? '' : 's'}`);
  }
  if (!counts.length) {
    return undefined;
  }
  const route = omitted.diagnosticsRoute ? `: ${resourceRoute(omitted.diagnosticsRoute)}` : '';
  return `(+${counts.join(', ')}${route})`;
}

export function renderNotes(notes: readonly ReadingNote[], omitted: OmittedNotes, includeDiagnostics = true): string[] {
  const result = formatNoteLines(notes);
  const rest = omittedLine(omitted, includeDiagnostics);
  return rest ? [...result, rest] : result;
}

export function selectNotes(
  eligible: readonly ReadingNote[],
  diagnosticsCount: number,
  diagnosticsRoute: string | undefined,
  characters: number = NOTES_CHARACTERS,
  includeDiagnostics = true,
  explore?: readonly { route: string }[],
): { notes: ReadingNote[]; omitted: Omit<ReadingOmissions, 'related'> } {
  const cap = Math.min(characters, NOTES_CHARACTERS);
  const notes: ReadingNote[] = [];
  const listed = explore?.some(item => item.route === diagnosticsRoute);
  const omitted = { notes: eligible.length, diagnostics: diagnosticsCount,
    ...(diagnosticsRoute && !listed ? { diagnosticsRoute } : {}) };
  for (const note of eligible) {
    if (notes.length === NOTES_LIMIT) {
      break;
    }
    const candidate = [...notes, note];
    const rendered = renderNotes(candidate, { ...omitted, notes: omitted.notes - 1 }, includeDiagnostics);
    const total = codePointLength(rendered.join('\n'));
    if (total <= cap) {
      notes.push(note);
      omitted.notes -= 1;
    }
  }
  return { notes, omitted };
}


export function resultNotes(
  alerts: readonly ResourceAlert[],
  format: string,
): ReadingNote[] {
  const pool = prepareNotes(alerts, { format });
  const notes = aggregateCrossUnitNotes(pool.groups.map(({ alert, scope }) => asNote(alert, scope)));
  return selectNotes(notes.map(note => withImageHint(note, {}, pool.noTextPages)), 0, undefined).notes;
}
