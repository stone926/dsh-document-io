import type { ReadingNote, ReadingPart } from '../read-window-types.js';
import { TABLE_COORDINATE_LEGEND } from '../table-semantics.js';
import { displayRoute } from '../resource-uri.js';
import type { ResourceAlert } from '../resource-types.js';
import { delimitedFormulaLegend, formulaLegend, formulaOrigin } from '../formula-legend.js';
import { isPresentation } from '../document-formats.js';
import { pdfUnknownGlyphMarker } from '../pdf/pdf-native-glyph-readings.js';
import { sheetReference } from '../view/worksheet-reference.js';
import { escapeLine, quote, truncate } from './escape.js';

const unknownGlyph = pdfUnknownGlyphMarker('…');

export interface NoteContext {
  format: string;
  part?: ReadingPart;
  unitTotal?: number;
}

export type NoteAction = 'image' | 'assets' | 'evidence';
interface ActionNote { action: NoteAction; text: string; detail?: string }
type NoteText = (note: ReadingNote) => string | ActionNote;
const onImage = (text: string): ActionNote => ({ action: 'image', text });
const evidence = (text: string, detail: string): ActionNote => ({ action: 'evidence', text, detail });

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

export function textParam(note: ReadingNote, parameter: string): string | undefined {
  const value = note.params?.[parameter];
  return typeof value === 'string' ? value : undefined;
}

export function numberParam(note: ReadingNote, parameter: string): number | undefined {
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
  const sheet = textParam(note, 'sheet');
  const visibility = textParam(note, 'visibility');
  const rows = numberParam(note, 'rows'), columns = numberParam(note, 'columns');
  const { defaultRowsHidden, defaultColumnsHidden, worksheetFilterRemoved } = note.params ?? {};
  const sentences: string[] = [];
  if (visibility === 'hidden' || visibility === 'veryHidden') {
    sentences.push(`${sheet ? 'Sheet ' + quote(sheet) : 'The selected worksheet'} is ${visibility === 'hidden' ? 'hidden' : 'very hidden'} in the source workbook`);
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
  const body = sentences.join('. ') || 'The worksheet image includes saved hidden content';
  return sheet && visibility !== 'hidden' && visibility !== 'veryHidden' ? 'Sheet ' + quote(sheet) + ': ' + body : body;
}

function outsideTableMarker(alert: ResourceAlert, context: NoteContext): boolean {
  return !(isPresentation(context.format) && alert.source?.startsWith('#/tables/') && alert.lines?.length);
}

export const wordMaterial = (alert: ResourceAlert) => alert.impact === 'blocking' || alert.impact === 'degraded';
const pdfDecoding = reader('located', note => onImage(decodingPart(note)));
const mathGap = reader('located', formulasPartial);
const mathUnread = reader('located', formulasUnread);
const wordMathGap = reader('document', formulasPartial, wordMaterial);
const fontGap = reader('located', note => {
  const message = counted(note, 'unmapped character', 'unmapped characters') + ' marked [U+XXXX]';
  return note.unit?.kind === 'page' || note.units?.kind === 'page' ? onImage(message) : message;
});

const QUERY_SCOPED_NOTE_CODES: ReadonlySet<string> = new Set([
  'SEARCH_UNREAD_SHEET_MATCH',
  'SEARCH_SCANNED_SHEETS',
  'SEARCH_WORKBOOK_PROJECTION',
]);

export { FORMULA_LEGEND_NOTE_CODE } from '../formula-legend.js';

export function isQueryScopedNote(code: string): boolean {
  return QUERY_SCOPED_NOTE_CODES.has(code);
}

const POLICY: Readonly<Record<string, Policy>> = {
  COVERAGE_LAYERS: diagnostics,
  OFFICE_SUBPROCESS_DISABLED: diagnostics,
  LEGACY_NORMALIZATION: header,
  WORD_NORMALIZED_SOURCE: header,
  WORD_LAYOUT_WARNING: header,
  WORD_CURRENT_CONTENT_VIEW: header,

  PDF_NO_NATIVE_TEXT: reader('document', () => onImage('no extractable text')),
  OFFICE_MISSING_FONTS: reader('document', note => {
    const fonts = textParam(note, 'fonts');
    return fonts
      ? `Fonts not installed and substituted: ${escapeLine(truncate(fonts, 240), { embedded: true })}`
      : 'Some requested fonts are not installed and were substituted';
  }),
  PDF_REPLACEMENT_CHARACTERS: pdfDecoding,
  PDF_UNICODE_MAPPING_ERRORS: pdfDecoding,
  PDF_PUA_UNMAPPED: fontGap,
  TEXT_PUA_UNDECODED: fontGap,
  PDF_NONCHARACTERS: pdfDecoding,
  PDF_CONTROL_CHARACTERS: pdfDecoding,
  PDF_INLINE_GRAPHICS: reader('located', () => onImage('[graphic] may contain text or symbols')),
  PDF_VISUAL_GRAPHICS_PRESENT: reader('located', () => onImage('graphics outside the text layer')),
  PDF_VECTOR_GEOMETRY_INCOMPLETE: reader('located', () => onImage('vector analysis incomplete')),
  PDF_SPARSE_TEXT_OVER_IMAGE: reader('located', note => {
    const percent = numberParam(note, 'percent');
    const low = numberParam(note, 'minPercent'), high = numberParam(note, 'maxPercent');
    const coverage = percent ?? (low && high ? low + '–' + high : undefined);
    return onImage('sparse text over ' + (note.units ? 'images' : 'an image') + (coverage ? ' (' + coverage + '% coverage)' : ''));
  }),
  PDF_FONT_ENCODING_UNVERIFIED: pdfDecoding,
  PDF_EMPHASIS_ALTERNATE: reader('located', note =>
    onImage(counted(note, 'emphasis dot conflicts', 'emphasis dots conflict') + ' with ActualText')),
  PDF_SCANNED_TEXT_LAYER: reader('located', () => onImage('scan with a text layer. Verify numbers and symbols')),
  SEARCH_UNREAD_SHEET_MATCH: reader('document', note => {
    const sheet = textParam(note, 'sheet');
    return sheet
      ? `Unsearched sheet. Read with range=${quote(sheetReference(sheet))}`
      : 'A matching worksheet is hidden or not selected in this reading';
  }),
  SEARCH_SCANNED_SHEETS: reader('document', note => {
    const scanned = numberParam(note, 'scanned');
    const total = numberParam(note, 'total');
    const unread = numberParam(note, 'unread');
    return scanned !== undefined && total !== undefined
      ? 'Searched ' + scanned + '/' + total + ' sheets · ' + (unread ?? Math.max(0, total - scanned))
        + ' outside scope · content="all"'
      : 'Hidden or unselected sheets outside scope · content="all"';
  }),
  SEARCH_WORKBOOK_PROJECTION: reader('document', () =>
    'Search covers displayed records and previews. Full cells in worksheet JSON'),
  PPTX_OLE_SLIDE_UNVERIFIED: reader('unit', () => onImage(
    'original PPT equations unmatched after conversion')),
  PPT_SOURCE_SYMBOL_CONFLICT: reader('unit', () => onImage(
    'original and converted PowerPoint font bindings disagree')),
  PPT_BULLET_SYMBOL_UNMAPPED: reader('unit', note =>
    `${counted(note, 'unresolved bullet symbol uses', 'unresolved bullet symbols use')} a plain list marker`),
  TABLE_COORDINATE_LEGEND: reader('located', () => TABLE_COORDINATE_LEGEND),
  TABLE_OVERLAY_SHAPES: reader('located', () => onImage(
    'drawings overlap the table')),
  TABLE_OVERLAP_DETECTED: reader('located', () => onImage(
    'overlapping tables')),
  PPT_PREVIEW_TEXT: reader('located', () => 'Equation preview text · scripts from placement'),
  PPTX_VISUAL_DETAIL: reader('located', () => onImage('visual details outside the text')),
  PPTX_DIAGRAM_LAYOUT: reader('unit', () => onImage(
    'check diagram connections')),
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
    ? onImage('Table cells or spans unverified')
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
  SOURCE_SLIDE_HIDDEN: reader('unit', () => 'hidden in the source presentation'),
  WORKSHEET_HIDDEN_CONTENT: reader('document', worksheetRevealed),
  WORKSHEET_HIDDEN_ROWS_EXCLUDED: reader('document', note => {
    const rows = numberParam(note, 'rows') ?? 0;
    const cols = numberParam(note, 'columns') ?? 0;
    const parts: string[] = [];
    if (rows) parts.push(`${rows} hidden/filtered ${rows === 1 ? 'row' : 'rows'}`);
    if (cols) parts.push(`${cols} hidden ${cols === 1 ? 'column' : 'columns'}`);
    return `Excluded ${parts.join(' and ') || 'hidden content'}; pass content="all" to include them`;
  }),
  DELIMITED_FORMULA_LEGEND: reader('document', note => delimitedFormulaLegend(note.params?.recalculated === true)),
  WORKBOOK_FORMULA_ORIGIN: reader('located', note =>
    formulaOrigin({ recalculated: note.params?.recalculated === true, converted: note.params?.converted === true })),
  WORKBOOK_FORMULA_LEGEND: reader('located', note =>
    formulaLegend({ recalculated: note.params?.recalculated === true, converted: note.params?.converted === true })),
  WORD_DRAWING_PREVIEW: reader('located', note => {
    const route = textParam(note, 'route');
    return route ? 'Isolated drawing · read_image ' + displayRoute(route, 'read_image') : 'Isolated drawing';
  }),
  WORKSHEET_DRAWING_PREVIEW: reader('located', note => {
    const route = textParam(note, 'route');
    const label = note.params?.estimated ? 'Estimated drawing area' : 'Drawing area';
    return route ? label + ' · read_image ' + displayRoute(route, 'read_image') : label;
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
    + 'See index.txt'),
  WORD_ORIGINAL_BINARY_SOURCE: reader('document', () =>
    'Original DOC main story with selected fields and previews. Superscripts and subscripts may be flattened. Revision visibility unverified'),
  WORD_IMAGE_ONLY_TEXT: reader('document', () =>
    'No usable source text'),
  WORD_EXTERNAL_STORIES: reader('document', note => {
    const characters = numberParam(note, 'characters');
    const amount = characters === undefined ? '' : ` (${characters} reading character${characters === 1 ? '' : 's'})`;
    return `${counted(note, 'story is', 'stories are')} outside the body reading${amount}`;
  }),
  DRAWING_CONTENT_UNSUPPORTED: reader('document', () =>
    'Drawing text and geometry may be incomplete', wordMaterial),
  DOC_NOTE_UNMAPPED: reader('located', () => 'Note text unavailable'),
  DOC_FORMATTING_PARTIAL: reader('document', () => 'Some text formatting is unverified'),
  DOC_BINARY_OTHER_STORIES: reader('document', () =>
    'Other DOC stories remain in the source streams', wordMaterial),
  DOC_INLINE_OBJECT_UNMAPPED: reader('document', note =>
    `${counted(note, 'inline object was', 'inline objects were')} retained as source evidence`,
  wordMaterial),
  WORD_EQUATION_ADJACENT_TEXTBOX: reader('located', () => 'Grouped equation beside separate text boxes. Check page layout'),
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

  SLIDE_REGION: reader('document', note => note.params?.overlay
    ? 'Declared table frame with overlapping layers. Cells may extend beyond it'
    : 'Declared table frame. Cells may extend beyond it'),
  TABLE_GEOMETRY_UNVERIFIED: reader('unit', () => onImage("the table's position on the slide could not be verified")),
  TABLE_STRUCTURE_UNVERIFIED: reader('located', () => onImage('table structure is unverified'), outsideTableMarker),
  TABLE_IMAGE_CELLS: reader('located', note =>
    onImage(`${counted(note, 'table cell contains', 'table cells contain')} visual content`), outsideTableMarker),
  TABLE_VISUAL_ONLY: reader('located', () =>
    onImage('table interpretation requires the source image'), outsideTableMarker),
  TABLE_NATIVE_RECONSTRUCTION: reader('located', () =>
    onImage('table rows reconstructed from native characters')),
  TABLE_SPAN_OVERLAP_REPAIRED: reader('located', () =>
    onImage('overlapping table spans repaired')),

  EBOOK_ACTIVE_CONTENT_OMITTED: reader('located', note => {
    const elements = textParam(note, 'elements');
    return elements ? `embedded elements were omitted (${quote(elements, 60)})`
      : 'active or embedded content was omitted';
  }, alert => alert.params?.scriptOnly !== true),
  WORD_EMBEDDED_SOURCE_EXPORT_FAILED: reader('document', () => evidence('An embedded source could not be exported', 'issues.json')),
  WORD_EVIDENCE_EXPORT_FAILED: reader('document', () => evidence('Some source evidence could not be exported', 'issues.json')),
  WORD_PREVIEW_EXPORT_FAILED: reader('document', () => evidence('Some picture previews could not be exported', 'assets.json')),
  OPTIONAL_ASSET_UNAVAILABLE: reader('document', () => evidence('Some assets could not be exported', 'assets.json')),
  PDF_PAGE_SELECTION: reader('document', () => 'Copied pages. Bookmarks, forms, signatures and cross-page links may change'),
  WORD_LINK_TARGET_UNRESOLVED: reader('document', note => counted(note, 'Word hyperlink target could not be verified',
    'Word hyperlink targets could not be verified')),
  PDF_STRUCTURE_INCOMPLETE: reader('document', () => 'Some PDF bookmarks, fields or annotations could not be inspected'),
  ASSETS_OMITTED: reader('document', note => ({
    action: 'assets', text: counted(note, 'image asset was', 'image assets were') + ' not exported',
  })),
  EBOOK_EXPORT_SOURCE_HTML_UNAVAILABLE: reader('document', () =>
    'The original HTML of a selected chapter is missing; its exported file contains a diagnostic'),
  EBOOK_EXPORT_RESOURCE_UNAVAILABLE: reader('document', () =>
    evidence('A resource is missing from the offline book', 'ebook-chapters.json')),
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
  EBOOK_IMAGE_UNAVAILABLE: reader('located', () => 'Some embedded images are unavailable; see issues.txt'),
  EBOOK_MEDIA_STATIC_PLACEHOLDER: diagnostics,
  EBOOK_MULTIPLE_RENDITIONS: reader('document', () =>
    'Only the selected package rendition is included in this reading'),
};

const DIAGNOSTIC_CODES = [
  'CFB_METADATA_RECOVERED', 'CFB_TAIL_PADDED', 'CONDITIONAL_TABLE_STYLE_UNRESOLVED', 'DOCX_INLINE_AUDIT',
  'DOC_BOOKMARK_CANDIDATES_DEGRADED', 'DOC_BOOKMARK_CANDIDATES_TRUNCATED', 'DOC_BOOKMARK_ENDPOINT_TIE',
  'DOC_BOOKMARK_PREPARATION_UNAVAILABLE', 'DOC_EQ_NESTED_COMPOSITION_UNPROVED', 'DOC_EQ_NESTED_PREFIX_STYLE_UNSUPPORTED',
  'DOC_BINARY_READING_LIMITATIONS', 'DOC_BINARY_TEXT_UNAVAILABLE', 'DOC_CFB_RECOVERY',
  'DOC_COMPRESSED_ENCODING_UNVERIFIED', 'DOC_FIELD_BINDING_UNAVAILABLE', 'DOC_FIELD_CONTROL_INVALID',
  'DOC_FIELD_PICTURE_UNAVAILABLE', 'DOC_FIELD_SOURCE_EVIDENCE', 'DOC_FIELD_STORY_BOUNDARY',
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

export const POLICIES = new Map<string, Policy>([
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
  SYMBOL_PUA_CONFLICT: ['selected', 'alternatives'],
  DELIMITED_FORMULA_LEGEND: ['recalculated'],
  WORKBOOK_FORMULA_LEGEND: ['recalculated', 'converted'],
  WORKBOOK_FORMULA_ORIGIN: ['recalculated', 'converted'],
  WORKSHEET_HIDDEN_CONTENT: ['sheet', 'visibility', 'rows', 'columns', 'defaultRowsHidden', 'defaultColumnsHidden', 'worksheetFilterRemoved'],
  WORKSHEET_HIDDEN_ROWS_EXCLUDED: ['rows', 'columns'],
  SLIDE_REGION: ['overlay'],
  WORD_DRAWING_PREVIEW: ['route'],
  WORKSHEET_DRAWING_PREVIEW: ['route', 'estimated'],
  WORKSHEET_SELECTION_DETAILS: ['details'],
  WORD_EXTERNAL_STORIES: ['characters'],
};

export function asNote(alert: ResourceAlert, scope: ReadingNote['scope']): ReadingNote {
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

export const PDF_DECODING_NOTES = new Set([
  'PDF_REPLACEMENT_CHARACTERS',
  'PDF_CONTROL_CHARACTERS',
  'PDF_NONCHARACTERS',
  'PDF_UNICODE_MAPPING_ERRORS',
  'PDF_FONT_ENCODING_UNVERIFIED',
]);

function decodingPart(note: ReadingNote): string {
  switch (note.code) {
    case 'PDF_REPLACEMENT_CHARACTERS':
      return `${counted(note, 'undecoded character', 'undecoded characters')} as U+FFFD`;
    case 'PDF_CONTROL_CHARACTERS':
      return `${counted(note, 'control character', 'control characters')} as \\uXXXX`;
    case 'PDF_NONCHARACTERS':
      return `${counted(note, 'Unicode noncharacter', 'Unicode noncharacters')} as \\uXXXX`;
    case 'PDF_UNICODE_MAPPING_ERRORS':
      return `${counted(note, 'uncertain Unicode mapping', 'uncertain Unicode mappings')}`;
    case 'PDF_FONT_ENCODING_UNVERIFIED':
      return `${counted(note, 'text position', 'text positions')} with unresolved font codes (${unknownGlyph}) or uncertain Unicode`;
    default:
      return note.code;
  }
}
