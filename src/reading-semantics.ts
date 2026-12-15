import type { AlertImpact, AlertParams, AlertUnit, ResourceAlert, SourceAccounting } from './resource-types.js';
import { ebookInformationalCode } from './ebook/ebook-warning-policy.js';

export function emptyReadingImpact(): NonNullable<SourceAccounting['readingImpact']> {
  return { blocking: 0, degraded: 0, 'deferred-visual': 0, none: 0 };
}

const STRUCTURE_LOSS_CODES = new Set([
  'SYMBOL_PUA_UNMAPPED',
  'MATH_SOURCE_EMPTY',
  'MATH_OBJECT_NOT_DECODED',
  'TABLE_STRUCTURE_UNVERIFIED',
  'TABLE_GEOMETRY_UNVERIFIED',
]);
const VISUAL_ONLY_CODES = new Set(['TABLE_VISUAL_ONLY', 'TABLE_IMAGE_CELLS', 'PDF_NO_NATIVE_TEXT', 'PDF_SPARSE_TEXT_OVER_IMAGE']);

const DEGRADED_CODES = new Set([
  'PPT_BULLET_SYMBOL_UNMAPPED',
  'PPT_SOURCE_SYMBOL_CONFLICT',
  'SYMBOL_PUA_CONFLICT',
  'SYMBOL_PUA_UNMAPPED',
  'TEXT_PUA_UNDECODED',
  'PDF_PUA_UNMAPPED',
  'PDF_REPLACEMENT_CHARACTERS',
  'PDF_CONTROL_CHARACTERS',
  'PDF_NONCHARACTERS',
  'PDF_UNICODE_MAPPING_ERRORS',
  'PDF_FONT_ENCODING_UNVERIFIED',
  'PDF_EMPHASIS_ALTERNATE',
  'MATH_SOURCE_EMPTY',
  'MATH_SOURCE_UNRESOLVED',
  'MATH_OBJECT_PARTIAL',
  'MATH_OBJECT_NOT_DECODED',
  'TABLE_STRUCTURE_UNVERIFIED',
  'TABLE_SPAN_OVERLAP_REPAIRED',
  'TABLE_FORMULA_CELLS_ATTACHED',
  'TABLE_OVERLAY_SHAPES',
  'TABLE_OVERLAP_DETECTED',
  'PPTX_OLE_SLIDE_UNVERIFIED',
  'PPTX_EMBEDDED_WORD_LIMIT',
  'PPTX_EMBEDDED_WORD_PARTIAL',
  'PPTX_EMBEDDED_WORD_UNAVAILABLE',
  'PPTX_EMBEDDED_DOCUMENT_LIMIT',
  'PPTX_EMBEDDED_DOCUMENT_UNAVAILABLE',
  'EBOOK_FORMULA_UNVERIFIED',
  'EBOOK_NESTED_TABLE_FLATTENED',
  'EBOOK_TABLE_IMAGES_OMITTED',
  'EBOOK_ACTIVE_CONTENT_OMITTED',
  'EBOOK_CONTROL_CHARACTERS_REMOVED',
]);

export function codeImpact(code: string): AlertImpact | undefined {
  if (DEGRADED_CODES.has(code) || code === 'KNOWN_LOSS') {
    return 'degraded';
  }
  return VISUAL_ONLY_CODES.has(code) ? 'deferred-visual' : undefined;
}

export function withCodeImpact(alert: ResourceAlert): ResourceAlert {
  const impact = alert.impact ?? codeImpact(alert.code);
  return impact ? { ...alert, impact } : alert;
}

export function readingAlertPriority(alert: Pick<ResourceAlert, 'code' | 'severity' | 'impact'>): number {
  if (alert.impact === 'blocking' || alert.code === 'KNOWN_LOSS' || alert.code === 'PARTIAL_DOCUMENT'
    || alert.code === 'SEARCH_UNREAD_SHEET_MATCH' || alert.severity === 'error') {
    return 0;
  }
  if (alert.impact === 'degraded' || STRUCTURE_LOSS_CODES.has(alert.code) || alert.code === 'SEARCH_SCANNED_SHEETS') {
    return 1;
  }
  if (VISUAL_ONLY_CODES.has(alert.code)) {
    return 2;
  }
  return alert.severity === 'info' ? 4 : 3;
}

const FALLBACK_CODE = 'EXTRACTION_COVERAGE';
const EBOOK_CODE = /^(EBOOK_[A-Z_]+):\s*/;
const EVIDENCE_CODE = new RegExp(
  '^(SYMBOL_PUA_(?:CONFLICT|DECODED|UNMAPPED)'
  + '|PPT_(?:BULLET_SYMBOL_UNMAPPED|SOURCE_SYMBOL_CONFLICT)'
  + '|TABLE_(?:VISUAL_ONLY|IMAGE_CELLS|GEOMETRY_UNVERIFIED|ASSOCIATION_UNAVAILABLE|OVERLAY_SHAPES|OVERLAP_DETECTED)'
  + '|PPTX_(?:OLE_SLIDE_UNVERIFIED|DIAGRAM_LAYOUT)'
  + '|PPTX_EMBEDDED_(?:WORD|DOCUMENT)_(?:LIMIT|PARTIAL|UNAVAILABLE)'
  + '|MATH_[A-Z_]+|READING_ORDER_[A-Z_]+):',
);
const CODED_SLIDE_PREFIX = /^(?:TABLE_(?:GEOMETRY_UNVERIFIED|OVERLAY_SHAPES|OVERLAP_DETECTED)|PPTX_(?:OLE_SLIDE_UNVERIFIED|DIAGRAM_LAYOUT)|PPTX_EMBEDDED_(?:WORD|DOCUMENT)_(?:PARTIAL|UNAVAILABLE)|MATH_OBJECT_PARTIAL): slide (\d+) /;
const SLIDE_PREFIX = /^Slide ([1-9]\d*): /;
const PAGE_PREFIX = /^Physical page ([1-9]\d*): /;

interface WarningFamily {
  code: string;
  pattern: RegExp;
  counts?: readonly string[];
}

const PPTX_COMPAT_PATTERN = new RegExp(
  String.raw`^PPTX reading normalized (\d+) AlternateContent branch\(es\) and (\d+) Office Math object\(s\) `
  + String.raw`\((\d+) partial math conversion\(s\)\), and detected (\d+) grouped text table\(s\)`,
);

const EXTRACTION_WARNING_FAMILIES: readonly WarningFamily[] = [
  { code: 'COVERAGE_LAYERS', pattern: /^Coverage includes extracted parser content layers/ },
  { code: 'OFFICE_SUBPROCESS_DISABLED', pattern: /^Implicit Office subprocess conversion is disabled/ },
  {
    code: 'PPTX_COMPAT_NORMALIZED',
    pattern: PPTX_COMPAT_PATTERN,
    counts: ['alternateContent', 'officeMath', 'partialMath', 'groupedTables'],
  },
  { code: 'PPTX_COMPAT_FAILED', pattern: /^PPTX (?:AlternateContent|grouped-table) normalization failed/ },
  {
    code: 'WORKBOOK_CACHE_UNVERIFIED',
    pattern: /^(?:Formula caches are saved results|Normalized artifact caches have unverified freshness)/,
  },
  { code: 'WORKBOOK_OBJECTS_UNINTERPRETED', pattern: /^Charts, images, pivots and exact display formatting/ },
  { code: 'OCR_DISABLED', pattern: /^OCR is disabled/ },
  { code: 'NO_STRUCTURAL_TEXT', pattern: /^No structural text was extracted/ },
  { code: 'EMBEDDED_OBJECTS_UNINTERPRETED', pattern: /^Embedded objects are not interpreted/ },
  { code: 'LEGACY_IMPORT_UNVERIFIED', pattern: /^Legacy import\/export may change content/ },
  { code: 'FONT_COVERAGE_UNVERIFIED', pattern: /^Binary missingFonts does not establish font completeness/ },
  { code: 'TABLE_MERGED_CELLS_EXPLICIT', pattern: /^Merged table cells use explicit/ },
  { code: 'DOCX_INLINE_AUDIT', pattern: /^DOCX inline objects have a source coverage audit/ },
  { code: 'PDF_TABLE_REBUILT', pattern: /^PDF serial table\(s\) were rebuilt from PDFium character rows/ },
  { code: 'PDF_FORMULA_TEXT_ONLY', pattern: /^PDF formula-like text is emitted as character-layer text/ },
  {
    code: 'PRESENTATION_SLIDES_TRUNCATED',
    pattern: new RegExp(
      String.raw`^Presentation lists (\d+) source slides; `
      + String.raw`the first (\d+) are recorded in source order and (\d+) are omitted`,
    ),
    counts: ['sourceSlides', 'recordedSlides', 'omittedSlides'],
  },
  {
    code: 'PRESENTATION_SLIDE_MAP_UNAVAILABLE',
    pattern: /^(?:Presentation source slide metadata could not be read|Live PPT source order or hidden-slide metadata)/,
  },
  { code: 'CFB_METADATA_RECOVERED', pattern: /^CFB parser recovered from a metadata defect/ },
  {
    code: 'CFB_TAIL_PADDED',
    pattern: /^The conversion copy adds (\d+) proven-unused CFB tail padding byte\(s\)/,
    counts: ['paddingBytes'],
  },
  {
    code: 'PICTURES_DISCARDED',
    pattern: /^Discarded (\d+) (?:of \d+ prepared picture artifact\(s\)|picture preparation\(s\))/,
    counts: ['discarded'],
  },
];

const GRID_WARNING_FAMILIES: readonly WarningFamily[] = [
  { code: 'NORMALIZED_STYLE_BLANKS', pattern: /^Normalization stored style-only blank cell records/ },
  { code: 'GRID_MERGED_FOLLOWERS', pattern: /^Stored merged follower content remains in cell audit; (\d+) stored values/,
    counts: ['followers'] },
  { code: 'GRID_CELL_PREVIEWS', pattern: /^Long cells have explicitly marked previews/ },
  { code: 'GRID_DRAWING_PREVIEWS', pattern: /^Long drawing paragraphs have explicitly marked previews/ },
  { code: 'GRID_CELL_BUDGET', pattern: /^The selected cell budget retained the leading stored records/ },
];

function familyParams(family: WarningFamily, match: RegExpExecArray): AlertParams | undefined {
  if (!family.counts?.length) {
    return undefined;
  }
  const params: AlertParams = {};
  for (const [index, name] of family.counts.entries()) {
    params[name] = Number(match[index + 1]);
  }
  return params;
}

function familyAlert(
  families: readonly WarningFamily[],
  message: string,
  fallbackCode: string,
): ResourceAlert {
  for (const family of families) {
    const match = family.pattern.exec(message);
    if (!match) {
      continue;
    }
    const params = familyParams(family, match);
    return { code: family.code, message, severity: 'warning', ...(params ? { params } : {}) };
  }
  return { code: fallbackCode, message, severity: 'warning' };
}

function unitOf(kind: AlertUnit['kind'], value: unknown): AlertUnit | undefined {
  const index = typeof value === 'string' ? Number(value) : value;
  return typeof index === 'number' && Number.isSafeInteger(index) && index >= 1 ? { kind, index } : undefined;
}

function messageUnit(message: string): AlertUnit | undefined {
  const slide = SLIDE_PREFIX.exec(message);
  if (slide) {
    return unitOf('slide', slide[1]);
  }
  const page = PAGE_PREFIX.exec(message);
  return page ? unitOf('page', page[1]) : undefined;
}

const LEADING_COUNT = /^([1-9]\d*) /;

function ebookAlert(code: string, message: string): ResourceAlert {
  const count = positiveCount(Number(LEADING_COUNT.exec(message)?.[1]));
  return {
    code,
    message,
    severity: ebookInformationalCode(code) ? 'info' : 'warning',
    ...(count !== undefined ? { count } : {}),
  };
}

interface WorkerEvidence {
  message: string;
  slide?: unknown;
  severity?: string;
  characterCount?: number;
  objectCount?: unknown;
  codePoints?: unknown;
}

function positiveCount(value: unknown): number | undefined {
  return typeof value === 'number' && Number.isSafeInteger(value) && value > 0 ? value : undefined;
}

function parseEvidence(payload: string): WorkerEvidence | undefined {
  try {
    const evidence: unknown = JSON.parse(payload);
    if (evidence && typeof evidence === 'object' && typeof (evidence as WorkerEvidence).message === 'string') {
      return evidence as WorkerEvidence;
    }
  } catch {
  }
  return undefined;
}

function defaultSeverity(code: string): string {
  return code === 'SYMBOL_PUA_DECODED' ? 'info' : 'warning';
}

function evidenceAlert(code: string, evidence: WorkerEvidence): ResourceAlert {
  const unit = unitOf('slide', evidence.slide);
  const slide = Number.isSafeInteger(evidence.slide) ? `Slide ${String(evidence.slide)}: ` : '';
  const characters = evidence.characterCount ? ` (${evidence.characterCount} characters)` : '';
  const codePoints = Array.isArray(evidence.codePoints) ? `; ${evidence.codePoints.join(', ')}` : '';
  const count = positiveCount(evidence.characterCount) ?? positiveCount(evidence.objectCount);
  return {
    code,
    message: `${slide}${evidence.message}${characters}${codePoints}; details in diagnostics.json`,
    severity: evidence.severity ?? defaultSeverity(code),
    ...(unit ? { unit } : {}),
    ...(count !== undefined ? { count } : {}),
  };
}

function codedAlert(code: string, message: string): ResourceAlert {
  const evidence = parseEvidence(message.slice(message.indexOf(':') + 1));
  if (evidence) {
    return evidenceAlert(code, evidence);
  }
  const located = CODED_SLIDE_PREFIX.exec(message);
  const text = located ? message.replace(CODED_SLIDE_PREFIX, 'Slide $1: ') : message;
  const unit = located ? unitOf('slide', located[1]) : undefined;
  return { code, message: text, severity: defaultSeverity(code), ...(unit ? { unit } : {}) };
}

export function extractionAlert(message: string): ResourceAlert {
  const ebook = EBOOK_CODE.exec(message);
  if (ebook) {
    return withCodeImpact(ebookAlert(ebook[1]!, message.slice(ebook[0].length)));
  }
  const code = EVIDENCE_CODE.exec(message)?.[1];
  if (code) {
    return withCodeImpact(codedAlert(code, message));
  }
  const alert = familyAlert(EXTRACTION_WARNING_FAMILIES, message, FALLBACK_CODE);
  const unit = messageUnit(message);
  return unit ? { ...alert, unit } : alert;
}

export function gridCoverageAlert(message: string): ResourceAlert {
  return familyAlert(GRID_WARNING_FAMILIES, message, 'GRID_COVERAGE');
}

export function warningFamilyCodes(): string[] {
  const families = [...EXTRACTION_WARNING_FAMILIES, ...GRID_WARNING_FAMILIES];
  return [...new Set([FALLBACK_CODE, 'GRID_COVERAGE', ...families.map(family => family.code)])];
}

export function extractionAccounting(
  alerts: ResourceAlert[],
  visualObjects: number,
  scope: string,
  issuesUri: string,
  coverageUri: string,
): SourceAccounting {
  const readingImpact = emptyReadingImpact();
  readingImpact['deferred-visual'] = visualObjects;
  readingImpact.degraded = alerts.filter(item =>
    item.impact !== 'none' && DEGRADED_CODES.has(item.code)
    && !(item.code === 'EBOOK_ACTIVE_CONTENT_OMITTED' && item.params?.scriptOnly === true),
  ).length;
  if (!readingImpact.degraded && alerts.some(item => item.code === 'KNOWN_LOSS')) {
    readingImpact.degraded = 1;
  }
  return {
    scope,
    responsibilityCount: null,
    represented: null,
    unresolved: null,
    unexplainedPartCount: null,
    issueCount: alerts.filter(item => item.severity !== 'info').length,
    issueKinds: new Set(alerts.map(item => item.code)).size,
    accountingBasis: 'extraction-evidence; source completeness unknown',
    readingImpact,
    semanticQuality: readingImpact.degraded ? 'known-loss' : 'not-verified',
    visualOnlyObjectCount: visualObjects,
    savedPreviewAvailableCount: 0,
    issuesUri,
    coverageUri,
  };
}
