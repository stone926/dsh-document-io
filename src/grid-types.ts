export interface Selection { sheet?: string; range?: string }
export interface Rectangle { firstRow: number; firstCol: number; lastRow: number; lastCol: number }
export interface CellValue {
  kind?: string; value?: unknown; rawNumericText?: string;
  readingValue?: string;
  normalizedValue?: string;
  hyperlink?: Record<string, unknown>;
  status?: string;
  origin?: string; freshness?: string;
}
export interface WorkbookCellRichImage {
  target: string;
  alt?: string;
  route?: string;
}
export interface WorkbookCell extends CellValue {
  address: string; formula?: string; cached?: CellValue; recalculated?: CellValue;
  numberFormat?: string; formulaKind?: string; formulaRange?: string; comments?: WorkbookComment[];
  fill?: string;
  richImage?: WorkbookCellRichImage;
}
export type WorkbookComment = { text: string; author?: string } & (
  { kind: 'note' } | { kind: 'threaded'; id: string; personId: string; parentId?: string; createdAt?: string; resolved?: boolean }
);
export interface WorkbookMerge { range: string; anchor?: string }
export interface WorksheetDrawingAnchor {
  hidden?: boolean;
  sourceOrder?: number;
  sourceAnchor?: { from: Record<string, number>; to: Record<string, number>;
    position?: { x: number; y: number }; extent?: { width: number; height: number } };
  anchor: 'absolute' | 'one-cell' | 'two-cell';
  range?: string;
  previewRange?: string;
}
export interface WorksheetDrawingText extends WorksheetDrawingAnchor {
  shapeId?: number;
  group?: number;
  geometry?: string;
  connector?: import('./office/shape-graph.js').ShapeConnector;
  name?: string;
  paragraphs: string[];
}
export interface WorksheetDrawingPicture extends WorksheetDrawingAnchor {
  name?: string;
  title?: string;
  description?: string;
  target?: string;
  figureRoute?: string;
}
export interface WorksheetDrawingChart extends WorksheetDrawingAnchor {
  name?: string;
  title?: string;
  target?: string;
  columns?: string[];
  rows?: string[][];
  chartTypes?: string[];
  grouping?: string;
  axes?: import('./office/ooxml-charts.js').OoxmlChartAxisInfo[];
  analysis?: import('./office/chart-analysis.js').ChartAnalysis;
  valueSource?: 'cache' | 'formula-fallback';
  formulas?: string[];
}
export interface WorksheetEmbeddedDocument {
  sourceId: string;
  format: string;
  relatedPart: string;
  semanticName: string;
  originalFilename?: string;
  documentTitle?: string;
  sheetNames?: string[];
}

export interface WorksheetDrawingDiagram extends WorksheetDrawingAnchor, Partial<DiagramOutline> {
  name?: string;
  target?: string;
}

type DiagramOutline = import('./office/ooxml-diagrams.js').OoxmlDiagramOutline;

export interface WorksheetAutoFilterColumn {
  colId: number;
  column?: string;
  values?: string[];
  blank?: boolean;
  custom?: { operator?: string; val?: string }[];
  customAnd?: boolean;
  dynamicType?: string;
  top10?: { top?: boolean; percent?: boolean; val?: string };
}

export interface WorksheetAutoFilter {
  range: string | null;
  savedCriteriaPresent: boolean;
  applied: 'not-reexecuted';
  columns?: WorksheetAutoFilterColumn[];
}

export interface WorksheetTableInfo {
  name: string;
  displayName: string;
  ref: string;
  headerRowCount: number;
  totalsRowCount: number;
  columns: string[];
  part?: string;
}

export interface WorksheetPivotFieldSummary {
  name: string;
  subtotal?: string;
  fieldIndex?: number;
  source?: string;
  showDataAs?: string;
  baseField?: number;
  baseItem?: number;
}

export interface WorksheetPivotItem {
  sharedIndex?: number;
  hidden?: boolean;
  type?: string;
  caption?: string;
}

export interface WorksheetPivotField {
  name: string;
  formula?: string;
  sharedItems: string[];
  declaredCount?: number;
  items?: WorksheetPivotItem[];
  itemCount?: number;
  multiple?: boolean;
  sort?: string;
}

export interface WorksheetPivotFilterSummary {
  field: string;
  fieldIndex: number;
  item?: number;
  sharedIndex?: number;
  candidate?: string;
  status: 'selected' | 'filtered' | 'conflict' | 'unresolved' | 'unspecified';
  incomplete?: boolean;
  selectedCount?: number;
  excludedCount?: number;
  selected?: string[];
  excluded?: string[];
  multipleSelected?: boolean;
}

export interface WorksheetFilterControl {
  kind: 'slicer' | 'timeline';
  name: string;
  cache?: string;
  part: string;
  source?: string;
  selected?: { index: number; value?: string }[];
  window?: { start?: string; end?: string };
}

export interface WorksheetPivotTableInfo {
  controls?: WorksheetFilterControl[];
  name: string;
  ref?: string;
  sourceRange?: string;
  sourceSheet?: string;
  sourceType?: string;
  connection?: string;
  cacheId?: string;
  cachePart?: string;
  freshness?: { invalid?: boolean; refreshOnLoad?: boolean; refreshedDate?: string; recordCount?: number };
  fields?: WorksheetPivotField[];
  declaredFields?: number;
  totals?: { row?: boolean; column?: boolean };
  filters?: Record<string, string>[];
  rowFields?: string[];
  colFields?: string[];
  dataFields?: WorksheetPivotFieldSummary[];
  pageFilters?: WorksheetPivotFilterSummary[];
  part?: string;
}

export interface WorksheetDataValidation {
  sqref: string;
  type: string;
  operator?: string;
  allowBlank?: boolean;
  formula1?: string;
  formula2?: string;
  promptTitle?: string;
  prompt?: string;
  errorTitle?: string;
  error?: string;
}

export interface WorksheetConditionalFormatRule {
  type: string;
  operator?: string;
  priority?: number;
  text?: string;
  dxfId?: number;
  stopIfTrue?: boolean;
  thresholds?: { type: string; value?: string; inclusive?: boolean }[];
  formulas?: string[];
}

export interface WorksheetConditionalFormatting {
  sqref: string;
  rules: WorksheetConditionalFormatRule[];
}

export interface WorksheetObject {
  type: string;
  relationship: string | null;
  coverage: string;
  progId?: string;
  name?: string;
  drawing?: {
    part: string;
    inventory?: {
      kinds: Record<string, number>; outsideSelection: number; hidden: number;
      ranges: (string | null)[];
      relationships: import('./office/object-coverage.js').RelationEvidence;
    };
    textShapes: WorksheetDrawingText[];
    pictures?: WorksheetDrawingPicture[];
    charts?: WorksheetDrawingChart[];
    diagrams?: WorksheetDrawingDiagram[];
  };
  embeddedDocument?: WorksheetEmbeddedDocument;
}
export interface WorksheetIR {
  sheetId?: string;
  type?: 'worksheet' | 'chartsheet';
  coverage?: string;
  sourceChartSheet?: true;
  name: string; order?: number; expanded?: boolean; state?: string; selectedRange?: string;
  contentRange?: string; storedRange?: string; trimmedStyleOnlyBlankCells?: number; extentCoverage?: string;
  cells?: WorkbookCell[]; merges?: WorkbookMerge[]; hiddenRows?: unknown[]; hiddenColumns?: unknown[];
  defaultRowsHidden?: boolean; defaultColumnsHidden?: boolean;
  formulaRanges?: unknown[]; objects?: WorksheetObject[]; autoFilter?: WorksheetAutoFilter | unknown; hyperlinks?: unknown[];
  tables?: WorksheetTableInfo[];
  pivotTables?: WorksheetPivotTableInfo[];
  controls?: WorksheetFilterControl[];
  dataValidations?: WorksheetDataValidation[];
  conditionalFormattings?: WorksheetConditionalFormatting[];
}
export interface WorkbookIR {
  recalculation?: Record<string, unknown>;
  formulaPolicy?: string;
  sheets: WorksheetIR[]; selection?: Selection; dateSystem?: unknown; valueOrigin?: unknown;
  coverage?: Record<string, unknown>; calculationSettings?: unknown; definedNames?: unknown;
}
export interface Provenance { page_no?: number; [key: string]: unknown }
export interface TableReadingAtom {
  start: number; end: number;
  pictures?: number[];
}
export interface TablePictureFact { occurrence: number; inline: boolean }
export type TableHeaderScope = 'auto' | 'col' | 'colgroup' | 'row' | 'rowgroup';
export interface TableCell {
  text: string; row?: number; col?: number; rowSpan?: number; colSpan?: number;
  headerScope?: TableHeaderScope;
  backgroundColor?: string;
  readingAtoms?: TableReadingAtom[];
  highlights?: import('./office/office-highlights.js').TextHighlight[];
  inlineImages?: { start: number; end: number; route: string }[];
  contentParts?: ({ text: string } | { table: string })[];
  rawText?: string; visualOnly?: boolean; imageSources?: Record<string, unknown>[];
  sourceObject?: string; formulaSource?: string; associationConfidence?: string; latexEscaping?: string;
  start_row_offset_idx?: number; start_col_offset_idx?: number; row_span?: number; col_span?: number;
}
export interface TableData { num_rows?: number; num_cols?: number; rowCount?: number; colCount?: number; table_cells?: TableCell[]; cells?: TableCell[] }
export type TableReconstruction = { method: 'shape-grid'; cells: number } | { method: 'chart-series-data' }
  | { method: 'positioned-overlay-grid'; nativeRows: { height: number; projectedRows: number }[] };
export interface TableIR extends TableData {
  visualOverlays?: import('./pptx/pptx-layout-types.js').PptxOverlayShape[];
  cellImageGrid?: true;
  cellImageRoute?: string;
  chart?: { title?: string; embedded?: boolean } & Pick<import('./office/ooxml-charts.js').OoxmlChartData, 'analysis' | 'axes' | 'chartTypes' | 'grouping' | 'formulas'>;
  cellHeaderPolicy?: 'explicit';
  formulaCells?: number;
  formulaPreviews?: { row: number; column: number; picture: string }[];
  formulaOverlaySources?: string[];
  reconstruction?: TableReconstruction;
  data?: TableData; self_ref?: string; prov?: Provenance[];
  visualOnly?: boolean; imageCells?: { row: number; column: number; sourceObject?: string; imageSources?: Record<string, unknown>[] }[];
  sourceObject?: string; projection?: Record<string, unknown>;
  dateSystem?: unknown; valueOrigin?: unknown; coverage?: Record<string, unknown>; calculationSettings?: unknown; definedNames?: unknown;
}
export interface GridLocation {
  sheet?: string; range?: string; address?: string; page?: number; table?: string;
  section?: number; href?: string;
  bbox?: { l: number; t: number; r: number; b: number; coord_origin?: string };
  unit?: string; coordinateOrigin?: string;
  coordinateSpace?: string; rows?: number[]; columns?: number[]; provenance?: Provenance[];
}
export interface AlignedColumns {
  cells: string[];
  heading?: true;
}

export interface SlideProse {
  pictureGap?: { ordinal: number; start: number; end: number };
  shape: number;
  paragraph: number;
  emuPerEm?: number;
}
// Relative to a table's own reading lines, excluding any inline marker.
export interface TableWindow {
  wrappedCells?: [start: number, end: number][];
  firstRowLine: number;
  lastRowLine: number;
  headerLines: number;
}

// A generated slide marker continues in a published field of the same
// slide. Count logical rows, independent of the configured line width.
export type SlideDetail = { field: 'relations'; inlineRows: number } | { field: 'timing' };

export interface LineBlock {
  slideDetail?: SlideDetail;
  slideDiagram?: 'inline' | 'label';
  previewLabelOffset?: number;
  alignedColumns?: AlignedColumns;
  spatialPrefix?: string;
  tableWindow?: TableWindow;
  blockId?: string; mergedBlockIds?: string[]; startLine: number; endLine: number; locations?: GridLocation[];
  prose?: SlideProse;
  heading?: boolean;
  headingText?: string;
  fieldStart?: number;
  generated?: boolean;
  marker?: import('./line-marker.js').LineMarker;
  visualDetail?: true;
  previewText?: true;
  tablePictures?: TablePictureFact[];
  label?: string; knownLoss?: boolean; _sourceIndex?: number; contentLayer?: unknown; sourceFurniture?: unknown; mapping?: string; start?: number; end?: number;
}
export interface WorksheetRowRun {
  startLine: number;
  firstRow: number;
  rowCount: number;
  linesPerRow: number;
}
export interface WorksheetMergeContext { firstRow: number; lastRow: number; token: string }
export interface TableContinuationContext {
  wrappedCells?: TableWindow['wrappedCells'];
  startLine: number;
  endLine: number;
  header?: { startLine: number; endLine: number };
  rows?: WorksheetRowRun[];
  merges?: WorksheetMergeContext[];
}
export interface WorksheetReading {
  visibility?: 'hidden' | 'veryHidden';
  index: number; name: string; startLine: number; endLine: number; range?: string;
  header?: { startLine: number; endLine: number };
  rows: WorksheetRowRun[]; merges: WorksheetMergeContext[]; hasFormulas: boolean;
  chartContexts?: { startLine: number; endLine: number; tableWindow: TableWindow }[];
  drawingPreviews?: { line: number; route: string; estimated: boolean }[];
  formulaLines?: { start: number; end: number }[];
}
export interface TableReadingLine {
  line: number;
  cellEnd?: number;
  row: number;
  lastRow?: number;
  columns: number[];
  pictures?: TablePictureFact[];
}
export interface GridLimits {
  maxCellCharacters: number; maxViewBytes: number; maxRangeCells: number; maxSelectedCells: number;
  maxMergeChecks: number; maxAuditBytes: number;
}
export interface GridOptions extends Partial<GridLimits> {
  selection?: Selection | null; tableId?: string; maxExportBytes?: number; maxLineChars?: number;
  content?: import('./resource-uri.js').ContentMode;
  cellPath?: (row: number, column: number) => string;
  imageAssets?: ReadonlyMap<string, string>;
  workbookFormat?: 'xls' | 'xlsx'; route?: string;
  mermaidMaxNodes?: number;
  mermaidMaxEdges?: number;
  mermaidMaxNodeChars?: number;
  embeddedDocuments?: ReadonlyMap<string, { uri: string; format: string; semanticName?: string; originalFilename?: string; documentTitle?: string; sheetNames?: string[] }>;
}
