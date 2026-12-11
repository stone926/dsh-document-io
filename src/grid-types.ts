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
export interface WorksheetDrawingText {
  anchor: 'absolute' | 'one-cell' | 'two-cell';
  range?: string;
  name?: string;
  hidden?: boolean;
  paragraphs: string[];
}
export interface WorksheetDrawingPicture {
  anchor: 'absolute' | 'one-cell' | 'two-cell';
  range?: string;
  name?: string;
  description?: string;
  target?: string;
  figureRoute?: string;
  hidden?: boolean;
}
export interface WorksheetDrawingChart {
  anchor: 'absolute' | 'one-cell' | 'two-cell';
  range?: string;
  name?: string;
  title?: string;
  target?: string;
  hidden?: boolean;
  columns?: string[];
  rows?: string[][];
  chartTypes?: string[];
  grouping?: string;
  axes?: import('./ooxml-charts.js').OoxmlChartAxisInfo[];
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

export interface WorksheetDrawingDiagram {
  anchor: 'absolute' | 'one-cell' | 'two-cell';
  range?: string;
  name?: string;
  target?: string;
  hidden?: boolean;
  layoutKind?: import('./ooxml-diagrams.js').OoxmlDiagramLayoutKind;
  truncated?: boolean;
  points?: import('./ooxml-diagrams.js').OoxmlDiagramPoint[];
}
export interface WorksheetObject {
  type: string;
  relationship: string | null;
  coverage: string;
  progId?: string;
  name?: string;
  drawing?: {
    part: string;
    textShapes: WorksheetDrawingText[];
    pictures?: WorksheetDrawingPicture[];
    charts?: WorksheetDrawingChart[];
    diagrams?: WorksheetDrawingDiagram[];
  };
  embeddedDocument?: WorksheetEmbeddedDocument;
}
export interface WorksheetIR {
  name: string; order?: number; expanded?: boolean; state?: string; selectedRange?: string;
  contentRange?: string; storedRange?: string; trimmedStyleOnlyBlankCells?: number; extentCoverage?: string;
  cells?: WorkbookCell[]; merges?: WorkbookMerge[]; hiddenRows?: unknown[]; hiddenColumns?: unknown[];
  formulaRanges?: unknown[]; objects?: WorksheetObject[]; autoFilter?: unknown; hyperlinks?: unknown[];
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
  rawText?: string; visualOnly?: boolean; imageSources?: Record<string, unknown>[];
  sourceObject?: string; formulaSource?: string; associationConfidence?: string; latexEscaping?: string;
  start_row_offset_idx?: number; start_col_offset_idx?: number; row_span?: number; col_span?: number;
}
export interface TableData { num_rows?: number; num_cols?: number; rowCount?: number; colCount?: number; table_cells?: TableCell[]; cells?: TableCell[] }
export type TableReconstruction = { method: 'shape-grid'; cells: number } | { method: 'chart-series-data' }
  | { method: 'positioned-overlay-grid'; nativeRows: { height: number; projectedRows: number }[] };
export interface TableIR extends TableData {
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
  coordinateSpace?: string; rows?: number[]; columns?: number[]; provenance?: Provenance[];
}
export interface LineBlock {
  blockId?: string; mergedBlockIds?: string[]; startLine: number; endLine: number; locations?: GridLocation[];
  heading?: boolean;
  generated?: boolean;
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
  startLine: number;
  endLine: number;
  header?: { startLine: number; endLine: number };
  rows?: WorksheetRowRun[];
  merges?: WorksheetMergeContext[];
}
export interface WorksheetReading {
  index: number; name: string; startLine: number; endLine: number; range?: string;
  header?: { startLine: number; endLine: number };
  rows: WorksheetRowRun[]; merges: WorksheetMergeContext[]; hasFormulas: boolean;
}
export interface TableReadingLine { line: number; row: number; columns: number[]; pictures?: TablePictureFact[] }
export interface GridLimits {
  maxCellCharacters: number; maxViewBytes: number; maxRangeCells: number; maxSelectedCells: number;
  maxMergeChecks: number; maxAuditBytes: number;
}
export interface GridOptions extends Partial<GridLimits> {
  selection?: Selection | null; tableId?: string; maxExportBytes?: number; maxLineChars?: number;
  cellPath?: (row: number, column: number) => string;
  workbookFormat?: 'xls' | 'xlsx'; route?: string;
  mermaidMaxNodes?: number;
  mermaidMaxEdges?: number;
  mermaidMaxNodeChars?: number;
  embeddedDocuments?: ReadonlyMap<string, { uri: string; format: string; semanticName?: string; originalFilename?: string; documentTitle?: string; sheetNames?: string[] }>;
}
