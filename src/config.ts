import Schema from '@deepseek-ai/schemastery';
import { DEFAULT_RECOVERY_MODE, type RecoveryMode } from './recovery-policy.js';

const MEBIBYTE = 1024 * 1024;
const GIBIBYTE = 1024 * MEBIBYTE;
export const MAX_TIMEOUT_MS = 2_147_483_647;
export const MIN_LINE_WIDTH = 64;
export const MIN_MERMAID_NODE_CHARS = 16;
export const MIN_RENDER_DPI = 24;
export const MAX_TOOL_RENDER_DPI = 600;
export const MAX_RENDER_DPI = 2400;

export function validToolDpi(value: unknown): value is number {
  return typeof value === 'number' && Number.isSafeInteger(value) && value >= MIN_RENDER_DPI && value <= MAX_TOOL_RENDER_DPI;
}

export interface GridConfig {
  maxCellCharacters: number;
  maxMergeChecks: number;
}

export interface DocumentConfig {
  recoveryMode: RecoveryMode;
  resourceNamespace: string;
  enableWorksheetRangeImages: boolean;
  documentReadBytes: number;
  readLimit: number;
  maxContextLines: number;
  readMaxLineLength: number;
  lineWidth: number;
  readMaxBytes: number;
  maxInputBytes: number;
  maxDocumentPages: number;
  pdfPageCacheMemoryMb: number;
  maxPdfPageImages: number;
  maxPdfAttachmentTextBytes: number;
  pdfFirstPageThreshold: number;
  pdfWindowPages: number;
  pdfGlyphRunMin: number;
  pdfPagesPerWorker: number;
  pdfMaxWorkers: number;
  maxPdfStructureNodes: number;
  maxPdfStructureDepth: number;
  maxPdfStructureBytes: number;
  maxViewBytes: number;
  maxArtifactBytes: number;
  maxEmbeddedDepth: number;
  renderDpi: number;
  maxReadImages: number;
  maxReadImageBytes: number;
  maxImageBytes: number;
  maxImagePixels: number;
  maxImageDimension: number;
  maxArchiveEntries: number;
  maxUncompressedBytes: number;
  maxXmlBytes: number;
  maxXmlDepth: number;
  maxXmlNodes: number;
  maxXmlTextChars: number;
  maxWordObjects: number;
  grid: GridConfig;
  maxWorkbookSheets: number;
  maxWorkbookCells: number;
  maxSelectedCells: number;
  maxRangeCells: number;
  maxWorkbookObjects: number;
  maxChartCells: number;
  maxChartFallbackBytes: number;
  maxDiagramNodes: number;
  maxDiagramConnections: number;
  maxDiagramDepth: number;
  mermaidMaxNodes: number;
  mermaidMaxEdges: number;
  mermaidMaxNodeChars: number;
  maxAltChunkBytes: number;
  maxWorksheetRules: number;
  maxDefinedNamesInIndex: number;
  connectorSnapToleranceEmu: number;
  connectorLabelDistanceEmu: number;
  maxSharedStrings: number;
  maxSharedStringBytes: number;
  maxQueuedJobs: number;
  workerThreads: number;
  workerMemoryLimitMb: number;
  workerIdleMs: number;
  workerIdleMemoryMb: number;
  cacheMaxBytes: number;
  resourceStoreMaxBytes: number;
  decodedStateCacheChars: number;
  parseTimeoutMs: number;
  officeRenderTimeoutMs: number;
  pdfPageRenderTimeoutMs: number;
  pdfTextTimeoutMs: number;
  metadataTimeoutMs: number;
  lockTimeoutMs: number;
  totalTimeoutMs: number;
  exportTimeoutMs: number;
}

export type PartialDocumentConfig = Omit<Partial<DocumentConfig>, 'grid'> & {
  grid?: Partial<GridConfig>;
};

export type AdapterCaps = DocumentConfig;

export const DEFAULT_CONFIG: Readonly<DocumentConfig> = Object.freeze({
  recoveryMode: DEFAULT_RECOVERY_MODE,
  resourceNamespace: 'dsh-local-v4',
  enableWorksheetRangeImages: true,
  documentReadBytes: 16384,
  readLimit: 2000,
  maxContextLines: 2000,
  readMaxLineLength: 2000,
  lineWidth: 2000,
  readMaxBytes: 51200,
  maxInputBytes: 256 * MEBIBYTE,
  maxDocumentPages: 2000,
  pdfPageCacheMemoryMb: 192,
  maxPdfPageImages: 256,
  maxPdfAttachmentTextBytes: 2 * MEBIBYTE,
  pdfFirstPageThreshold: 300,
  pdfWindowPages: 2,
  pdfGlyphRunMin: 4,
  pdfPagesPerWorker: 60,
  pdfMaxWorkers: 6,
  maxPdfStructureNodes: 100000,
  maxPdfStructureDepth: 64,
  maxPdfStructureBytes: 8 * MEBIBYTE,
  maxViewBytes: 128 * MEBIBYTE,
  maxArtifactBytes: 256 * MEBIBYTE,
  maxEmbeddedDepth: 4,
  renderDpi: 144,
  maxReadImages: 20,
  maxReadImageBytes: 32 * MEBIBYTE,
  maxImageBytes: 32 * MEBIBYTE,
  maxImagePixels: 32 * MEBIBYTE,
  maxImageDimension: 16384,
  maxArchiveEntries: 50000,
  maxUncompressedBytes: 2 * GIBIBYTE,
  maxXmlBytes: 512 * MEBIBYTE,
  maxXmlDepth: 256,
  maxXmlNodes: 10000000,
  maxXmlTextChars: 32 * MEBIBYTE,
  maxWordObjects: 400000,
  grid: Object.freeze({
    maxCellCharacters: 1024,
    maxMergeChecks: 2000000,
  }),
  maxWorkbookSheets: 256,
  maxWorkbookCells: 1000000,
  maxSelectedCells: 1000000,
  maxRangeCells: 2000000,
  maxWorkbookObjects: 10000,
  maxChartCells: 20000,
  maxChartFallbackBytes: 8 * MEBIBYTE,
  maxDiagramNodes: 50000,
  maxDiagramConnections: 200000,
  maxDiagramDepth: 64,
  mermaidMaxNodes: 30,
  mermaidMaxEdges: 60,
  mermaidMaxNodeChars: 120,
  maxAltChunkBytes: 2 * MEBIBYTE,
  maxWorksheetRules: 5000,
  maxDefinedNamesInIndex: 50,
  connectorSnapToleranceEmu: 180000,
  connectorLabelDistanceEmu: 270000,
  maxSharedStrings: 200000,
  maxSharedStringBytes: 32 * MEBIBYTE,
  maxQueuedJobs: 32,
  workerThreads: 2,
  workerMemoryLimitMb: 0,
  workerIdleMs: 2000,
  workerIdleMemoryMb: 64,
  cacheMaxBytes: 2 * GIBIBYTE,
  resourceStoreMaxBytes: 2 * GIBIBYTE,
  decodedStateCacheChars: 16 * MEBIBYTE,
  parseTimeoutMs: 180000,
  officeRenderTimeoutMs: 120000,
  pdfPageRenderTimeoutMs: 30000,
  pdfTextTimeoutMs: 120000,
  metadataTimeoutMs: 120000,
  lockTimeoutMs: 120000,
  totalTimeoutMs: 240000,
  exportTimeoutMs: 900000,
});

function positiveInt(defaultValue: number, min = 1, max = Number.MAX_SAFE_INTEGER) {
  return Schema.natural().min(min).max(max).default(defaultValue);
}

function nonnegativeInt(defaultValue: number, max = Number.MAX_SAFE_INTEGER) {
  return Schema.natural().min(0).max(max).default(defaultValue);
}

const gridSchema = Schema.object({
  maxCellCharacters: positiveInt(DEFAULT_CONFIG.grid.maxCellCharacters, MIN_LINE_WIDTH)
    .description('Maximum characters displayed inline for one table cell before linking to its full value (minimum 64).'),
  maxMergeChecks: positiveInt(DEFAULT_CONFIG.grid.maxMergeChecks)
    .description('Maximum merge-overlap sweep operations allowed when projecting merged table or worksheet cells.'),
}).description('Table and worksheet grid projection settings.');

export const Config = Schema.object({
  recoveryMode: Schema.union([Schema.const('strict'), Schema.const('heuristic')]).default(DEFAULT_CONFIG.recoveryMode)
    .description('Strict uses supported source readings and font mappings. Heuristic also infers unresolved characters. These readings can be wrong or differ from the rendered document. Use the page or object image for visual verification where available.'),
  resourceNamespace: Schema.string().min(1).default(DEFAULT_CONFIG.resourceNamespace)
    .description('Execution world namespace used to isolate registered docio resource aliases across workspaces.'),
  enableWorksheetRangeImages: Schema.boolean().default(DEFAULT_CONFIG.enableWorksheetRangeImages)
    .description('Allow rendering exact worksheet cell ranges as images through the shared DSH Office Kit service.'),
  documentReadBytes: positiveInt(DEFAULT_CONFIG.documentReadBytes)
    .description('Target byte budget for a default text read window when no explicit line limit is requested (bytes).'),
  readLimit: positiveInt(DEFAULT_CONFIG.readLimit)
    .description('Maximum number of lines returned by one read tool call.'),
  maxContextLines: positiveInt(DEFAULT_CONFIG.maxContextLines)
    .description('Maximum lines of search context on either side of a hit, independent of the response window.'),
  readMaxLineLength: positiveInt(DEFAULT_CONFIG.readMaxLineLength, 2)
    .description('Maximum length of a single projected reading line in UTF-16 code units (minimum 2).'),
  lineWidth: positiveInt(DEFAULT_CONFIG.lineWidth, MIN_LINE_WIDTH)
    .description('Target wrap width for native PDF text projection in UTF-16 code units (minimum 64).'),
  readMaxBytes: positiveInt(DEFAULT_CONFIG.readMaxBytes)
    .description('Maximum byte size of a single read tool text response (bytes).'),
  maxInputBytes: positiveInt(DEFAULT_CONFIG.maxInputBytes)
    .description('Maximum source document file size accepted for reading, rendering, or export (bytes).'),
  maxPdfAttachmentTextBytes: nonnegativeInt(DEFAULT_CONFIG.maxPdfAttachmentTextBytes)
    .description('Total source bytes for plain text attachments exposed per PDF (0 disables text attachments).'),
  pdfPageCacheMemoryMb: nonnegativeInt(DEFAULT_CONFIG.pdfPageCacheMemoryMb)
    .description('Retain one parsed PDF declaration index between page reads below this combined worker heap and external memory usage (MiB, 0 disables).'),
  maxPdfPageImages: positiveInt(DEFAULT_CONFIG.maxPdfPageImages)
    .description('Maximum active image objects recorded per PDF page, including nested forms.'),
  pdfFirstPageThreshold: nonnegativeInt(DEFAULT_CONFIG.pdfFirstPageThreshold)
    .description('At this PDF page count, default text reads use page-local windows and a page continuation (0 disables).'),
  pdfWindowPages: positiveInt(DEFAULT_CONFIG.pdfWindowPages)
    .description('Maximum physical pages per automatic long-PDF text window and its open-ended continuations.'),
  pdfGlyphRunMin: nonnegativeInt(DEFAULT_CONFIG.pdfGlyphRunMin)
    .description('Minimum adjacent unresolved PDF glyphs in one font run to group as hex codes (0 disables grouping).'),
  pdfPagesPerWorker: positiveInt(DEFAULT_CONFIG.pdfPagesPerWorker)
    .description('Minimum average page count per parallel PDF text task. Parallel extraction starts at twice this count.'),
  pdfMaxWorkers: positiveInt(DEFAULT_CONFIG.pdfMaxWorkers, 1, 256)
    .description('Maximum simultaneous PDF text tasks including the main worker (1 runs sequentially).'),
  maxPdfStructureNodes: positiveInt(DEFAULT_CONFIG.maxPdfStructureNodes)
    .description('Maximum nodes visited for PDF destinations, bookmarks, annotations and form fields.'),
  maxPdfStructureDepth: positiveInt(DEFAULT_CONFIG.maxPdfStructureDepth)
    .description('Maximum depth of PDF navigation and field trees.'),
  maxPdfStructureBytes: positiveInt(DEFAULT_CONFIG.maxPdfStructureBytes)
    .description('Maximum serialized bytes for PDF navigation, annotation and form records.'),
  maxDocumentPages: positiveInt(DEFAULT_CONFIG.maxDocumentPages)
    .description('Maximum number of pages or slides processed in one whole-document read or multi-page export.'),
  maxViewBytes: positiveInt(DEFAULT_CONFIG.maxViewBytes)
    .description('Maximum bytes of a projected document view or one plain text line during search.'),
  maxArtifactBytes: positiveInt(DEFAULT_CONFIG.maxArtifactBytes)
    .description('Maximum cumulative byte size of artifacts produced by one parse, projection, or export operation (bytes).'),
  maxEmbeddedDepth: nonnegativeInt(DEFAULT_CONFIG.maxEmbeddedDepth)
    .description('Maximum nesting depth for recursively extracting embedded Office documents (0 disables nested extraction).'),
  renderDpi: positiveInt(DEFAULT_CONFIG.renderDpi, MIN_RENDER_DPI, MAX_RENDER_DPI)
    .description(`Default rasterization resolution for PDF pages, slides, and worksheet ranges (DPI, ${MIN_RENDER_DPI}-${MAX_RENDER_DPI}).`),
  maxReadImages: positiveInt(DEFAULT_CONFIG.maxReadImages)
    .description('Maximum number of images returned by a single read or read_image call, including worksheet area fragments.'),
  maxReadImageBytes: positiveInt(DEFAULT_CONFIG.maxReadImageBytes)
    .description('Maximum cumulative encoded byte size across all images returned by a single read or read_image call (bytes).'),
  maxImageBytes: positiveInt(DEFAULT_CONFIG.maxImageBytes)
    .description('Maximum encoded byte size for a single rendered or embedded image (bytes).'),
  maxImagePixels: positiveInt(DEFAULT_CONFIG.maxImagePixels)
    .description('Maximum total pixel count (width x height) for a single rendered or embedded image.'),
  maxImageDimension: positiveInt(DEFAULT_CONFIG.maxImageDimension)
    .description('Maximum width or height in pixels for a single rendered or embedded image.'),
  maxArchiveEntries: positiveInt(DEFAULT_CONFIG.maxArchiveEntries)
    .description('Maximum number of ZIP or CFB entries allowed when inspecting or reading a document container.'),
  maxUncompressedBytes: positiveInt(DEFAULT_CONFIG.maxUncompressedBytes)
    .description('Maximum cumulative uncompressed byte size when expanding an OOXML, EPUB, or CFB container (bytes).'),
  maxXmlBytes: positiveInt(DEFAULT_CONFIG.maxXmlBytes)
    .description('Maximum decompressed XML byte budget for one document part (bytes).'),
  maxXmlDepth: positiveInt(DEFAULT_CONFIG.maxXmlDepth)
    .description('Maximum nesting depth allowed for XML, HTML, CSS imports, and nested document structures.'),
  maxXmlNodes: positiveInt(DEFAULT_CONFIG.maxXmlNodes)
    .description('Maximum cumulative XML or HTML element count parsed for one document.'),
  maxXmlTextChars: positiveInt(DEFAULT_CONFIG.maxXmlTextChars)
    .description('Maximum character count for one XML text node or page text extraction.'),
  maxWordObjects: positiveInt(DEFAULT_CONFIG.maxWordObjects)
    .description('Maximum number of structural objects or binary fields extracted for a Word document.'),
  grid: gridSchema,
  maxWorkbookSheets: positiveInt(DEFAULT_CONFIG.maxWorkbookSheets)
    .description('Maximum number of worksheets allowed in a workbook.'),
  maxWorkbookCells: positiveInt(DEFAULT_CONFIG.maxWorkbookCells)
    .description('Maximum number of stored non-empty cells scanned across a workbook.'),
  maxSelectedCells: positiveInt(DEFAULT_CONFIG.maxSelectedCells)
    .description('Maximum number of stored cells retained for a selected worksheet or range.'),
  maxRangeCells: positiveInt(DEFAULT_CONFIG.maxRangeCells)
    .description('Maximum total cell area (rows x columns) across distinct explicit worksheet ranges in one selection.'),
  maxWorkbookObjects: positiveInt(DEFAULT_CONFIG.maxWorkbookObjects)
    .description('Maximum number of workbook metadata objects (drawings, comments, tables, charts) processed per workbook.'),
  maxChartCells: positiveInt(DEFAULT_CONFIG.maxChartCells)
    .description('Maximum number of data cells (rows x columns) extracted from a single Office chart or modern chartEx object.'),
  maxChartFallbackBytes: nonnegativeInt(DEFAULT_CONFIG.maxChartFallbackBytes)
    .description('Maximum byte size of an embedded chart workbook parsed as a fallback when chart XML omits cached series values (bytes; 0 disables embedded workbook fallback).'),
  maxDiagramNodes: positiveInt(DEFAULT_CONFIG.maxDiagramNodes)
    .description('Maximum number of SmartArt diagram nodes parsed from one OOXML diagram part.'),
  maxDiagramConnections: positiveInt(DEFAULT_CONFIG.maxDiagramConnections)
    .description('Maximum number of SmartArt parent/sibling connections parsed from one OOXML diagram part.'),
  maxDiagramDepth: positiveInt(DEFAULT_CONFIG.maxDiagramDepth)
    .description('Maximum nesting depth followed when projecting a SmartArt diagram hierarchy.'),
  mermaidMaxNodes: nonnegativeInt(DEFAULT_CONFIG.mermaidMaxNodes)
    .description('Maximum number of nodes for projecting explicit-topology flowcharts and structured SmartArt as Mermaid (0 disables Mermaid output and uses text outlines/edge lists).'),
  mermaidMaxEdges: nonnegativeInt(DEFAULT_CONFIG.mermaidMaxEdges)
    .description('Maximum number of edges for projecting explicit-topology flowcharts and structured SmartArt as Mermaid (0 disables Mermaid output).'),
  mermaidMaxNodeChars: positiveInt(DEFAULT_CONFIG.mermaidMaxNodeChars, MIN_MERMAID_NODE_CHARS)
    .description(`Maximum character length of a single node label eligible for Mermaid flowchart projection (minimum ${MIN_MERMAID_NODE_CHARS}; longer nodes fall back to text outline).`),
  maxAltChunkBytes: nonnegativeInt(DEFAULT_CONFIG.maxAltChunkBytes)
    .description('Maximum byte size of an internal Word altChunk part (static HTML, plain text, or DOCX) extracted inline (bytes; 0 disables altChunk extraction).'),
  maxWorksheetRules: positiveInt(DEFAULT_CONFIG.maxWorksheetRules)
    .description('Maximum number of structured worksheet metadata rules (data validations, conditional formatting rules, filter columns, pivot tables, tables) retained per worksheet.'),
  maxDefinedNamesInIndex: nonnegativeInt(DEFAULT_CONFIG.maxDefinedNamesInIndex)
    .description('Maximum number of non-builtin workbook defined names disclosed in the workbook index.txt (0 hides defined names from index.txt).'),
  connectorSnapToleranceEmu: nonnegativeInt(DEFAULT_CONFIG.connectorSnapToleranceEmu)
    .description('Maximum geometric distance (in EMU; 914400 EMU = 1 inch) for inferring unbound PPTX arrow connector endpoints against unique shape borders (0 disables inferred connections).'),
  connectorLabelDistanceEmu: nonnegativeInt(DEFAULT_CONFIG.connectorLabelDistanceEmu)
    .description('Maximum distance (in EMU) from a PPTX connector midpoint to attach a standalone short text label as an edge label (0 disables edge label attachment).'),
  maxSharedStrings: positiveInt(DEFAULT_CONFIG.maxSharedStrings)
    .description('Maximum number of entries in an XLSX shared strings table.'),
  maxSharedStringBytes: positiveInt(DEFAULT_CONFIG.maxSharedStringBytes)
    .description('Maximum cumulative UTF-8 byte size of an XLSX shared strings table (bytes).'),
  maxQueuedJobs: positiveInt(DEFAULT_CONFIG.maxQueuedJobs)
    .description('Maximum number of queued document jobs waiting behind the active job per workspace.'),
  workerThreads: positiveInt(DEFAULT_CONFIG.workerThreads, 1, 256)
    .description('Number of native worker threads (OMP_NUM_THREADS) passed to document worker subprocesses (1-256).'),
  workerMemoryLimitMb: nonnegativeInt(DEFAULT_CONFIG.workerMemoryLimitMb)
    .description('V8 old-space heap limit for document workers in MiB (0 derives automatically from artifact budgets).'),
  workerIdleMs: nonnegativeInt(DEFAULT_CONFIG.workerIdleMs, MAX_TIMEOUT_MS)
    .description('Idle lifetime for Word, workbook and ebook parser threads and the PDF page index (ms, 0 disables reuse).'),
  workerIdleMemoryMb: nonnegativeInt(DEFAULT_CONFIG.workerIdleMemoryMb)
    .description('Retire a parser thread at this combined V8 heap and external memory usage (MiB, 0 disables reuse).'),
  cacheMaxBytes: positiveInt(DEFAULT_CONFIG.cacheMaxBytes)
    .description('Maximum disk size of the per-workspace parsed and rendered artifact LRU cache (bytes).'),
  resourceStoreMaxBytes: nonnegativeInt(DEFAULT_CONFIG.resourceStoreMaxBytes)
    .description('Maximum disk size of the per-workspace persisted docio resource registry store (resources-v7) before oldest unreferenced mounts are evicted by LRU (bytes; 0 disables automatic eviction).'),
  decodedStateCacheChars: nonnegativeInt(DEFAULT_CONFIG.decodedStateCacheChars)
    .description('In-memory character budget for caching decoded resource registry states across reads (0 disables caching).'),
  parseTimeoutMs: positiveInt(DEFAULT_CONFIG.parseTimeoutMs, 1, MAX_TIMEOUT_MS)
    .description('Timeout for parsing one document or workbook in a worker (ms).'),
  officeRenderTimeoutMs: positiveInt(DEFAULT_CONFIG.officeRenderTimeoutMs, 1, MAX_TIMEOUT_MS)
    .description('Timeout for Office layout conversion or worksheet range rendering (ms).'),
  pdfPageRenderTimeoutMs: positiveInt(DEFAULT_CONFIG.pdfPageRenderTimeoutMs, 1, MAX_TIMEOUT_MS)
    .description('Timeout for rasterizing a single PDF page image (ms).'),
  pdfTextTimeoutMs: positiveInt(DEFAULT_CONFIG.pdfTextTimeoutMs, 1, MAX_TIMEOUT_MS)
    .description('Worker deadline for one native PDF text extraction, bounded by the total call deadline (ms).'),
  metadataTimeoutMs: positiveInt(DEFAULT_CONFIG.metadataTimeoutMs, 1, MAX_TIMEOUT_MS)
    .description('Per-request deadline for worker metadata operations (health, inspect, prepare_legacy); bounds one request, not its queued time (ms).'),
  lockTimeoutMs: positiveInt(DEFAULT_CONFIG.lockTimeoutMs, 1, MAX_TIMEOUT_MS)
    .description('Maximum wait for a durable resource mount or alias lock before DOCUMENT_BUSY is reported; caller signal and totalTimeoutMs still apply (ms).'),
  totalTimeoutMs: positiveInt(DEFAULT_CONFIG.totalTimeoutMs, 1, MAX_TIMEOUT_MS)
    .description('End-to-end deadline for a single read or read_image tool call (ms).'),
  exportTimeoutMs: positiveInt(DEFAULT_CONFIG.exportTimeoutMs, 1, MAX_TIMEOUT_MS)
    .description('End-to-end deadline for a single export tool call (ms).'),
});

const POSITIVE_KEYS = [
  'documentReadBytes',
  'readLimit',
  'maxContextLines',
  'readMaxLineLength',
  'lineWidth',
  'readMaxBytes',
  'maxInputBytes',
  'maxDocumentPages',
  'maxPdfPageImages',
  'pdfWindowPages',
  'pdfPagesPerWorker',
  'pdfMaxWorkers',
  'maxPdfStructureNodes',
  'maxPdfStructureDepth',
  'maxPdfStructureBytes',
  'maxViewBytes',
  'maxArtifactBytes',
  'renderDpi',
  'maxReadImages',
  'maxReadImageBytes',
  'maxImageBytes',
  'maxImagePixels',
  'maxImageDimension',
  'maxArchiveEntries',
  'maxUncompressedBytes',
  'maxXmlBytes',
  'maxXmlDepth',
  'maxXmlNodes',
  'maxXmlTextChars',
  'maxWordObjects',
  'maxWorkbookSheets',
  'maxWorkbookCells',
  'maxSelectedCells',
  'maxRangeCells',
  'maxWorkbookObjects',
  'maxChartCells',
  'maxDiagramNodes',
  'maxDiagramConnections',
  'maxDiagramDepth',
  'mermaidMaxNodeChars',
  'maxWorksheetRules',
  'maxSharedStrings',
  'maxSharedStringBytes',
  'maxQueuedJobs',
  'workerThreads',
  'cacheMaxBytes',
  'parseTimeoutMs',
  'officeRenderTimeoutMs',
  'pdfPageRenderTimeoutMs',
  'pdfTextTimeoutMs',
  'metadataTimeoutMs',
  'lockTimeoutMs',
  'totalTimeoutMs',
  'exportTimeoutMs',
] as const;

const NONNEGATIVE_KEYS = [
  'maxEmbeddedDepth',
  'pdfGlyphRunMin',
  'pdfFirstPageThreshold',
  'pdfPageCacheMemoryMb',
  'maxPdfAttachmentTextBytes',
  'maxChartFallbackBytes',
  'mermaidMaxNodes',
  'mermaidMaxEdges',
  'maxAltChunkBytes',
  'maxDefinedNamesInIndex',
  'connectorSnapToleranceEmu',
  'connectorLabelDistanceEmu',
  'workerMemoryLimitMb',
  'workerIdleMs',
  'workerIdleMemoryMb',
  'resourceStoreMaxBytes',
  'decodedStateCacheChars',
] as const;

const TIMEOUT_KEYS = [
  'workerIdleMs',
  'parseTimeoutMs',
  'officeRenderTimeoutMs',
  'pdfPageRenderTimeoutMs',
  'pdfTextTimeoutMs',
  'metadataTimeoutMs',
  'lockTimeoutMs',
  'totalTimeoutMs',
  'exportTimeoutMs',
] as const;

function definedEntries<T extends object>(value: T | undefined): Partial<T> {
  if (!value) return {};
  return Object.fromEntries(Object.entries(value).filter(([, entry]) => entry !== undefined)) as Partial<T>;
}

export function resolveConfig(input: PartialDocumentConfig = {}): DocumentConfig {
  const mergedGrid: GridConfig = {
    ...DEFAULT_CONFIG.grid,
    ...definedEntries(input.grid),
  };
  const resolved: DocumentConfig = {
    ...DEFAULT_CONFIG,
    ...definedEntries(input),
    grid: mergedGrid,
  };
  if (input.readMaxLineLength !== undefined && input.lineWidth === undefined && input.readMaxLineLength >= MIN_LINE_WIDTH) {
    resolved.lineWidth = input.readMaxLineLength;
  }
  if (typeof resolved.resourceNamespace !== 'string' || resolved.resourceNamespace.length === 0) {
    throw new TypeError('document-io: resourceNamespace must be a non-empty string');
  }
  if (resolved.recoveryMode !== 'strict' && resolved.recoveryMode !== 'heuristic') {
    throw new TypeError('document-io: recoveryMode must be strict or heuristic');
  }
  if (typeof resolved.enableWorksheetRangeImages !== 'boolean') {
    throw new TypeError('document-io: enableWorksheetRangeImages must be a boolean');
  }
  for (const key of POSITIVE_KEYS) {
    const value = resolved[key];
    if (!Number.isSafeInteger(value) || value < 1) {
      throw new TypeError(`document-io: ${key} must be a positive safe integer`);
    }
  }
  for (const key of NONNEGATIVE_KEYS) {
    const value = resolved[key];
    if (!Number.isSafeInteger(value) || value < 0) {
      throw new TypeError(`document-io: ${key} must be a nonnegative safe integer`);
    }
  }
  for (const key of TIMEOUT_KEYS) {
    if (resolved[key] > MAX_TIMEOUT_MS) {
      throw new TypeError(`document-io: ${key} must be at most ${MAX_TIMEOUT_MS}`);
    }
  }
  if (resolved.readMaxLineLength < 2) {
    throw new TypeError('document-io: readMaxLineLength must be at least 2');
  }
  if (resolved.lineWidth < MIN_LINE_WIDTH) {
    throw new TypeError(`document-io: lineWidth must be at least ${MIN_LINE_WIDTH}`);
  }
  if (resolved.mermaidMaxNodeChars < MIN_MERMAID_NODE_CHARS) {
    throw new TypeError(`document-io: mermaidMaxNodeChars must be at least ${MIN_MERMAID_NODE_CHARS}`);
  }
  if (resolved.renderDpi < MIN_RENDER_DPI || resolved.renderDpi > MAX_RENDER_DPI) {
    throw new TypeError(`document-io: renderDpi must be an integer from ${MIN_RENDER_DPI} to ${MAX_RENDER_DPI}`);
  }
  if (resolved.pdfMaxWorkers > 256) {
    throw new TypeError('document-io: pdfMaxWorkers must be an integer from 1 to 256');
  }
  if (resolved.workerThreads > 256) {
    throw new TypeError('document-io: workerThreads must be an integer from 1 to 256');
  }
  if (!Number.isSafeInteger(mergedGrid.maxCellCharacters) || mergedGrid.maxCellCharacters < MIN_LINE_WIDTH) {
    throw new TypeError(`document-io: grid.maxCellCharacters must be an integer of at least ${MIN_LINE_WIDTH}`);
  }
  if (!Number.isSafeInteger(mergedGrid.maxMergeChecks) || mergedGrid.maxMergeChecks < 1) {
    throw new TypeError('document-io: grid.maxMergeChecks must be a positive safe integer');
  }
  return resolved;
}

export function resolveAdapterCaps(config: PartialDocumentConfig = {}): AdapterCaps {
  return resolveConfig(config);
}

export function positiveConfigValue(value: number | undefined, fallback: number): number {
  return typeof value === 'number' && Number.isSafeInteger(value) && value > 0 ? value : fallback;
}

export function nonnegativeConfigValue(value: number | undefined, fallback: number): number {
  return typeof value === 'number' && Number.isSafeInteger(value) && value >= 0 ? value : fallback;
}

export function resolveWorkerHeapMb(
  config: Partial<Pick<DocumentConfig, 'workerMemoryLimitMb' | 'maxArtifactBytes' | 'maxWordObjects' | 'maxImageBytes'>>,
  mode: 'default' | 'word' | 'image' = 'default',
): number {
  const configured = config.workerMemoryLimitMb ?? DEFAULT_CONFIG.workerMemoryLimitMb;
  if (Number.isSafeInteger(configured) && configured > 0) return configured;
  const artifactBytes = positiveConfigValue(config.maxArtifactBytes, DEFAULT_CONFIG.maxArtifactBytes);
  const baseMb = Math.max(256, Math.ceil(artifactBytes / 524288));
  if (mode === 'word') {
    const objects = positiveConfigValue(config.maxWordObjects, DEFAULT_CONFIG.maxWordObjects);
    return Math.max(baseMb, Math.ceil(objects * 3072 / MEBIBYTE) + 256);
  }
  if (mode === 'image') {
    const imageBytes = positiveConfigValue(config.maxImageBytes, DEFAULT_CONFIG.maxImageBytes);
    return Math.max(256, Math.ceil(imageBytes / MEBIBYTE) * 8 + 128);
  }
  return baseMb;
}
