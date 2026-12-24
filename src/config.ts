import Schema from '@deepseek-ai/schemastery';
import { DEFAULT_RECOVERY_MODE, type RecoveryMode } from './recovery-policy.js';

const MEBIBYTE = 1024 * 1024;
const GIBIBYTE = 1024 * MEBIBYTE;
export const MAX_TIMEOUT_MS = 2_147_483_647;
export const MIN_LINE_WIDTH = 64;
export const MIN_RENDER_DPI = 24;
export const MAX_TOOL_RENDER_DPI = 600;
export const MAX_RENDER_DPI = 2400;
export const DEFAULT_RESOURCE_NAMESPACE = 'dsh-local';
export const DEFAULT_HOST_MAX_READ_IMAGES = 20;

export function validToolDpi(value: unknown): value is number {
  return typeof value === 'number' && Number.isSafeInteger(value) && value >= MIN_RENDER_DPI && value <= MAX_TOOL_RENDER_DPI;
}

export interface DocumentConfig {
  recoveryMode: RecoveryMode;
  renderDpi: number;
  documentReadBytes: number;
  readLimit: number;
  readMaxLineLength: number;
  readMaxBytes: number;
  maxInputBytes: number;
  maxUncompressedBytes: number;
  maxArtifactBytes: number;
  maxArchiveEntries: number;
  maxNestingDepth: number;
  maxEmbeddedDepth: number;
  maxDocumentPages: number;
  maxOverviewPanels: number;
  pdfFirstPageThreshold: number;
  maxRangeCells: number;
  maxImageBytes: number;
  maxImagePixels: number;
  maxQueuedJobs: number;
  workerMemoryLimitMb: number;
  workerIdleMs: number;
  workerIdleMemoryMb: number;
  pdfMaxWorkers: number;
  cacheMaxBytes: number;
  totalTimeoutMs: number;
  exportTimeoutMs: number;
}

export type PartialDocumentConfig = Partial<DocumentConfig>;
export type AdapterCaps = DocumentConfig;

export const DEFAULT_CONFIG: Readonly<DocumentConfig> = Object.freeze({
  recoveryMode: DEFAULT_RECOVERY_MODE,
  renderDpi: 144,
  documentReadBytes: 0,
  readLimit: 2000,
  readMaxLineLength: 2000,
  readMaxBytes: 51200,
  maxInputBytes: 256 * MEBIBYTE,
  maxUncompressedBytes: 2 * GIBIBYTE,
  maxArtifactBytes: 256 * MEBIBYTE,
  maxArchiveEntries: 50000,
  maxNestingDepth: 256,
  maxEmbeddedDepth: 4,
  maxDocumentPages: 2000,
  maxOverviewPanels: 0,
  pdfFirstPageThreshold: 300,
  maxRangeCells: 2000000,
  maxImageBytes: 32 * MEBIBYTE,
  maxImagePixels: 32 * MEBIBYTE,
  maxQueuedJobs: 32,
  workerMemoryLimitMb: 0,
  workerIdleMs: 2000,
  workerIdleMemoryMb: 64,
  pdfMaxWorkers: 6,
  cacheMaxBytes: 2 * GIBIBYTE,
  totalTimeoutMs: 240000,
  exportTimeoutMs: 900000,
});

function positiveInt(defaultValue: number, min = 1, max = Number.MAX_SAFE_INTEGER) {
  return Schema.natural().min(min).max(max).default(defaultValue);
}

function nonnegativeInt(defaultValue: number, max = Number.MAX_SAFE_INTEGER) {
  return Schema.natural().min(0).max(max).default(defaultValue);
}

export const Config = Schema.object({
  recoveryMode: Schema.union([Schema.const('strict'), Schema.const('heuristic')]).default(DEFAULT_CONFIG.recoveryMode)
    .description('Strict uses source readings and supported mappings. Heuristic also recovers characters, layout and connections, searches across text boxes and adds outline excerpts'),
  renderDpi: positiveInt(DEFAULT_CONFIG.renderDpi, MIN_RENDER_DPI, MAX_RENDER_DPI)
    .description(`Default rasterization resolution for PDF pages, slides, and worksheet ranges (DPI, ${MIN_RENDER_DPI}-${MAX_RENDER_DPI})`),
  documentReadBytes: nonnegativeInt(DEFAULT_CONFIG.documentReadBytes)
    .description('Target byte budget for a default document text read window when no explicit line limit is requested (bytes; 0 follows readMaxBytes)'),
  readLimit: positiveInt(DEFAULT_CONFIG.readLimit)
    .description('Maximum number of lines returned by one read tool call and maximum search context lines on either side of a match'),
  readMaxLineLength: positiveInt(DEFAULT_CONFIG.readMaxLineLength, 2)
    .description('Maximum length of a single projected reading line and table cell preview in UTF-16 code units (minimum 2)'),
  readMaxBytes: positiveInt(DEFAULT_CONFIG.readMaxBytes)
    .description('Maximum byte size of a single read tool text response (bytes)'),
  maxInputBytes: positiveInt(DEFAULT_CONFIG.maxInputBytes)
    .description('Maximum source document file size accepted for reading, rendering, or export (bytes)'),
  maxUncompressedBytes: positiveInt(DEFAULT_CONFIG.maxUncompressedBytes)
    .description('Maximum cumulative uncompressed byte size when expanding an OOXML, EPUB, or CFB container (bytes)'),
  maxArtifactBytes: positiveInt(DEFAULT_CONFIG.maxArtifactBytes)
    .description('Maximum cumulative byte size of artifacts and views produced by one parse, projection, or export operation (bytes)'),
  maxArchiveEntries: positiveInt(DEFAULT_CONFIG.maxArchiveEntries)
    .description('Maximum number of ZIP or CFB entries allowed when inspecting or reading a document container'),
  maxNestingDepth: positiveInt(DEFAULT_CONFIG.maxNestingDepth)
    .description('Maximum nesting depth allowed for XML, HTML, CSS imports, diagrams, and PDF structure trees'),
  maxEmbeddedDepth: nonnegativeInt(DEFAULT_CONFIG.maxEmbeddedDepth)
    .description('Maximum nesting depth for recursively extracting embedded Office documents (0 disables nested extraction)'),
  maxDocumentPages: positiveInt(DEFAULT_CONFIG.maxDocumentPages)
    .description('Maximum number of pages or slides processed in one whole-document read or multi-page export'),
  maxOverviewPanels: nonnegativeInt(DEFAULT_CONFIG.maxOverviewPanels)
    .description('Maximum number of panels combined into one read_image overview sheet (0 follows maxDocumentPages within attachment image limits)'),
  pdfFirstPageThreshold: nonnegativeInt(DEFAULT_CONFIG.pdfFirstPageThreshold)
    .description('At this PDF page count, default text reads use page-local windows and a page continuation (0 disables)'),
  maxRangeCells: positiveInt(DEFAULT_CONFIG.maxRangeCells)
    .description('Maximum total cell area (rows x columns) across distinct explicit worksheet ranges in one selection'),
  maxImageBytes: positiveInt(DEFAULT_CONFIG.maxImageBytes)
    .description('Maximum encoded byte size for a single rendered or embedded image (bytes)'),
  maxImagePixels: positiveInt(DEFAULT_CONFIG.maxImagePixels)
    .description('Maximum total pixel count (width x height) for a single rendered or embedded image'),
  maxQueuedJobs: positiveInt(DEFAULT_CONFIG.maxQueuedJobs)
    .description('Maximum number of queued document jobs waiting behind the active job per workspace'),
  workerMemoryLimitMb: nonnegativeInt(DEFAULT_CONFIG.workerMemoryLimitMb)
    .description('V8 old-space heap limit for document workers in MiB (0 derives automatically from artifact budgets)'),
  workerIdleMs: nonnegativeInt(DEFAULT_CONFIG.workerIdleMs, MAX_TIMEOUT_MS)
    .description('Idle lifetime for Word, workbook and ebook parser threads and the PDF page index (ms, 0 disables reuse)'),
  workerIdleMemoryMb: nonnegativeInt(DEFAULT_CONFIG.workerIdleMemoryMb)
    .description('Combined V8 heap and external memory threshold for keeping idle parser threads, PDF page indexes, and decoded state caches (MiB, 0 disables reuse)'),
  pdfMaxWorkers: positiveInt(DEFAULT_CONFIG.pdfMaxWorkers, 1, 256)
    .description('Maximum simultaneous PDF text tasks including the main worker (1 runs sequentially)'),
  cacheMaxBytes: nonnegativeInt(DEFAULT_CONFIG.cacheMaxBytes)
    .description('Maximum disk size of the per-workspace artifact cache and persisted docio resource store before LRU eviction (bytes; 0 disables automatic eviction)'),
  totalTimeoutMs: positiveInt(DEFAULT_CONFIG.totalTimeoutMs, 1, MAX_TIMEOUT_MS)
    .description('End-to-end deadline for a single read or read_image tool call and its internal stages (ms)'),
  exportTimeoutMs: positiveInt(DEFAULT_CONFIG.exportTimeoutMs, 1, MAX_TIMEOUT_MS)
    .description('End-to-end deadline for a single export tool call and its internal stages (ms)'),
});

const POSITIVE_KEYS = [
  'renderDpi',
  'readLimit',
  'readMaxLineLength',
  'readMaxBytes',
  'maxInputBytes',
  'maxUncompressedBytes',
  'maxArtifactBytes',
  'maxArchiveEntries',
  'maxNestingDepth',
  'maxDocumentPages',
  'maxRangeCells',
  'maxImageBytes',
  'maxImagePixels',
  'maxQueuedJobs',
  'pdfMaxWorkers',
  'totalTimeoutMs',
  'exportTimeoutMs',
] as const;

const NONNEGATIVE_KEYS = [
  'documentReadBytes',
  'maxEmbeddedDepth',
  'maxOverviewPanels',
  'pdfFirstPageThreshold',
  'workerMemoryLimitMb',
  'workerIdleMs',
  'workerIdleMemoryMb',
  'cacheMaxBytes',
] as const;

const TIMEOUT_KEYS = [
  'workerIdleMs',
  'totalTimeoutMs',
  'exportTimeoutMs',
] as const;

function definedEntries<T extends object>(value: T | undefined): Partial<T> {
  if (!value) return {};
  return Object.fromEntries(Object.entries(value).filter(([, entry]) => entry !== undefined)) as Partial<T>;
}

export function resolveConfig(input: PartialDocumentConfig = {}): DocumentConfig {
  const resolved: DocumentConfig = {
    ...DEFAULT_CONFIG,
    ...definedEntries(input),
  };
  if (resolved.recoveryMode !== 'strict' && resolved.recoveryMode !== 'heuristic') {
    throw new TypeError('document-io: recoveryMode must be strict or heuristic');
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
  if (resolved.renderDpi < MIN_RENDER_DPI || resolved.renderDpi > MAX_RENDER_DPI) {
    throw new TypeError(`document-io: renderDpi must be an integer from ${MIN_RENDER_DPI} to ${MAX_RENDER_DPI}`);
  }
  if (resolved.pdfMaxWorkers > 256) {
    throw new TypeError('document-io: pdfMaxWorkers must be an integer from 1 to 256');
  }
  return resolved;
}

export function resolveAdapterCaps(config: PartialDocumentConfig = {}): AdapterCaps {
  return resolveConfig(config);
}

export function effectiveDocumentReadBytes(caps: Pick<DocumentConfig, 'documentReadBytes' | 'readMaxBytes'>): number {
  return caps.documentReadBytes > 0 ? Math.min(caps.documentReadBytes, caps.readMaxBytes) : caps.readMaxBytes;
}

export function effectiveMaxOverviewPanels(caps: Pick<DocumentConfig, 'maxOverviewPanels' | 'maxDocumentPages'>): number {
  return caps.maxOverviewPanels > 0 ? Math.min(caps.maxOverviewPanels, caps.maxDocumentPages) : caps.maxDocumentPages;
}

export function positiveConfigValue(value: number | undefined, fallback: number): number {
  return typeof value === 'number' && Number.isSafeInteger(value) && value > 0 ? value : fallback;
}

export function nonnegativeConfigValue(value: number | undefined, fallback: number): number {
  return typeof value === 'number' && Number.isSafeInteger(value) && value >= 0 ? value : fallback;
}

export function resolveDecodedStateCacheChars(workerIdleMemoryMb: number): number {
  if (!Number.isSafeInteger(workerIdleMemoryMb) || workerIdleMemoryMb <= 0) return 0;
  return workerIdleMemoryMb * 256 * 1024;
}

export function resolveWorkerHeapMb(
  config: Partial<Pick<DocumentConfig, 'workerMemoryLimitMb' | 'maxArtifactBytes' | 'maxImageBytes'>>,
  mode: 'default' | 'word' | 'image' = 'default',
): number {
  const configured = config.workerMemoryLimitMb ?? DEFAULT_CONFIG.workerMemoryLimitMb;
  if (Number.isSafeInteger(configured) && configured > 0) return configured;
  const artifactBytes = positiveConfigValue(config.maxArtifactBytes, DEFAULT_CONFIG.maxArtifactBytes);
  const baseMb = Math.max(256, Math.ceil(artifactBytes / 524288));
  if (mode === 'word') {
    return Math.max(baseMb, 1408);
  }
  if (mode === 'image') {
    const imageBytes = positiveConfigValue(config.maxImageBytes, DEFAULT_CONFIG.maxImageBytes);
    return Math.max(256, Math.ceil(imageBytes / MEBIBYTE) * 8 + 128);
  }
  return baseMb;
}
