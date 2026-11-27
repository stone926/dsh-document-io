import Schema from '@deepseek-ai/schemastery';
import type { DocumentConfig } from './service-types.js';
import { GRID_DEFAULTS } from './grid.js';

const MEBIBYTE = 1024 * 1024;
const GIBIBYTE = 1024 * MEBIBYTE;

export const DEFAULT_CONFIG = Object.freeze({
  resourceNamespace: 'dsh-local-v4',
  runtime: Object.freeze({ offline: false }),
  enableWorksheetRangeImages: true,
  documentReadBytes: 16384,
  maxInputBytes: 100 * MEBIBYTE,
  maxDocumentPages: 2000,
  maxQueuedJobs: 32,
  parseTimeoutMs: 180000,
  officeRenderTimeoutMs: 120000,
  pdfPageRenderTimeoutMs: 30000,
  pdfTextTimeoutMs: 120000,
  metadataTimeoutMs: 120000,
  lockTimeoutMs: 120000,
  totalTimeoutMs: 240000,
  exportTimeoutMs: 900000,
  grid: Object.freeze({
    maxCellCharacters: GRID_DEFAULTS.maxCellCharacters,
  }),
  maxSelectedCells: 1000000,
  maxWorkbookCells: 1000000,
  maxRangeCells: 2000000,
  maxWorkbookSheets: 256,
  maxArchiveEntries: 50000,
  maxUncompressedBytes: GIBIBYTE,
  maxSharedStrings: 200000,
  maxSharedStringBytes: 16 * MEBIBYTE,
  maxXmlBytes: 512 * MEBIBYTE,
  maxXmlDepth: 64,
  maxWorkbookObjects: 10000,
  maxXmlNodes: 10000000,
  maxXmlTextChars: 16777216,
  maxWordObjects: 400000,
  cacheMaxBytes: 2 * GIBIBYTE,
  renderDpi: 144,
  readLimit: 2000,
  readMaxLineLength: 2000,
  readMaxBytes: 51200,
} as const);

const runtimeSchema = Schema.object({
  pythonSource: Schema.string()
    .description('Explicit base interpreter on the Host; dependencies are installed into a separate private venv.'),
  uvPath: Schema.string(),
  proxyUrl: Schema.string().role('secret'),
  caFile: Schema.string(),
  offline: Schema.boolean().default(DEFAULT_CONFIG.runtime.offline),
});

const gridSchema = Schema.object({
  maxCellCharacters: Schema.number().step(1).min(64).max(Number.MAX_SAFE_INTEGER)
    .default(DEFAULT_CONFIG.grid.maxCellCharacters),
});

const PDF_TEXT_TIMEOUT_DESCRIPTION =
  'Worker deadline for one native PDF text extraction, bounded by the total call deadline.';
const METADATA_TIMEOUT_DESCRIPTION =
  'Per-request deadline for worker metadata operations (health, inspect, prepare_legacy); '
  + 'bounds a whole request, not its queued time.';
const LOCK_TIMEOUT_DESCRIPTION =
  'Maximum wait for a durable resource mount or alias lock before DOCUMENT_BUSY is reported; '
  + 'the caller signal and totalTimeoutMs still bound the operation.';
const MAX_XML_BYTES_DESCRIPTION =
  'Decompressed XML byte budget for one document part; a memory-protection ceiling on expanded XML, '
  + 'not an input-file limit (containers are bounded by maxInputBytes).';

export const Config = Schema.object({
  resourceNamespace: Schema.string().default(DEFAULT_CONFIG.resourceNamespace),
  pythonPath: Schema.string()
    .description('Legacy worker path; remove this setting and select a base interpreter in Document environment.'),
  runtime: runtimeSchema,
  enableWorksheetRangeImages: Schema.boolean().default(DEFAULT_CONFIG.enableWorksheetRangeImages)
    .description('Allow exact worksheet range images through the DSH Host Office service on supported runtimes.'),
  documentReadBytes: Schema.number().default(DEFAULT_CONFIG.documentReadBytes),
  maxInputBytes: Schema.number().default(DEFAULT_CONFIG.maxInputBytes),
  maxDocumentPages: Schema.number().default(DEFAULT_CONFIG.maxDocumentPages),
  maxQueuedJobs: Schema.number().default(DEFAULT_CONFIG.maxQueuedJobs),
  parseTimeoutMs: Schema.number().default(DEFAULT_CONFIG.parseTimeoutMs),
  officeRenderTimeoutMs: Schema.number().default(DEFAULT_CONFIG.officeRenderTimeoutMs),
  pdfPageRenderTimeoutMs: Schema.number().default(DEFAULT_CONFIG.pdfPageRenderTimeoutMs),
  pdfTextTimeoutMs: Schema.number().default(DEFAULT_CONFIG.pdfTextTimeoutMs)
    .description(PDF_TEXT_TIMEOUT_DESCRIPTION),
  metadataTimeoutMs: Schema.number().default(DEFAULT_CONFIG.metadataTimeoutMs)
    .description(METADATA_TIMEOUT_DESCRIPTION),
  lockTimeoutMs: Schema.number().default(DEFAULT_CONFIG.lockTimeoutMs)
    .description(LOCK_TIMEOUT_DESCRIPTION),
  totalTimeoutMs: Schema.number().default(DEFAULT_CONFIG.totalTimeoutMs),
  exportTimeoutMs: Schema.number().default(DEFAULT_CONFIG.exportTimeoutMs),
  grid: gridSchema,
  maxSelectedCells: Schema.number().default(DEFAULT_CONFIG.maxSelectedCells),
  maxWorkbookCells: Schema.number().default(DEFAULT_CONFIG.maxWorkbookCells),
  maxRangeCells: Schema.number().default(DEFAULT_CONFIG.maxRangeCells),
  maxWorkbookSheets: Schema.number().default(DEFAULT_CONFIG.maxWorkbookSheets),
  maxArchiveEntries: Schema.number().default(DEFAULT_CONFIG.maxArchiveEntries),
  maxUncompressedBytes: Schema.number().default(DEFAULT_CONFIG.maxUncompressedBytes),
  maxSharedStrings: Schema.number().default(DEFAULT_CONFIG.maxSharedStrings),
  maxSharedStringBytes: Schema.number().default(DEFAULT_CONFIG.maxSharedStringBytes),
  maxXmlBytes: Schema.number().default(DEFAULT_CONFIG.maxXmlBytes)
    .description(MAX_XML_BYTES_DESCRIPTION),
  maxXmlDepth: Schema.number().default(DEFAULT_CONFIG.maxXmlDepth),
  maxWorkbookObjects: Schema.number().default(DEFAULT_CONFIG.maxWorkbookObjects),
  maxXmlNodes: Schema.number().default(DEFAULT_CONFIG.maxXmlNodes),
  maxXmlTextChars: Schema.number().default(DEFAULT_CONFIG.maxXmlTextChars),
  maxWordObjects: Schema.number().default(DEFAULT_CONFIG.maxWordObjects),
  cacheMaxBytes: Schema.number().default(DEFAULT_CONFIG.cacheMaxBytes),
  renderDpi: Schema.number().default(DEFAULT_CONFIG.renderDpi),
  readLimit: Schema.number().default(DEFAULT_CONFIG.readLimit),
  readMaxLineLength: Schema.number().default(DEFAULT_CONFIG.readMaxLineLength),
  readMaxBytes: Schema.number().default(DEFAULT_CONFIG.readMaxBytes),
});

export interface AdapterCaps extends Partial<DocumentConfig> {
  readLimit: number;
  readMaxBytes: number;
  documentReadBytes: number;
  maxSourceBytes: number;
  resourceNamespace: string;
  totalTimeoutMs: number;
  exportTimeoutMs: number;
}

const POSITIVE_CAPS = [
  'readLimit',
  'readMaxLineLength',
  'readMaxBytes',
  'maxSourceBytes',
  'totalTimeoutMs',
  'exportTimeoutMs',
  'documentReadBytes',
  'maxRangeCells',
] as const;

export function resolveAdapterCaps(config: Partial<DocumentConfig>): AdapterCaps {
  const caps = {
    readLimit: DEFAULT_CONFIG.readLimit,
    readMaxLineLength: DEFAULT_CONFIG.readMaxLineLength,
    readMaxBytes: DEFAULT_CONFIG.readMaxBytes,
    totalTimeoutMs: DEFAULT_CONFIG.totalTimeoutMs,
    exportTimeoutMs: DEFAULT_CONFIG.exportTimeoutMs,
    documentReadBytes: DEFAULT_CONFIG.documentReadBytes,
    maxRangeCells: DEFAULT_CONFIG.maxRangeCells,
    resourceNamespace: DEFAULT_CONFIG.resourceNamespace,
    ...config,
    enableWorksheetRangeImages: config.enableWorksheetRangeImages ?? DEFAULT_CONFIG.enableWorksheetRangeImages,
    maxSourceBytes: config.maxInputBytes ?? DEFAULT_CONFIG.maxInputBytes,
  };
  for (const key of POSITIVE_CAPS) {
    if (!Number.isSafeInteger(caps[key]) || caps[key] < 1) {
      throw new TypeError(`document-io: ${key} must be a positive safe integer`);
    }
  }
  return caps;
}
