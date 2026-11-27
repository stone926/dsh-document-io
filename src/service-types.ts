import type { Selection } from './grid-types.js';
import type { Crop, WorksheetRenderPreparation, WorksheetVisibility } from './resource-types.js';
export type { Selection } from './grid-types.js';
export type { Crop } from './resource-types.js';
import type { WorkerResult, WorkerClient } from './worker-types.js';
import type { OfficeNormalizer, OfficePdfAdapter, OfficeRangeRenderer } from './office-adapter.js';
import type { WordReaderClient } from './word-reader-types.js';
import type { SetupManager } from './setup-manager.js';

export type { DocumentFormat } from './document-formats.js';
export interface SourceInfo { kind: string; version?: string; size?: number }
export interface Source {
  identity: string; path: string; version?: string; size?: number; scope?: string; world?: string;
  stat(signal?: AbortSignal): Promise<SourceInfo | undefined | null>;
  open(signal?: AbortSignal, maxBytes?: number): AsyncIterable<Uint8Array> | Promise<AsyncIterable<Uint8Array>>;
}
export interface ContainerPreparation { schema: string; paddingBytes: number; sourceSha256: string; preparedSha256: string }
export interface SourceSnapshot { file: string; directory: string; hash: string; cfb?: boolean; outputDir?: string; version?: string; containerPreparation?: ContainerPreparation }
export interface ImageLimits { maxImageBytes?: number; maxMessageImageBytes?: number; maxImagePixels?: number; maxImageDimension?: number; acceptedMimeTypes?: string[] }
export interface GridConfig { maxCellCharacters?: number }
export interface DocumentConfig {
  runtime?: { pythonSource?: string; uvPath?: string; proxyUrl?: string; caFile?: string; offline?: boolean };
  maxInputBytes: number; maxDocumentPages: number; maxQueuedJobs: number;
  parseTimeoutMs: number; pdfTextTimeoutMs: number; officeRenderTimeoutMs: number; pdfPageRenderTimeoutMs: number; metadataTimeoutMs: number;
  lockTimeoutMs: number;
  cacheMaxBytes: number; maxViewBytes: number; maxArtifactBytes: number; maxImageBytes: number;
  maxImagePixels: number; renderDpi: number; maxLineChars: number; maxOutputBytes: number; maxLines: number;
  enableWorksheetRangeImages: boolean; totalTimeoutMs: number;
  maxWorkbookSheets: number; maxWorkbookCells: number; maxSelectedCells: number; maxRangeCells: number;
  maxSharedStrings: number; maxSharedStringBytes: number; maxXmlBytes: number; maxXmlDepth: number; maxWorkbookObjects: number;
  maxXmlNodes?: number; maxXmlTextChars?: number; maxWordObjects?: number;
  pythonPath?: string; exportTimeoutMs?: number;
  resourceNamespace?: string; documentReadBytes?: number; maxImageDimension?: number;
  maxArchiveEntries?: number; maxUncompressedBytes?: number; grid?: GridConfig;
  readLimit?: number; readMaxLineLength?: number; readMaxBytes?: number;
  lineWidth?: number;
}
export interface ServiceArgs {
  source: Source; format: string; workspace?: string; signal?: AbortSignal;
  page?: number; slidePages?: readonly number[]; selection?: Selection; sheet?: string; range?: string;
  offset?: number; limit?: number; cursor?: string; parserFingerprint?: string;
  resourceUri?: string; intent?: 'image' | 'text'; exportFormat?: string;
  pages?: string | number[]; include_assets?: boolean; dpi?: number; imageLimits?: ImageLimits;
  crop?: Crop; expectedPageCount?: number; derivation?: Record<string, unknown>;
}
export interface ParseMetadata extends WorkerResult {
  derivedId?: string; sourceFormat?: string; sourceVersion?: string;
  sourceSha256?: string; normalizedFormat?: string; normalizedSha256?: string; normalizerFingerprint?: string;
  explicitRecalculation?: boolean; containerPreparation?: ContainerPreparation; normalization?: ParseMetadata;
  selection?: Selection & { kind?: 'all' | 'pages'; pages?: number[] };
}
export interface DerivedArtifact { metadata: ParseMetadata; artifacts: Record<string, Buffer> }
export interface RenderResult extends ParseMetadata {
  image: Buffer; renderId?: string; width: number; height: number;
  pageCount?: number; page?: number; renderer?: string; pageKind?: string; mapping?: string;
  sourceSlideHidden?: boolean; sourceWorksheetOrder?: number;
  worksheetVisibility?: WorksheetVisibility; worksheetRenderPreparation?: WorksheetRenderPreparation;
}
export interface PageRenderResult extends RenderResult { pageCount: number; page: number; renderer: string; renderFingerprint: string }
export interface ServiceDependencies {
  decodedStates?: import('./decoded-states.js').DecodedStates;
  workspace: string; officeWorker?: WorkerClient; worker?: WorkerClient; workbookWorker?: WorkerClient; rendererWorker?: WorkerClient; pdfTextWorker?: WorkerClient;
  setup?: Pick<SetupManager, 'resolveBinding'>;
  wordReader?: WordReaderClient;
  normalizer?: OfficeNormalizer; rangeRenderer?: OfficeRangeRenderer;
  officePdf?: OfficePdfAdapter; provider?: unknown; getOfficeProvider?: () => unknown;
}
