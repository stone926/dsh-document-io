import type { GridOptions } from '../grid-types.js';
import type { DocumentError } from '../errors.js';
import type { WordEvidenceRoute, WordPictureTransform } from './word-types.js';
import type { StaticImageBackend } from '../office/office-static-image.js';

export interface WordStoredFile { file: string; sha256: string }

export interface WordBuiltFile { file: string; bytes: number; sha256: string }

export interface WordBodyRequest { source: WordStoredFile; key: string; outputDir: string; reading: WordReadingRequest }
export interface WordBodyResult { manifest: WordBuiltFile; chunks: WordBuiltFile[] }
export interface WordEvidenceRequest {
  graph: WordStoredFile;
  sourceHash: string;
  outputDir: string;
  route: WordEvidenceRoute;
  reading: WordReadingRequest;
}
export interface WordEvidenceResult { manifest: WordBuiltFile; chunks: WordBuiltFile[]; knownLoss: boolean }

export interface WordProjectionLimits {
  lineWidth: number; maxOutputBytes: number; maxTableRowBytes: number; grid: GridOptions;
}

export interface WordReadingRequest { alias: string; format: string; limits: WordProjectionLimits }

export interface WordBuildRequest {
  source: string;
  outputDir: string;
  origin: 'original' | 'normalized';
  original?: { legacy: WordStoredFile; preparation?: Record<string, unknown> };
  normalization?: Record<string, unknown>;
  evidence?: WordEvidenceRoute;
  skipReading?: boolean;
  headinglessLines?: number;
  deferLargeBody?: boolean;
  reading: WordReadingRequest;
}

export interface WordBuiltGraph {
  sourceSha256: string;
  originalSha256?: string;
  graph: WordBuiltFile;
  reading?: WordBuiltFile;
  index?: WordBuiltFile;
  metadataKnownLoss?: boolean;
}

export interface WordBuildResult extends WordBuiltGraph {
  evidence?: WordEvidenceResult;
  evidenceError?: DocumentError;
}


export type WordImageSource = { package: WordStoredFile; part: string } | { bytes: Uint8Array };

export interface WordPreviewRequest extends WordPictureTransform {
  image: WordImageSource;
  bytes: number; sha256: string;
  width: number; height: number; backend?: StaticImageBackend;
}

export interface WordXmlTarget { locator: Record<string, unknown>; attributes: Record<string, unknown> }

export interface WordReaderClient {
  diagram(request: import('../doc/doc-drawing-render.js').DiagramRequest, signal?: AbortSignal): Promise<Buffer>;
  fingerprint(signal?: AbortSignal): Promise<string>;
  build(request: WordBuildRequest, signal?: AbortSignal): Promise<WordBuildResult>;
  body?(request: WordBodyRequest, signal?: AbortSignal): Promise<WordBodyResult | undefined>;
  evidence?(request: WordEvidenceRequest, signal?: AbortSignal): Promise<WordEvidenceResult>;
  preview(request: WordPreviewRequest, signal?: AbortSignal): Promise<Buffer>;
  parts(source: WordStoredFile, names: readonly string[], signal?: AbortSignal): Promise<(Buffer | undefined)[]>;
  sourceXml(source: WordStoredFile, targets: readonly WordXmlTarget[], signal?: AbortSignal): Promise<(string | undefined)[]>;
  dispose(): Promise<void>;
}
