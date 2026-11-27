import type { DocumentConfig, ContainerPreparation } from './service-types.js';

export const WORKER_REQUEST_TIMEOUT_MS = 180_000;

export type WorkerOperation = 'health' | 'inspect' | 'prepare_legacy' | 'prepare_slide_pdf' | 'prepare_range'
  | 'parse' | 'pdf_text_document' | 'pdf_text_page' | 'render_page'
  | 'word_binary' | 'word_legacy' | 'word_prepare_doc' | 'word_math' | 'word_image';
export interface WorkerRequestData {
  source?: string;
  outputDir?: string;
  format?: string;
  backend?: string;
  page?: number;
  pageLimit?: boolean;
  expectedPageCount?: number;
  selection?: object | null;
  valueOrigin?: string;
  parserFingerprint?: string;
  renderFingerprint?: string;
  crop?: object;
  config?: Partial<DocumentConfig>;
  failure?: Record<string,unknown>;
}
export interface WorkerRequestOptions { signal?: AbortSignal; timeoutMs?: number }
export interface WorkerResult {
  artifacts?: Record<string, string>;
  parseFingerprint?: string;
  pdfTextFingerprint?: string;
  workbookFingerprint?: string;
  renderFingerprint?: string;
  parserFingerprint?: string;
  serializerVersion?: string;
  format?: string;
  page?: number | null;
  pageCount?: number | null;
  slideCount?: number | null;
  pageKind?: string | null;
  locationKind?: string;
  profile?: string;
  processing?: string;
  totalLines?: number;
  width?: number;
  height?: number;
  crop?: Record<string, unknown> | null;
  renderer?: string;
  warnings?: string[];
  coverage?: Record<string, unknown>;
  selection?: object;
  modified?: boolean;
  paddingBytes?: number;
  sourceSha256?: string;
  preparedSha256?: string;
  payloadBytes?: number;
  containerPreparation?: ContainerPreparation;
  mappingVersion?: string;
  hiddenSlides?: number[];
  [key: string]: unknown;
}
export interface WorkerClient {
  readonly generation?: number;
  request(op: WorkerOperation, data?: WorkerRequestData, options?: WorkerRequestOptions): Promise<WorkerResult>;
  dispose(): Promise<void>;
  cleanupFailure: unknown;
}
