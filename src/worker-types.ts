import type { DocumentConfig, ContainerPreparation } from './service-types.js';
import type { StaticImageBackend } from './office/office-static-image.js';
import type { WordPictureTransform } from './word/word-types.js';
import type { RecoveryMode } from './recovery-policy.js';

export const WORKER_REQUEST_TIMEOUT_MS = 180_000;

export type WorkerOperation = 'health' | 'inspect' | 'prepare_legacy' | 'prepare_slide_pdf' | 'prepare_range'
  | 'parse' | 'workbook_inventory' | 'pdf_figure' | 'pdf_attachments' | 'pdf_copy_pages' | 'pdf_text_document' | 'pdf_text_page' | 'render_page' | 'render_pages' | 'render_static_image'
  | 'word_binary' | 'word_legacy' | 'word_prepare_doc' | 'prepare_doc_field_visibility';
export interface OriginalPptSource { file: string; sha256: string }
export interface WorkerRequestData {
  recoveryMode?: RecoveryMode;
  source?: string;
  outputDir?: string;
  format?: string;
  backend?: string;
  page?: number;
  figure?: number;
  pages?: import('./view/pages.js').PageSelection;
  maxImages?: number;
  maxTotalBytes?: number;
  slidePages?: readonly number[];
  originalPpt?: OriginalPptSource;
  originalDocSha256?: string;
  embeddedDepth?: number;
  pageLimit?: boolean;
  expectedPageCount?: number;
  selection?: object | null;
  allWorksheets?: true;
  worksheetProbe?: import('./view/worksheet-reference.js').WorksheetProbe;
  valueOrigin?: string;
  parserFingerprint?: string;
  renderFingerprint?: string;
  crop?: object;
  imagePlan?: { bytes: number; sha256: string; width: number; height: number; backend?: StaticImageBackend } & WordPictureTransform;
  config?: Partial<DocumentConfig>;
  failure?: Record<string,unknown>;
}
export interface WorkerRequestOptions { signal?: AbortSignal; timeoutMs?: number }
export interface WorkerResult {
  artifacts?: Record<string, string>;
  parseFingerprint?: string;
  pdfTextFingerprint?: string;
  workbookFingerprint?: string;
  sheetNames?: string[];
  sourceChartSheets?: { name: string; order: number }[];
  selections?: import('./grid-types.js').Selection[];
  renderFingerprint?: string;
  parserFingerprint?: string;
  serializerVersion?: string;
  format?: string;
  page?: number | null;
  pageCount?: number | null;
  slideCount?: number | null;
  selectedSlides?: number[];
  pageKind?: string | null;
  locationKind?: string;
  profile?: string;
  processing?: string;
  totalLines?: number;
  width?: number;
  height?: number;
  dpi?: number;
  renderedPages?: { page: number; artifact: string; width: number; height: number; crop?: Record<string, unknown> | null; warnings: string[] }[];
  crop?: Record<string, unknown> | null;
  renderer?: string;
  warnings?: string[];
  coverage?: Record<string, unknown>;
  selection?: object;
  modified?: boolean;
  paddingBytes?: number;
  fieldVisibilityEdits?: number;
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
