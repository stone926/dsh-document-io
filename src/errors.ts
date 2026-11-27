export interface DocumentErrorOptions { stage?: string; retryable?: boolean; backend?: string; reason?: string; [key: string]: unknown }
export class DocumentError extends Error {
  code: string;
  stage: string;
  retryable: boolean;
  details: Record<string, unknown>;
  backend?: string;
  reason?: string;
  constructor(code: string, message: string, { stage = 'document', retryable = false, ...details }: DocumentErrorOptions = {}) {
    super(message);
    this.name = 'DocumentError';
    this.code = code;
    this.stage = stage;
    this.retryable = retryable;
    this.details = details;
    if (typeof details.backend === 'string') this.backend = details.backend;
    if (typeof details.reason === 'string') this.reason = details.reason;
  }
}

const SOURCE_FAILURES = new Set([
  'DOCUMENT_CORRUPT', 'DOCUMENT_ENCRYPTED', 'DOCUMENT_TYPE_MISMATCH', 'DOCUMENT_UNSUPPORTED_FORMAT',
  'DOCUMENT_INVALID_FORMAT', 'DOCUMENT_ROOT_CONTENT_UNSUPPORTED', 'DOCUMENT_TOO_LARGE', 'DOCUMENT_PARSE_FAILED',
  'DOCUMENT_WORKER_PROTOCOL', 'DOCUMENT_PAGE_OUT_OF_RANGE', 'DOCUMENT_INVALID_ARGUMENT', 'INVALID_ARGS',
]);

export const MEMORY_EXHAUSTED = 'memory-exhausted';

export function isSourceFailure(code: unknown, reason?: unknown): boolean {
  return typeof code === 'string' && SOURCE_FAILURES.has(code) && reason !== MEMORY_EXHAUSTED;
}

export function sizeBudgetError(message: string, actual: number, limit: number, options: DocumentErrorOptions = {}) {
  return new DocumentError('DOCUMENT_TOO_LARGE', `${message} (actual=${actual} bytes; limit=${limit} bytes).`,
    { ...options, actual, limit, unit: 'bytes' });
}

export function aborted(signal?: AbortSignal) {
  if (signal?.aborted) throw abortError();
}

export function abortError(): DocumentError {
  return new DocumentError('FS_ABORTED', 'Document operation cancelled.', { retryable: true });
}

export function workerTimeoutError(): DocumentError {
  return new DocumentError('DOCUMENT_TIMEOUT', 'Document processing exceeded its time budget.', { retryable: true });
}
