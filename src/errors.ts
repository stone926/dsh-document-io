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

const allocationCodes = new Set(['ENOMEM', 'Z_MEM_ERROR', 'ERR_MEMORY_ALLOCATION_FAILED', 'ERR_WORKER_OUT_OF_MEMORY']);

export function memoryFailure(error: unknown): DocumentError | undefined {
  const seen = new Set<Error>();
  for (let cause = error; cause instanceof Error && !seen.has(cause); cause = cause.cause) {
    seen.add(cause);
    if (cause instanceof DocumentError && cause.reason === MEMORY_EXHAUSTED) return cause;
    const system = cause as NodeJS.ErrnoException;
    if (allocationCodes.has(system.code ?? '') || system.errno === -12 ||
      cause instanceof RangeError && /^Array buffer allocation failed$/i.test(cause.message) ||
      /^(?:std::bad_alloc|out of memory)$/i.test(cause.message)) {
      return new DocumentError('DOCUMENT_TOO_LARGE', 'The document worker ran out of memory.', { stage: 'worker', reason: MEMORY_EXHAUSTED, retryable: true });
    }
  }
  return undefined;
}

export function isSourceFailure(code: unknown, reason?: unknown): boolean {
  return typeof code === 'string' && SOURCE_FAILURES.has(code) && reason !== MEMORY_EXHAUSTED;
}

export function sizeBudgetError(message: string, actual: number, limit: number, options: DocumentErrorOptions = {}) {
  return new DocumentError('DOCUMENT_TOO_LARGE', `${message} (actual=${actual} bytes; limit=${limit} bytes).`,
    { ...options, actual, limit, unit: 'bytes' });
}

export function aborted(signal?: AbortSignal) {
  if (!signal?.aborted) return;
  const reason = signal.reason as { name?: unknown } | undefined;
  if (reason?.name === 'TimeoutError') throw workerTimeoutError();
  throw abortError();
}

export function abortError(): DocumentError {
  return new DocumentError('FS_ABORTED', 'Document operation cancelled.', { retryable: true });
}

export function workerTimeoutError(): DocumentError {
  return new DocumentError('DOCUMENT_TIMEOUT', 'Document processing exceeded its time budget.', { retryable: true });
}

export function assertWorkerProtocol(condition: unknown): asserts condition {
  if (!condition) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Worker produced an invalid or incomplete document artifact.');
}
