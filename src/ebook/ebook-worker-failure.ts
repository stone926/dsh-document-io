import { DocumentError } from '../errors.js';

export type EbookWorkerOperation = 'parse' | 'image';

export interface EbookWorkerFailure {
  code: string;
  message: string;
  details: Record<string, unknown>;
}

interface FixedFailure {
  code: string;
  message: string;
  reason: string;
}

const EXCEPTION_TEXT_CAP = 512;
const FIXED_FAILURES: Record<EbookWorkerOperation, FixedFailure> = {
  parse: { code: 'DOCUMENT_CORRUPT', message: 'Electronic book parsing failed.', reason: 'ebook-parse-exception' },
  image: {
    code: 'DOCUMENT_RENDER_FAILED',
    message: 'Electronic book image rendering failed.',
    reason: 'ebook-image-exception',
  },
};

function exceptionText(error: unknown): string {
  return error instanceof Error ? `${error.name}: ${error.message}`.slice(0, EXCEPTION_TEXT_CAP) : 'non-error value';
}

export function failurePayload(error: unknown, operation: EbookWorkerOperation): EbookWorkerFailure {
  if (error instanceof DocumentError) {
    return { code: error.code, message: error.message, details: { ...error.details,
      ...(error.stage !== 'document' && { stage: error.stage }), ...(error.retryable && { retryable: true }) } };
  }
  const fixed = FIXED_FAILURES[operation];
  return {
    code: fixed.code,
    message: fixed.message,
    details: { backend: 'node-ebook', reason: fixed.reason, exception: exceptionText(error) },
  };
}
