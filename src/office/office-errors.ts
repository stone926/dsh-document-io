import { DocumentError, abortError } from '../errors.js';

const codes: Record<string, string> = {
  'input-too-large': 'DOCUMENT_TOO_LARGE', 'output-too-large': 'DOCUMENT_TOO_LARGE',
  'invalid-document': 'DOCUMENT_INVALID_FORMAT', 'unsupported-format': 'DOCUMENT_UNSUPPORTED_FORMAT',
  'invalid-output': 'DOCUMENT_INVALID_OUTPUT', 'invalid-request': 'DOCUMENT_INVALID_ARGUMENT', timeout: 'DOCUMENT_TIMEOUT',
  unavailable: 'DOCUMENT_BACKEND_UNAVAILABLE', busy: 'DOCUMENT_BUSY',
  'source-changed': 'DOCUMENT_SOURCE_CHANGED', failed: 'DOCUMENT_CONVERSION_FAILED',
};

const knownDiagnostics = new Map([
  ['Legacy Office input has an invalid or truncated compound-file header.', {
    detail: 'cfb-header-or-sector-layout',
    message: 'The legacy Office file has an invalid CFB header or its data is not aligned to the sector size declared in that header. Check whether the file was truncated or altered; the contents have not been repaired.',
  }],
  ['Legacy Office input must contain an OLE compound document.', {
    detail: 'cfb-signature-missing',
    message: 'This legacy Office format requires an OLE compound-file signature. The input does not have one.',
  }],
  ['Input is not a supported, bounded OOXML archive.', {
    detail: 'ooxml-archive-invalid-or-out-of-bounds',
    message: 'The input is not a valid supported OOXML archive, or it exceeds the archive validation limits.',
  }],
  ['The document contains no renderable pages.', {
    detail: 'no-renderable-pages',
    message: 'The document contains no pages that the Office backend can render.',
  }],
  ['The exact worksheet name does not exist or the workbook has no visible sheets.', {
    detail: 'worksheet-missing-or-not-visible',
    message: 'The requested worksheet was not found, or the workbook has no visible worksheets.',
  }],
  ['LibreOffice imported the input as an unexpected document type.', {
    detail: 'unexpected-imported-document-type',
    message: 'LibreOffice identified the input as a different document type than requested.',
  }],
  ['Invalid document part count.', {
    detail: 'invalid-document-part-count',
    message: 'The Office document reports an invalid number of parts.',
  }],
  ['Impress returned inconsistent slide dimensions.', {
    detail: 'inconsistent-slide-dimensions',
    message: 'The presentation backend returned inconsistent slide dimensions.',
  }],
  ['Impress returned invalid slide dimensions.', {
    detail: 'invalid-slide-dimensions',
    message: 'The presentation backend returned invalid slide dimensions.',
  }],
  ['Input does not contain a PDF header.', {
    detail: 'pdf-header-missing',
    message: 'The input does not contain the required PDF header.',
  }],
  ['LibreOffice returned no page dimensions.', {
    detail: 'page-dimensions-missing',
    message: 'The Office backend returned no page dimensions.',
  }],
  ['LibreOffice returned invalid page dimensions.', {
    detail: 'page-dimensions-invalid',
    message: 'The Office backend returned invalid page dimensions.',
  }],
  ['LibreOffice returned no Writer page rectangles.', {
    detail: 'writer-page-rectangles-missing',
    message: 'The Office backend returned no Writer page layout data.',
  }],
]);

const messageFor: Record<string, string> = {
  'input-too-large': 'The Office input exceeds the configured size limit.',
  'output-too-large': 'The Office output exceeds the configured size limit.',
  'invalid-document': 'The Office input is invalid or cannot be interpreted as the requested document format.',
  'unsupported-format': 'The Office backend does not support this input or conversion format.',
  'invalid-output': 'The Office backend produced an output that failed validation.',
  'invalid-request': 'The Office service rejected the requested conversion or selection.',
  timeout: 'The Office operation timed out; retry it if the problem persists.',
  unavailable: 'The DSH Office service is unavailable. Tell the user or retry later if temporary; do not substitute system soffice, npx, or another converter.',
  busy: 'The Office backend is busy. Retry the operation shortly.',
  'source-changed': 'The Office input changed during processing. Retry with a stable file.',
  failed: 'The Office backend failed without a classified reason; a retry succeeds only if the failure was '
    + 'transient. Its diagnostics are withheld because they can contain paths or document text.',
};

// Once a concrete alternative is available, the surface needs only the
// underlying cause. Preserve specific backend diagnostics and the original
// exception without changing errors held by other consumers of a shared job.
export function officeLayoutError(error: DocumentError, recovery: Record<string, string>): DocumentError {
  let message = error.message;
  if (error.reason === 'legacy-container-padding-unproven') message = `Cannot prepare the layout copy (${message})`;
  else if (message === messageFor.timeout) message = 'Office layout timed out.';
  else if (message === messageFor.failed) message = 'Office layout failed.';
  else if (message === messageFor.unavailable || error.details.missingCapability) message = 'Office Kit layout is unavailable.';
  const result = new DocumentError(error.code, message, {
    ...error.details, stage: error.stage, retryable: error.retryable, recovery,
  });
  Object.defineProperty(result, 'cause', { value: error, configurable: true, writable: true });
  return result;
}

const TRANSIENT_IO = new Set(['EBUSY', 'EAGAIN', 'EMFILE', 'ENFILE', 'ETIMEDOUT']);
const STORAGE_IO = new Set(['ENOSPC', 'EDQUOT', 'EACCES', 'EPERM', 'EROFS', 'EIO']);

export function officeError(error: unknown, backend: string, stage: string, signal?: AbortSignal): unknown {
  const detail = error && typeof error === 'object' ? error as Record<string, unknown> : {};
  if (signal?.aborted || detail.name === 'AbortError' || detail.code === 'FS_ABORTED') return abortError();
  if (error instanceof DocumentError || /^(FS_|DOCUMENT_)/.test(typeof detail.code === 'string' ? detail.code : '')) return error;
  const underlying = detail.name === 'OfficeKitError' && detail.code === 'failed' && detail.cause && typeof detail.cause === 'object'
    ? detail.cause as Record<string, unknown> : detail;
  const ioCode = underlying.code;
  if (typeof ioCode === 'string' && typeof underlying.syscall === 'string' && (TRANSIENT_IO.has(ioCode) || STORAGE_IO.has(ioCode))) {
    const transient = TRANSIENT_IO.has(ioCode);
    const storage = new DocumentError(transient ? 'DOCUMENT_BUSY' : 'DOCUMENT_STORAGE_UNAVAILABLE', transient
      ? 'The Office conversion files are busy. Retry the operation shortly.'
      : 'The Office conversion could not read or write its private files; check free space and access to the workspace.',
    { stage, backend, reason: transient ? 'busy' : 'storage-unavailable', retryable: true, diagnostic: `io-${ioCode.toLowerCase()}` });
    Object.defineProperty(storage, 'cause', { value: error, configurable: true, writable: true });
    return storage;
  }
  const reason = typeof detail.code === 'string' && Object.hasOwn(codes, detail.code) ? detail.code : 'failed';
  let known = reason === 'invalid-document' && typeof detail.message === 'string'
    ? knownDiagnostics.get(detail.message)
    : undefined;
  if (!known && reason === 'invalid-document' && typeof detail.message === 'string') {
    const match = /^Input does not contain a (docx|xlsx|pptx) document\.$/.exec(detail.message);
    if (match) known = {
      detail: 'ooxml-main-part-missing',
      message: `The archive does not contain the required ${match[1]!.toUpperCase()} document parts.`,
    };
  }
  if (reason === 'unavailable' && detail.message === 'No usable fonts were found. Install fonts or configure fontDirectories before converting documents.') {
    known = { detail: 'office-fonts-unavailable',
      message: 'The Office engine found no usable fonts. Install fonts in the Host environment or configure fontDirectories on its Office Kit service.' };
  }
  const storeAccessFailure = reason === 'failed' && typeof underlying.message === 'string'
    && /^LibreOffice native conversion failed: exception: SfxBaseModel::impl_store <[^<>\r\n]{1,2048}> failed: 0x507\(Error Area:Io Class:Access Code:7\)$/.test(underlying.message);
  const exitCode = Object.hasOwn(underlying, 'exitCode') && typeof underlying.exitCode === 'number' && Number.isSafeInteger(underlying.exitCode)
    && underlying.exitCode >= -2147483648 && underlying.exitCode <= 4294967295 ? underlying.exitCode : undefined;
  const message = storeAccessFailure ? 'The Office backend could not store its conversion output (I/O access failure; backend subcode 0x507).'
    : known?.message ?? messageFor[reason]!;
  const result = new DocumentError(codes[reason]!, message, {
    stage, backend, reason, retryable: ['busy', 'timeout', 'source-changed'].includes(reason),
    ...(known ? { diagnostic: known.detail } : {}),
    ...(storeAccessFailure ? { diagnostic: 'office-store-io-access-failed', backendSubcode: '0x507' } : {}),
    ...(exitCode !== undefined ? { backendExitCode: exitCode } : {}),
  });
  Object.defineProperty(result, 'cause', { value: error, configurable: true, writable: true });
  return result;
}
