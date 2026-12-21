import { diagnosticText } from '../diagnostic-text.js';
import { FsError } from '@deepseek-ai/dsh-fs';
import { HarnessError } from '@deepseek-ai/dsh-llm';
import type { ErrorMessageFacts, FailedCall } from '../presentation/error.js';
import { composeErrorMessage, ERROR_MESSAGE_CAP, joinSentences } from '../presentation/error.js';
import { escapeLine, truncateEscaped } from '../presentation/escape.js';
import { boundedText, isRecord } from './values.js';

export type { FailedCall } from '../presentation/error.js';

export interface DiagnosticInput {
  setup?: { bundle: string; action: string };
  stage?: string;
  retryable?: boolean;
  backend?: string;
  reason?: string;
  diagnostic?: string;
  retryClass?: string;
  committedUnits?: number;
  failedPage?: number;
  lastStage?: string;
  residualPath?: string;
  requiresUserAction?: boolean;
  recovery?: unknown;
  cause?: unknown;
  diagnosticDTO?: { reason?: string; recovery?: { tool?: 'read' | 'read_image'; call: unknown } };
  failedCall?: FailedCall;
}

interface CaughtError {
  name?: unknown;
  code?: unknown;
  message?: unknown;
  stage?: string;
  retryable?: boolean;
  backend?: string;
  reason?: string;
  residualPath?: string;
  details?: DiagnosticInput;
}

export interface RecoveryCall {
  label: string;
  tool?: 'read' | 'read_image';
  call: Record<string, string | number>;
}

export type ErrorDiagnostic = ReturnType<typeof errorDiagnostic>;

const STAGES = new Set([
  'tool', 'document', 'parse', 'pdf-text', 'health', 'register', 'resource', 'render', 'snapshot', 'cache',
  'protocol', 'ipc', 'serialize', 'setup', 'process', 'authorize', 'inspect', 'normalize', 'convert', 'parse-workbook',
  'export-pdf', 'rasterize', 'recalculate', 'attach', 'export',
]);
const RETRY_CLASSES = new Set(['none', 'after-capacity', 'resume-with-cache', 'changed-request']);
const DIAGNOSTIC_SLUG = /^[a-z][a-z0-9-]{0,80}$/;
const ERROR_NAME = /^[A-Za-z][A-Za-z0-9_]{0,63}$/;
const CANCELLED = 'Document operation cancelled';
const RESIDUAL_PATH_CAP = 2048;
const RESIDUAL_NOTICE = 'An incomplete export remains in the output directory; choose a new directory for retry';

function safeRecovery(value: unknown): RecoveryCall | null {
  if (isRecord(value) && typeof value.query === 'string' && value.query.length > 0 && value.query.length <= 2048) {
    const call: Record<string, string | number> = { query: value.query };
    if (typeof value.dpi === 'number' && Number.isSafeInteger(value.dpi) && value.dpi > 0) call.dpi = value.dpi;
    return { label: 'Repeat the corrected document query', ...(value.tool === 'read_image' ? { tool: 'read_image' as const } : {}), call };
  }
  if (!isRecord(value) || typeof value.file_path !== 'string' || !value.file_path.length) {
    return null;
  }
  const call: Record<string, string | number> = { file_path: value.file_path };
  const image = value.tool === 'read_image' || value.view === 'image';
  if (!image && typeof value.limit === 'number' && Number.isSafeInteger(value.limit) && value.limit > 0) call.limit = value.limit;
  if (image && typeof value.dpi === 'number' && Number.isSafeInteger(value.dpi) && value.dpi > 0) call.dpi = value.dpi;
  if (typeof value.pages === 'string' && value.pages.trim().length > 0 && value.pages.length <= 256) {
    call.pages = value.pages.trim();
  } else if (typeof value.page === 'number' && Number.isSafeInteger(value.page) && value.page > 0) {
    call.pages = String(value.page);
  }
  if (!image && (value.view === 'text' || value.view === 'outline')) {
    call.view = value.view;
  }
  for (const key of ['lines', 'range']) {
    if (key === 'lines' ? image : call.pages) continue;
    const candidate = value[key];
    if (typeof candidate === 'string' && candidate.length <= 256) {
      call[key] = candidate;
    }
  }
  const label = image
    ? 'Read the selected page image'
    : 'Continue with the returned document resource';
  return { label, ...(image ? { tool: 'read_image' as const } : {}), call };
}

function errorCategory(code: string, stage?: string): string {
  if (code === 'FS_ABORTED') {
    return 'cancelled';
  }
  if (/SANDBOX_DENIED|ACCESS_DENIED|AUTHORIZATION|FORBIDDEN/.test(code)) {
    return 'permission';
  }
  if (code === 'INVALID_ARGS' || /INVALID_(?:URI|ARGUMENT)|PAGE_OUT_OF_RANGE|OFFSET_/.test(code)) {
    return 'input';
  }
  if (/POLICY|UNSAFE|UNTRUSTED/.test(code)) {
    return 'policy';
  }
  if (/BUSY|QUEUE_FULL/.test(code)) {
    return 'busy';
  }
  if (/RESOURCE|SOURCE_CHANGED|EXPIRED/.test(code)) {
    return 'resource';
  }
  if (/SETUP_REQUIRED|BACKEND_UNAVAILABLE|DEPENDENCY|MODEL_UNAVAILABLE|MODEL_DOES_NOT_SUPPORT_IMAGES/.test(code)) {
    return 'capability';
  }
  if (/EXPORT|WRITE|OUTPUT/.test(code) || stage === 'export') {
    return 'write';
  }
  return 'conversion';
}

function retryClassOf(details: DiagnosticInput): string {
  const declared = details.retryClass;
  if (declared !== undefined && RETRY_CLASSES.has(declared)) {
    return declared;
  }
  return details.retryable ? 'changed-request' : 'none';
}

function progressOf(details: DiagnosticInput) {
  const committed = Number.isSafeInteger(details.committedUnits) && details.committedUnits! >= 0
    ? details.committedUnits
    : undefined;
  if (committed === undefined) {
    return null;
  }
  const failedPage = Number.isSafeInteger(details.failedPage) && details.failedPage! > 0 ? details.failedPage! : null;
  return {
    committedUnits: committed,
    lastStage: boundedText(details.lastStage ?? details.stage ?? 'unknown', 64),
    failedPage,
  };
}

function diagnosticSlug(value: unknown): string | undefined {
  return typeof value === 'string' && DIAGNOSTIC_SLUG.test(value) ? value : undefined;
}

function boundedResidualPath(value: unknown): string | null {
  return typeof value === 'string' && value.length <= RESIDUAL_PATH_CAP ? value : null;
}

export function errorDiagnostic(code: string, message: string, details: DiagnosticInput = {}) {
  const residualPath = boundedResidualPath(details.residualPath);
  const diagnostic = diagnosticSlug(details.diagnostic);
  return {
    code,
    category: errorCategory(code, details.stage),
    stage: boundedText(details.stage ?? 'tool', 64),
    reason: boundedText(details.reason ?? details.diagnosticDTO?.reason ?? code, 96),
    message: boundedText(message, 512),
    retryClass: retryClassOf(details),
    requiresUserAction: details.requiresUserAction === true,
    progress: progressOf(details),
    recovery: safeRecovery(
      details.recovery
      ?? (details.diagnosticDTO?.recovery
        ? (isRecord(details.diagnosticDTO.recovery.call)
          ? { ...details.diagnosticDTO.recovery.call, ...(details.diagnosticDTO.recovery.tool ? { tool: details.diagnosticDTO.recovery.tool } : {}) }
          : details.diagnosticDTO.recovery.call)
        : undefined),
    ),
    residualPath,
    ...(diagnostic ? { diagnostic } : {}),
  };
}

function normalizeDiagnosticInput(code: string, options: DiagnosticInput) {
  const stage = STAGES.has(options.stage ?? '') ? options.stage! : 'tool';
  const retryable = options.retryable === true;
  const backend = options.backend ?? 'document-io';
  const reason = options.reason ?? code;
  const diagnostic = diagnosticSlug(options.diagnostic);
  return { stage, retryable, backend, reason, diagnostic };
}

function messageFacts(dto: ErrorDiagnostic, sentence: string, failedCall: FailedCall | undefined): ErrorMessageFacts {
  return {
    code: dto.code,
    sentence,
    category: dto.category,
    reason: dto.reason,
    retryClass: dto.retryClass,
    committedUnits: dto.progress?.committedUnits ?? null,
    requiresUserAction: dto.requiresUserAction,
    recovery: dto.recovery?.call ?? null,
    recoveryTool: dto.recovery?.tool,
    failedCall,
  };
}

export class HostDocumentError extends HarnessError {
  stage: string;
  retryable: boolean;
  backend: string;
  reason: string;
  diagnostic?: string;
  diagnosticDTO: ErrorDiagnostic;
  details: ErrorDiagnostic;
  #sentence: string;
  #failedCall: FailedCall | undefined;

  constructor(code: string, sentence: string, options: DiagnosticInput = {}) {
    const normalized = normalizeDiagnosticInput(code, options);
    const dto = errorDiagnostic(code, sentence, { ...options, ...normalized });
    const message = composeErrorMessage(messageFacts(dto, sentence, options.failedCall));
    super(message, code, options.cause === undefined ? undefined : { cause: options.cause });
    this.stage = normalized.stage;
    this.retryable = normalized.retryable;
    this.backend = normalized.backend;
    this.reason = normalized.reason;
    this.diagnostic = normalized.diagnostic;
    this.diagnosticDTO = dto;
    this.details = dto;
    this.#sentence = sentence;
    this.#failedCall = options.failedCall;
  }

  noteResidualExport(residualPath: string): void {
    this.#sentence = joinSentences(this.#sentence, RESIDUAL_NOTICE);
    this.diagnosticDTO.residualPath = boundedResidualPath(residualPath);
    this.message = composeErrorMessage(messageFacts(this.diagnosticDTO, this.#sentence, this.#failedCall));
  }
}

export function noteResidualExport(error: unknown, residualPath: string): void {
  if (error instanceof HostDocumentError) {
    error.noteResidualExport(residualPath);
    return;
  }
  if (error instanceof Error) {
    const residual: Error & { residualPath?: string } = error;
    residual.message = joinSentences(residual.message, RESIDUAL_NOTICE);
    residual.residualPath = residualPath;
  }
}

function isDocumentCode(code: unknown): code is string {
  return typeof code === 'string'
    && (code.startsWith('DOCUMENT_') || code === 'INVALID_ARGS' || code === 'MODEL_DOES_NOT_SUPPORT_IMAGES');
}

function isFsCode(code: unknown): boolean {
  return typeof code === 'string' && code.startsWith('FS_');
}

function boundedLine(message: unknown, fallback: string): string {
  const text = typeof message === 'string' && message.trim() ? message : fallback;
  return truncateEscaped(escapeLine(diagnosticText(text)), ERROR_MESSAGE_CAP);
}

function documentError(error: CaughtError, code: string, failedCall: FailedCall | undefined): HostDocumentError {
  const details: DiagnosticInput | undefined = isRecord(error.details) ? error.details as DiagnosticInput : undefined;
  return new HostDocumentError(code, typeof error.message === 'string' ? error.message : '', {
    ...details,
    cause: error,
    stage: error.stage ?? details?.stage,
    retryable: error.retryable ?? details?.retryable,
    backend: error.backend ?? details?.backend,
    reason: error.reason ?? details?.reason,
    diagnostic: details?.diagnostic,
    residualPath: error.residualPath ?? details?.residualPath,
    failedCall,
  });
}

function errorName(caught: unknown): string {
  const name = isRecord(caught) ? caught.name : undefined;
  return typeof name === 'string' && ERROR_NAME.test(name) ? name : 'Error';
}

function unexpectedError(caught: unknown, failedCall: FailedCall | undefined): HostDocumentError {
  const residualPath = isRecord(caught) && typeof caught.residualPath === 'string' ? caught.residualPath : undefined;
  const sentence = `Document reading failed unexpectedly (${errorName(caught)}).`;
  return new HostDocumentError(
    'DOCUMENT_INTERNAL',
    residualPath === undefined ? sentence : joinSentences(sentence, RESIDUAL_NOTICE),
    { cause: caught, reason: 'unexpected-error', residualPath, failedCall },
  );
}

export function toHostError(caught: unknown, failedCall?: FailedCall): Error {
  if (caught instanceof HostDocumentError) {
    return caught;
  }
  const error: CaughtError | undefined = isRecord(caught) ? caught : undefined;
  if (error?.name === 'AbortError') {
    return new FsError(CANCELLED, 'FS_ABORTED', { cause: caught });
  }
  if (error?.code === 'FS_ABORTED' && !(caught instanceof FsError)) {
    return new FsError(boundedLine(error.message, CANCELLED), 'FS_ABORTED', { cause: caught });
  }
  if (error?.code === 'DOCUMENT_OFFSET_OUT_OF_RANGE') {
    return new FsError(boundedLine(error.message, 'line is out of range'), 'FS_NOT_FOUND', { cause: caught });
  }
  if (error && isDocumentCode(error.code)) {
    return documentError(error, error.code, failedCall);
  }
  if (caught instanceof HarnessError || (caught instanceof Error && isFsCode(error?.code))) {
    return caught;
  }
  return unexpectedError(caught, failedCall);
}
