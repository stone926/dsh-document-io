import { ARGUMENT_PREFIX, diagnosticText, ERROR_MESSAGE_CAP } from '../diagnostic-text.js';
import { narrowingSelectors } from '../document-formats.js';
import { MEMORY_EXHAUSTED } from '../errors.js';
import { jsonLine } from '../line-escape.js';
import { codePointLength, escapeLine, truncateEscaped } from './escape.js';

export { ERROR_MESSAGE_CAP };

const HINT_CAP = 320;
const EMPTY_SENTENCE = 'Document operation failed';
const RETRY_SHORTLY = ' Retry the same call shortly';
const RETRY_SAME = ' Retry the same call';
const USER_ACTION = ' Resolve the reported condition before retrying';
const SENTENCE_END = /[.!?。！？…]$/u;

export type RecoveryArguments = Readonly<Record<string, string | number>>;

export interface FailedCall {
  args: unknown;
  sourcePath?: string;
  format?: string;
  tool?: 'read' | 'read_image' | 'export';
  allowImageGuidance?: boolean;
}

export interface ErrorMessageFacts {
  code: string;
  sentence: string;
  category: string;
  reason?: string;
  retryClass: string;
  committedUnits: number | null;
  requiresUserAction: boolean;
  recovery: RecoveryArguments | null;
  recoveryTool?: 'read' | 'read_image';
  failedCall?: FailedCall;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === 'object';
}

function explicitView(view: unknown): unknown {
  return view === 'text' ? undefined : view;
}

function failedPaths(args: Record<string, unknown>, sourcePath: string | undefined): unknown[] {
  const path = args.file_path;
  const isResource = typeof path === 'string' && path.startsWith('docio://');
  return sourcePath === undefined || isResource ? [path] : [path, sourcePath];
}

function repeatsFailedCall(recovery: RecoveryArguments, recoveryTool: 'read' | 'read_image', failed: FailedCall | undefined): boolean {
  if (!failed || !isRecord(failed.args)) {
    return false;
  }
  if (failed.tool && failed.tool !== recoveryTool) {
    return false;
  }
  const args = failed.args;
  const paths = failedPaths(args, failed.sourcePath);
  return Object.entries(recovery).every(([key, value]) => {
    if (key === 'file_path') {
      return paths.includes(value);
    }
    if (key === 'view') {
      return explicitView(value) === explicitView(args.view);
    }
    return args[key] === value;
  });
}

function recoveryHint(facts: ErrorMessageFacts): string {
  const tool = facts.recoveryTool ?? 'read';
  if (!facts.recovery || facts.category === 'input'
    || (tool === 'read_image' && facts.failedCall?.allowImageGuidance === false)
    || repeatsFailedCall(facts.recovery, tool, facts.failedCall)) {
    return '';
  }
  const hint = ` Try ${tool} ${jsonLine(facts.recovery)}`;
  return codePointLength(hint) <= HINT_CAP ? hint : '';
}

function smallerSelection(failed: FailedCall | undefined): string[] {
  if (!failed?.format || !isRecord(failed.args)) {
    return [];
  }
  const args = failed.args;
  const path = args.file_path;
  if (failed.tool === 'read_image' || typeof path === 'string' && path.startsWith('docio:')) {
    return [];
  }
  return narrowingSelectors(failed.format).filter(name => args[name] === undefined);
}

function retryHint(facts: ErrorMessageFacts): string {
  if (facts.retryClass === 'after-capacity' || facts.category === 'busy') {
    return RETRY_SHORTLY;
  }
  if (facts.code === 'DOCUMENT_TIMEOUT' || facts.reason === MEMORY_EXHAUSTED) {
    const selectors = smallerSelection(facts.failedCall);
    return selectors.length ? ` Retry, or select a smaller part with ${selectors.join(' or ')}` : RETRY_SAME;
  }
  const committed = facts.committedUnits ?? 0;
  if (facts.retryClass === 'resume-with-cache' && committed > 0) {
    return ` Retry the same call; ${committed} completed units are cached`;
  }
  return '';
}

function userActionHint(facts: ErrorMessageFacts): string {
  return facts.requiresUserAction ? USER_ACTION : '';
}

export function errorHint(facts: ErrorMessageFacts): string {
  return recoveryHint(facts) || retryHint(facts) || userActionHint(facts);
}

function errorSentence(facts: ErrorMessageFacts): string {
  const sentence = facts.sentence.trim() || EMPTY_SENTENCE;
  if (facts.code !== 'INVALID_ARGS' || sentence.startsWith(ARGUMENT_PREFIX)) {
    return sentence;
  }
  return `${ARGUMENT_PREFIX}${sentence}`;
}

export function joinSentences(first: string, second: string): string {
  const head = first.trim();
  if (!head) {
    return second;
  }
  return `${SENTENCE_END.test(head) ? head : `${head}.`} ${second}`;
}

export function composeErrorMessage(facts: ErrorMessageFacts): string {
  const hint = errorHint(facts);
  const sentence = escapeLine(errorSentence(facts));
  if (!hint) {
    return truncateEscaped(diagnosticText(sentence), ERROR_MESSAGE_CAP);
  }
  const budget = ERROR_MESSAGE_CAP - codePointLength(hint);
  const terminated = SENTENCE_END.test(sentence) ? sentence : `${sentence}.`;
  const body = codePointLength(terminated) <= budget ? terminated : truncateEscaped(sentence, budget);
  return `${body}${hint}`;
}
