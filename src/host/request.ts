import type { ParsedResourceUri } from '../resource-uri.js';
import type { TextQuery, ViewPlan } from '../view/plan.js';
import { MAX_TOOL_RENDER_DPI, MIN_RENDER_DPI, validToolDpi } from '../config.js';
import { HostDocumentError } from './errors.js';

/** Arguments of host text-mutation tools; document tools use the query contract instead. */
export interface ToolArgs {
  file_path?: string;
  path?: string;
  command?: string;
  [key: string]: unknown;
}

export function validateDpi(value: unknown): number {
  if (!validToolDpi(value)) {
    throw new HostDocumentError('INVALID_ARGS', `dpi must be an integer from ${MIN_RENDER_DPI} to ${MAX_TOOL_RENDER_DPI}`);
  }
  return value;
}

export function validatePath(path: unknown): asserts path is string {
  if (typeof path !== 'string' || path.trim().length === 0) {
    throw new HostDocumentError('INVALID_ARGS', 'file_path must be a non-empty string');
  }
}

/** One source bound by the query executor and handed to the single-source text pipeline. */
export type ReadRequest =
  | { kind: 'ordinary-text'; args: TextQuery; plan: ViewPlan }
  | {
    kind: 'document-text';
    args: TextQuery;
    format?: string;
    isResource: boolean;
    parsedResource?: ParsedResourceUri;
    plan: ViewPlan;
  };

/** @deprecated Legacy entry kept only so imports fail with an actionable message. */
export function parseReadRequest(_input: unknown): never {
  throw new HostDocumentError('INVALID_ARGS', 'Read requests now use a unified query; compile the query string with compileQuery before binding sources');
}

/** @deprecated Legacy entry kept only so imports fail with an actionable message. */
export function parseImageRequest(_input: unknown): never {
  throw new HostDocumentError('INVALID_ARGS', 'Image requests now use a unified query; use the read_image query arguments');
}
