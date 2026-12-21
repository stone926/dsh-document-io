import type { AdapterCaps } from '../config.js';
import { HostDocumentError } from './errors.js';
import { isRecord } from './values.js';
import { QuerySourceError, QuerySyntaxError } from '../query/syntax-types.js';

export interface ReadQueryArgs {
  query?: string;
  resume?: string;
  limit?: number;
}

export function parseReadQueryArgs(input: unknown, caps: AdapterCaps): ReadQueryArgs {
  if (!isRecord(input) || Array.isArray(input)) {
    throw new HostDocumentError('INVALID_ARGS', 'arguments must be an object');
  }
  const undeclared = Object.keys(input).find(key => !['query', 'resume', 'limit'].includes(key));
  if (undeclared !== undefined) {
    if (undeclared === 'file_path' || undeclared === 'pages' || undeclared === 'range'
      || undeclared === 'view' || undeclared === 'find' || undeclared === 'content' || undeclared === 'lines'
      || undeclared === 'recalculate' || undeclared === 'context') {
      throw new HostDocumentError('INVALID_ARGS', `"${undeclared}" is not a declared argument; put paths and stages in query, e.g. {"query":"report.pdf | pages 1-3"}`);
    }
    throw new HostDocumentError('INVALID_ARGS', `"${undeclared}" is not a declared argument; read accepts query, resume and limit`);
  }
  const { query, resume, limit } = input;
  if (query !== undefined && (typeof query !== 'string' || query.trim().length === 0)) {
    throw new HostDocumentError('INVALID_ARGS', 'query must be a non-empty string');
  }
  if (resume !== undefined && (typeof resume !== 'string' || resume.trim().length === 0)) {
    throw new HostDocumentError('INVALID_ARGS', 'resume must be the complete non-empty value from a previous Next');
  }
  if (query !== undefined && resume !== undefined) {
    throw new HostDocumentError('INVALID_ARGS', 'Provide either query or resume, not both');
  }
  if (query === undefined && resume === undefined) {
    throw new HostDocumentError('INVALID_ARGS', 'query is required on the first call; later calls pass the complete resume value');
  }
  if (limit !== undefined) {
    if (typeof limit !== 'number' || !Number.isSafeInteger(limit) || limit < 1 || limit > caps.readLimit) {
      throw new HostDocumentError('INVALID_ARGS', `limit must be an integer from 1 to ${caps.readLimit}`);
    }
  }
  return { ...(query !== undefined ? { query: query as string } : {}), ...(resume !== undefined ? { resume: resume as string } : {}), ...(limit !== undefined ? { limit: limit as number } : {}) };
}

function snippet(source: string, start: number, end: number): string {
  const from = Math.max(0, Math.min(start, source.length));
  const to = Math.max(from, Math.min(end, source.length));
  const near = source.slice(from, to).replace(/\s+/g, ' ').trim();
  return near.length > 60 ? near.slice(0, 57) + '...' : near;
}

/** Convert a query compile/source error to one model-visible line with its character range. */
export function toQueryHostError(error: unknown, source: string, tool: 'read' | 'read_image' | 'export'): unknown {
  if (error instanceof QuerySyntaxError) {
    const { start, end } = error.range;
    const where = start === end ? `char ${start + 1}` : `chars ${start + 1}-${end}`;
    const near = snippet(source, start, end);
    const detail = near ? ` near "${near}"` : '';
    return new HostDocumentError('INVALID_ARGS', `Invalid query at ${where}${detail}: ${error.message}`, {
      stage: 'inspect', reason: 'query-syntax', cause: error,
    });
  }
  if (error instanceof QuerySourceError) {
    const { start, end } = error.range;
    const where = start === end ? `char ${start + 1}` : `chars ${start + 1}-${end}`;
    const code = error.code === 'QUERY_SOURCE_NOT_FOUND' ? 'DOCUMENT_SOURCE_NOT_FOUND'
      : error.code === 'QUERY_SOURCE_INVALID' ? 'INVALID_ARGS' : 'INVALID_ARGS';
    return new HostDocumentError(code, `${error.message} (${where}, ${tool} query)`, {
      stage: 'inspect', reason: 'query-source', cause: error,
    });
  }
  return error;
}
