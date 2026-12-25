import { posix } from 'node:path';
import { DocumentError } from '../errors.js';

export type EpubPathFailureReason = 'empty' | 'external' | 'invalid-encoding' | 'invalid' | 'escape';

export type EpubPathResult =
  | { ok: true; path: string }
  | { ok: false; reason: EpubPathFailureReason };

export interface EpubPathOptions {
  /** Trim ASCII whitespace around the reference before validation. */
  trim?: boolean;
  /** Resolve an empty path (e.g. `#fragment` or `?query`) to the base document path instead of rejecting it. */
  allowEmptyPath?: boolean;
  /** Reject control characters (U+0000–U+001F, U+007F) in the raw or decoded reference. */
  rejectControls?: boolean;
}

const ASCII_TRIM = /^[\t\n\f\r ]+|[\t\n\f\r ]+$/g;
const EXTERNAL_OR_ABSOLUTE = /^[a-z][a-z\d+.-]*:|^[\/\\]/i;
const CONTROL_CHARS = /[\u0000-\u001f\u007f]/u;

/**
 * Resolve a relative EPUB archive URI against `base` (either an archive member path
 * or a synthetic root like `_container`). Decodes percent-escapes once and blocks
 * schemes, rooted paths, backslashes, NUL bytes, and parent-directory escapes.
 */
export function resolveEpubArchivePath(base: string, reference: string, options: EpubPathOptions = {}): EpubPathResult {
  const source = options.trim ? reference.replace(ASCII_TRIM, '') : reference;
  if (!source) return { ok: false, reason: 'empty' };
  if (EXTERNAL_OR_ABSOLUTE.test(source) || source.includes('\\')) return { ok: false, reason: 'external' };
  if (options.rejectControls && CONTROL_CHARS.test(source)) return { ok: false, reason: 'invalid' };
  const basePath = base.split('#', 1)[0]!;
  const rawPath = source.split('#', 1)[0]!.split('?', 1)[0]!;
  if (!rawPath) {
    return options.allowEmptyPath ? { ok: true, path: basePath } : { ok: false, reason: 'invalid' };
  }
  let decoded: string;
  try {
    decoded = decodeURIComponent(rawPath);
  } catch {
    return { ok: false, reason: 'invalid-encoding' };
  }
  if (!decoded) {
    return options.allowEmptyPath ? { ok: true, path: basePath } : { ok: false, reason: 'invalid' };
  }
  if (decoded.includes('\0') || decoded.includes('\\') || decoded.startsWith('/') || EXTERNAL_OR_ABSOLUTE.test(decoded)
    || (options.rejectControls && CONTROL_CHARS.test(decoded))) {
    return { ok: false, reason: 'invalid' };
  }
  const normalized = posix.normalize(posix.join(posix.dirname(basePath), decoded));
  if (normalized === '..' || normalized.startsWith('../')) return { ok: false, reason: 'escape' };
  return { ok: true, path: normalized };
}

/**
 * Convenience wrapper that returns the resolved EPUB archive path or `undefined`.
 */
export function tryResolveEpubArchivePath(base: string, reference: string, options: EpubPathOptions = {}): string | undefined {
  const resolved = resolveEpubArchivePath(base, reference, options);
  return resolved.ok ? resolved.path : undefined;
}

/**
 * Strict wrapper that throws `DOCUMENT_CORRUPT` with descriptive messages on failure.
 */
export function requireEpubArchivePath(base: string, reference: string, options: EpubPathOptions = {}, backend = 'node-ebook'): string {
  const resolved = resolveEpubArchivePath(base, reference, options);
  if (resolved.ok) return resolved.path;
  const messages: Record<EpubPathFailureReason, string> = {
    empty: 'Invalid EPUB content reference.',
    external: 'External or absolute EPUB content reference.',
    'invalid-encoding': 'Invalid EPUB resource URI encoding.',
    invalid: 'Invalid EPUB content reference.',
    escape: 'EPUB resource reference escapes the archive.',
  };
  throw new DocumentError('DOCUMENT_CORRUPT', messages[resolved.reason], { backend });
}
