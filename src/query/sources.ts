/**
 * Source-expression expansion for the unified query language.
 *
 * Turns the path words of a query into ordered source bindings: literal file
 * paths, `file://` URIs, exact `docio://` resource URIs, and unquoted glob
 * syntax (`*`, `?`, `**` and `{a,b}` enumeration). Directory walking goes
 * through the host filesystem seam only (`resolve` / `stat` / `lstat` /
 * `listDir`); this module never touches the filesystem directly.
 */
import * as path from 'node:path';
import { fileURLToPath } from 'node:url';
import type { FsDirEntry, FsInfo, FsPathInfo, FsTarget } from '@deepseek-ai/dsh-fs';
import { parseResourceUri } from '../resource-uri.js';
import { QuerySourceError, type QueryWord } from './syntax-types.js';

export { QuerySourceError };

/** The subset of the host filesystem capability used by source expansion. */
export interface QueryFs {
  /** Resolve a user-supplied path against `cwd` into a host target. */
  resolve(path: string, opts?: { cwd?: string; signal?: AbortSignal }): Promise<FsTarget>;
  /** Following-link metadata; `undefined` when the target is absent. */
  stat(target: FsTarget, signal?: AbortSignal): Promise<FsInfo | undefined>;
  /** Path-shaped metadata that reports a symbolic link as `symlink`. */
  lstat(path: string, opts?: { cwd?: string }, signal?: AbortSignal): Promise<FsPathInfo | undefined>;
  /** Direct children of a directory, with cheap metadata and child targets. */
  listDir(target: FsTarget, signal?: AbortSignal): Promise<FsDirEntry[]>;
  /** Absolute path in the backend's execution world. */
  processPath(target: FsTarget): string;
}

/** Limits and workspace context for one expansion call. */
export interface ExpandOptions {
  /** Working directory used to resolve relative source paths. */
  cwd: string;
  signal?: AbortSignal;
  /** Maximum number of distinct sources across the whole call. Default 1000. */
  maxSources?: number;
  /** Maximum number of directory entries listed across the whole call. Default 20000. */
  maxTraversal?: number;
  /** Embedded-document depth allowed in `docio://` resource URIs. */
  maxEmbeddedDepth?: number;
}

/** One fully expanded source binding. */
export interface ExpandedSource {
  /** The path word that produced this source. */
  word: QueryWord;
  /** Path to hand to the host: provider display path, or canonical docio URI. */
  path: string;
  /** Canonical address: provider display path, or canonical docio URI. */
  canonical: string;
  /** Dedupe identity: host `targetKey`, or canonical docio URI. */
  key: string;
  /** True when `path` is a `docio://` resource URI. */
  isDocio: boolean;
  /** Whether the source came from an exact path or from a pattern expansion. */
  matchedBy: 'literal' | 'pattern';
  /** Host target for ordinary files; absent for docio resources. */
  target?: FsTarget;
  /** Host version token observed while expanding an ordinary file. */
  version?: string;
}

/** Ordered expansion result of one path word. */
export interface ExpressionResult {
  word: QueryWord;
  kind: 'literal' | 'pattern' | 'docio';
  /** Sources in path-word order, brace enumeration order, then sorted matches. */
  sources: ExpandedSource[];
  /** True when a pattern expression matched no files. */
  empty: boolean;
}

export const DEFAULT_MAX_SOURCES = 1000;
export const DEFAULT_MAX_TRAVERSAL = 20000;
/** Safety cap on brace enumeration before any host lookup happens. */
export const MAX_BRACE_ALTERNATIVES = 4096;

const WINDOWS = process.platform === 'win32';
const DOCIO_SCHEME = /^docio:/iu;
const FILE_SCHEME = /^file:/iu;
const GLOB_CHARS: ReadonlySet<string> = new Set(['*', '?', '{', '}']);

/** One decoded character with whether it came from an unquoted fragment. */
interface MaskedChar {
  readonly ch: string;
  readonly active: boolean;
}

interface Segment {
  readonly chars: readonly MaskedChar[];
  readonly text: string;
  /** Code point offset of the segment inside the expanded alternative. */
  readonly start: number;
  /** Exclusive code point offset of the segment inside the alternative. */
  readonly end: number;
  readonly kind: 'literal' | 'pattern' | 'globstar';
}

interface Budget {
  sources: number;
  traversal: number;
}

interface Match {
  readonly target: FsTarget;
  readonly path: string;
  readonly key: string;
  readonly version?: string;
}

interface ExpandState {
  readonly fs: QueryFs;
  readonly word: QueryWord;
  readonly cwd: string;
  readonly signal?: AbortSignal;
  readonly maxSources: number;
  readonly maxTraversal: number;
  readonly maxEmbeddedDepth?: number;
  readonly budget: Budget;
}

interface WalkContext {
  readonly fs: QueryFs;
  readonly word: QueryWord;
  readonly cwd: string;
  readonly signal?: AbortSignal;
  readonly segments: readonly Segment[];
  readonly budget: Budget;
  readonly maxTraversal: number;
  readonly matches: Match[];
  /** Per-directory case behavior of the host filesystem. */
  readonly caseInsensitive: Map<string, boolean>;
}

function textOf(chars: readonly MaskedChar[]): string {
  let text = '';
  for (const char of chars) text += char.ch;
  return text;
}

function stripTrailingPunctuation(message: string): string {
  return message.replace(/[.\s]+$/u, '');
}

function detailOf(error: unknown, fallback: string): string {
  return error instanceof Error && error.message ? stripTrailingPunctuation(error.message) : fallback;
}

function isAborted(error: unknown, signal: AbortSignal | undefined): boolean {
  if (signal?.aborted) return true;
  if (error instanceof Error && (error.name === 'AbortError' || error.name === 'TimeoutError')) return true;
  return (error as { code?: unknown } | null | undefined)?.code === 'FS_ABORTED';
}

function errorCode(error: unknown): unknown {
  return (error as { code?: unknown } | null | undefined)?.code;
}

function isMissingFsError(error: unknown): boolean {
  const code = errorCode(error);
  return code === 'FS_NOT_FOUND' || code === 'ENOENT';
}

function optionLimit(value: number | undefined, fallback: number, name: string): number {
  if (value === undefined) return fallback;
  if (!Number.isSafeInteger(value) || value < 0) {
    throw new RangeError(`${name} must be a non-negative safe integer`);
  }
  return value;
}

/** Flatten a word into code points, remembering which ones came from unquoted fragments. */
function flattenWord(word: QueryWord): MaskedChar[] {
  const chars: MaskedChar[] = [];
  if (word.fragments.length === 0) {
    // Tolerate hand-built words that only carry the decoded text.
    for (const ch of word.text) chars.push({ ch, active: true });
    return chars;
  }
  for (const fragment of word.fragments) {
    for (const ch of fragment.text) chars.push({ ch, active: !fragment.quoted });
  }
  return chars;
}

const URI_SYNTAX_CHARS = ['*', '?', '{', '}', ','] as const;

/**
 * Convert a `file://` word to a local path while keeping which glob characters
 * were unquoted. Active syntax characters are parked behind private-use
 * sentinels so URL parsing cannot consume `?` as a query delimiter, then
 * restored after `fileURLToPath` decodes the path.
 */
function fileUriToPathChars(chars: readonly MaskedChar[], word: QueryWord): MaskedChar[] {
  const used = new Set(chars.map(char => char.ch));
  let nextSentinel = 0xE000;
  const toSentinel = new Map<string, string>();
  const fromSentinel = new Map<string, string>();
  for (const syntax of URI_SYNTAX_CHARS) {
    while (used.has(String.fromCodePoint(nextSentinel))) nextSentinel += 1;
    if (nextSentinel > 0xF8FF) {
      throw new QuerySourceError('Invalid file URI: cannot reserve glob syntax placeholders', word.range, 'QUERY_SOURCE_INVALID_URI');
    }
    const sentinel = String.fromCodePoint(nextSentinel);
    used.add(sentinel);
    toSentinel.set(syntax, sentinel);
    fromSentinel.set(sentinel, syntax);
    nextSentinel += 1;
  }
  let uri = '';
  for (const char of chars) uri += char.active && toSentinel.has(char.ch) ? toSentinel.get(char.ch)! : char.ch;
  let local: string;
  try {
    local = fileURLToPath(uri);
  } catch (error) {
    throw new QuerySourceError(
      `Invalid file URI: ${detailOf(error, 'the URI cannot be converted to a local path')}`,
      word.range,
      'QUERY_SOURCE_INVALID_URI',
    );
  }
  const restored: MaskedChar[] = [];
  for (const ch of local) {
    const original = fromSentinel.get(ch);
    restored.push(original === undefined ? { ch, active: false } : { ch: original, active: true });
  }
  return restored;
}

/**
 * Expand non-nested, non-empty brace enumerations in left-to-right order.
 * Quoted braces and commas stay literal. The result is the Cartesian product
 * of all brace groups (`{a,b}{1,2}` -> a1, a2, b1, b2).
 */
function expandBraces(chars: readonly MaskedChar[], word: QueryWord): MaskedChar[][] {
  const alternatives: MaskedChar[][] = [];
  const visit = (index: number, prefix: readonly MaskedChar[]): void => {
    let cursor = index;
    while (cursor < chars.length) {
      const char = chars[cursor]!;
      if (char.active && (char.ch === '{' || char.ch === '}')) break;
      cursor += 1;
    }
    if (cursor === chars.length) {
      alternatives.push([...prefix, ...chars.slice(index)]);
      if (alternatives.length > MAX_BRACE_ALTERNATIVES) {
        throw new QuerySourceError(
          `Source expression expands to more than ${MAX_BRACE_ALTERNATIVES} brace alternatives; narrow the expression`,
          word.range,
          'QUERY_TOO_MANY_SOURCES',
        );
      }
      return;
    }
    if (chars[cursor]!.ch === '}') {
      throw new QuerySourceError('Unmatched "}" in a source path', word.range, 'QUERY_SOURCE_INVALID_PATTERN');
    }
    const before = [...prefix, ...chars.slice(index, cursor)];
    const groups: MaskedChar[][] = [[]];
    let next = cursor + 1;
    let closed = false;
    while (next < chars.length) {
      const char = chars[next]!;
      if (char.active && char.ch === '{') {
        throw new QuerySourceError('Nested braces are not supported in a source path', word.range, 'QUERY_SOURCE_INVALID_PATTERN');
      }
      if (char.active && char.ch === '}') {
        closed = true;
        next += 1;
        break;
      }
      if (char.active && char.ch === ',') {
        groups.push([]);
        next += 1;
        continue;
      }
      groups[groups.length - 1]!.push(char);
      next += 1;
    }
    if (!closed) throw new QuerySourceError('Unclosed "{" in a source path', word.range, 'QUERY_SOURCE_INVALID_PATTERN');
    if (groups.some(group => group.length === 0)) {
      throw new QuerySourceError('Brace alternatives in a source path must be non-empty', word.range, 'QUERY_SOURCE_INVALID_PATTERN');
    }
    for (const group of groups) visit(next, [...before, ...group]);
  };
  visit(0, []);
  return alternatives;
}

function isPathSeparator(ch: string): boolean {
  return ch === '/' || (WINDOWS && ch === '\\');
}

function classifySegment(chars: readonly MaskedChar[], start: number, end: number, word: QueryWord): Segment {
  const text = textOf(chars);
  if (chars.length === 2 && chars.every(char => char.active && char.ch === '*')) {
    return { chars, text, start, end, kind: 'globstar' };
  }
  let stars = 0;
  let wildcard = false;
  for (const char of chars) {
    if (char.active && char.ch === '*') {
      stars += 1;
      wildcard = true;
      if (stars >= 2) {
        throw new QuerySourceError('Invalid "**" in a source path: "**" must be a whole path segment', word.range, 'QUERY_SOURCE_INVALID_PATTERN');
      }
    } else {
      stars = 0;
      if (char.active && char.ch === '?') wildcard = true;
    }
  }
  return { chars, text, start, end, kind: wildcard ? 'pattern' : 'literal' };
}

/** Split an expanded alternative into path segments relative to its root/prefix. */
function splitSegments(chars: readonly MaskedChar[], word: QueryWord): Segment[] {
  const text = textOf(chars);
  const root = path.isAbsolute(text) ? path.parse(text).root : '';
  const rootLength = root.length > 0 && text.startsWith(root) ? [...root].length : 0;
  const segments: Segment[] = [];
  let cursor = rootLength;
  while (cursor < chars.length) {
    while (cursor < chars.length && isPathSeparator(chars[cursor]!.ch)) cursor += 1;
    if (cursor >= chars.length) break;
    const start = cursor;
    while (cursor < chars.length && !isPathSeparator(chars[cursor]!.ch)) cursor += 1;
    segments.push(classifySegment(chars.slice(start, cursor), start, cursor, word));
  }
  return segments;
}

function escapeRegExp(text: string): string {
  return text.replace(/[\\^$.*+?()[\]{}|]/gu, '\\$&');
}

/** Compile a pattern segment (`*` zero+ chars, `?` one code point) into a regex. */
function segmentRegExp(segment: Segment, ignoreCase = false): RegExp {
  let source = '';
  for (const char of segment.chars) {
    if (char.active && char.ch === '*') source += '.*';
    else if (char.active && char.ch === '?') source += '.';
    else source += escapeRegExp(char.ch);
  }
  return new RegExp(`^${source}$`, ignoreCase ? 'isu' : 'su');
}

/** Toggle simple single-code-point case pairs, leaving uncased characters alone. */
function flipNameCase(name: string): string {
  let flipped = '';
  for (const char of name) {
    const lower = char.toLowerCase();
    const upper = char.toUpperCase();
    if (lower !== upper && [...lower].length === 1 && [...upper].length === 1) {
      flipped += char === lower ? upper : lower;
    } else {
      flipped += char;
    }
  }
  return flipped;
}

function sameName(left: string, right: string, ignoreCase: boolean): boolean {
  return ignoreCase ? left.toLowerCase() === right.toLowerCase() : left === right;
}

/**
 * Ask the host filesystem, without assuming a platform, whether names are
 * matched without regard to case. A real directory entry is looked up under a
 * case-flipped spelling and must resolve to the same host target. Providers
 * that do not canonicalize target keys are treated conservatively.
 */
async function directoryCaseInsensitive(
  ctx: WalkContext, dir: FsTarget, entries: readonly FsDirEntry[],
): Promise<boolean> {
  const key = String(dir.targetKey);
  const cached = ctx.caseInsensitive.get(key);
  if (cached !== undefined) return cached;
  ctx.caseInsensitive.set(key, false);
  for (const entry of entries) {
    const flipped = flipNameCase(entry.name);
    if (flipped === entry.name) continue;
    try {
      const target = await ctx.fs.resolve(flipped, { cwd: dir.displayPath, ...(ctx.signal === undefined ? {} : { signal: ctx.signal }) });
      if (String(target.targetKey) === String(entry.target.targetKey)) {
        ctx.caseInsensitive.set(key, true);
        return true;
      }
    } catch (error) {
      if (ctx.signal?.aborted) ctx.signal.throwIfAborted();
      if (isAborted(error, ctx.signal)) throw error;
      // An unreadable probe cannot establish insensitivity; keep the conservative path.
    }
    break;
  }
  return false;
}

/** Locale-independent code point order (not UTF-16 code unit order). */
function compareCodePoints(left: string, right: string): number {
  let i = 0;
  let j = 0;
  while (i < left.length && j < right.length) {
    const a = left.codePointAt(i)!;
    const b = right.codePointAt(j)!;
    if (a !== b) return a - b;
    i += a > 0xffff ? 2 : 1;
    j += b > 0xffff ? 2 : 1;
  }
  return (left.length - i) - (right.length - j);
}

function normalizedSortPath(value: string): string {
  return WINDOWS ? value.replaceAll('\\', '/') : value;
}

function recordSource(state: ExpandState, seen: Set<string>, sources: ExpandedSource[], source: ExpandedSource): void {
  if (seen.has(source.key)) return;
  if (state.budget.sources >= state.maxSources) {
    throw new QuerySourceError(
      `Query matches more than ${state.maxSources} sources; narrow the expression`,
      state.word.range,
      'QUERY_TOO_MANY_SOURCES',
    );
  }
  seen.add(source.key);
  state.budget.sources += 1;
  sources.push(source);
}

/** Resolve one literal path (or literal brace alternative) into a source. */
async function resolveLiteralSource(
  state: ExpandState,
  literalPath: string,
  matchedBy: 'literal' | 'pattern',
  lenient: boolean,
): Promise<ExpandedSource | undefined> {
  const { fs, word, cwd, signal } = state;
  signal?.throwIfAborted();
  let target: FsTarget;
  let info: FsInfo | undefined;
  try {
    target = await fs.resolve(literalPath, { cwd, signal });
    info = await fs.stat(target, signal);
  } catch (error) {
    if (signal?.aborted) signal.throwIfAborted();
    if (isMissingFsError(error)) {
      if (lenient) return undefined;
      throw new QuerySourceError(`Source not found: ${word.raw}`, word.range, 'QUERY_SOURCE_NOT_FOUND');
    }
    throw error;
  }
  signal?.throwIfAborted();
  if (!info) {
    if (lenient) return undefined;
    throw new QuerySourceError(`Source not found: ${word.raw}`, word.range, 'QUERY_SOURCE_NOT_FOUND');
  }
  if (info.type !== 'file') {
    if (lenient) return undefined;
    throw new QuerySourceError(`Source is not a regular file: ${word.raw}`, word.range, 'QUERY_SOURCE_NOT_FILE');
  }
  return {
    word,
    path: target.displayPath,
    canonical: target.displayPath,
    key: String(target.targetKey),
    isDocio: false,
    matchedBy,
    target,
    ...(info.version === undefined ? {} : { version: String(info.version) }),
  };
}

async function listDirectory(ctx: WalkContext, dir: FsTarget): Promise<FsDirEntry[]> {
  ctx.signal?.throwIfAborted();
  let entries: FsDirEntry[];
  try {
    entries = await ctx.fs.listDir(dir, ctx.signal);
  } catch (error) {
    if (ctx.signal?.aborted) ctx.signal.throwIfAborted();
    if (isAborted(error, ctx.signal)) throw error;
    // A directory that vanished (or stopped being a directory) between listing
    // steps contributes no matches; other failures mean the source list could
    // not be completed.
    if (isMissingFsError(error) || errorCode(error) === 'FS_NOT_DIRECTORY') return [];
    throw new QuerySourceError(
      `Cannot list directory while expanding the source: ${detailOf(error, 'filesystem error')}`,
      ctx.word.range,
      'QUERY_SOURCE_UNREADABLE',
    );
  }
  if (ctx.signal?.aborted) ctx.signal.throwIfAborted();
  ctx.budget.traversal += entries.length;
  if (ctx.budget.traversal > ctx.maxTraversal) {
    throw new QuerySourceError(
      `Query traverses more than ${ctx.maxTraversal} directory entries; narrow the expression`,
      ctx.word.range,
      'QUERY_TRAVERSAL_LIMIT',
    );
  }
  return entries;
}

/**
 * Decide whether a listed directory entry may be descended into. Symlinks and
 * junctions (which `listDir` may already report as directories) and any
 * directory already on the current path are not followed.
 */
async function descendDirectory(ctx: WalkContext, entry: FsDirEntry, ancestors: ReadonlySet<string>): Promise<Set<string> | undefined> {
  const key = String(entry.target.targetKey);
  if (ancestors.has(key)) return undefined;
  ctx.signal?.throwIfAborted();
  let info: FsPathInfo | undefined;
  try {
    info = await ctx.fs.lstat(entry.target.displayPath, { cwd: ctx.cwd }, ctx.signal);
  } catch (error) {
    if (ctx.signal?.aborted) ctx.signal.throwIfAborted();
    if (isAborted(error, ctx.signal)) throw error;
    if (isMissingFsError(error) || errorCode(error) === 'FS_NOT_DIRECTORY') return undefined;
    throw new QuerySourceError(
      `Cannot inspect directory while expanding the source: ${detailOf(error, 'filesystem error')}`,
      ctx.word.range,
      'QUERY_SOURCE_UNREADABLE',
    );
  }
  if (ctx.signal?.aborted) ctx.signal.throwIfAborted();
  // An explicit symlink (or any other non-directory type) is never followed.
  // When a provider has no path-level answer for a listed entry, `listDir`'s
  // directory type is still authoritative; ancestor tracking keeps loops out.
  if (info !== undefined && info.type !== 'directory') return undefined;
  const next = new Set(ancestors);
  next.add(key);
  return next;
}

function addFileMatch(ctx: WalkContext, entry: FsDirEntry): void {
  ctx.matches.push({
    target: entry.target,
    path: entry.target.displayPath,
    key: String(entry.target.targetKey),
    ...(entry.version === undefined ? {} : { version: String(entry.version) }),
  });
}

/**
 * Walk `segments[index..]` below `dir`.
 *
 * `prefetched` carries a listing already obtained by a preceding `**` so
 * zero-level globstar matches do not list the same directory twice.
 */
async function walk(
  ctx: WalkContext,
  dir: FsTarget,
  ancestors: ReadonlySet<string>,
  index: number,
  prefetched?: FsDirEntry[],
): Promise<void> {
  const segment = ctx.segments[index]!;
  if (segment.kind === 'globstar') {
    const entries = prefetched ?? await listDirectory(ctx, dir);
    const last = index === ctx.segments.length - 1;
    if (last) {
      for (const entry of entries) {
        ctx.signal?.throwIfAborted();
        if (entry.name.startsWith('.') || entry.type !== 'file') continue;
        addFileMatch(ctx, entry);
      }
    } else {
      await walk(ctx, dir, ancestors, index + 1, entries);
    }
    for (const entry of entries) {
      ctx.signal?.throwIfAborted();
      if (entry.name.startsWith('.') || entry.type !== 'directory') continue;
      const next = await descendDirectory(ctx, entry, ancestors);
      if (next) await walk(ctx, entry.target, next, index);
    }
    return;
  }

  const entries = prefetched ?? await listDirectory(ctx, dir);
  const last = index === ctx.segments.length - 1;
  const ignoreCase = await directoryCaseInsensitive(ctx, dir, entries);
  if (segment.kind === 'literal') {
    for (const entry of entries) {
      ctx.signal?.throwIfAborted();
      if (!sameName(entry.name, segment.text, ignoreCase)) continue;
      if (last) {
        if (entry.type === 'file') addFileMatch(ctx, entry);
      } else if (entry.type === 'directory') {
        const next = await descendDirectory(ctx, entry, ancestors);
        if (next) await walk(ctx, entry.target, next, index + 1);
      }
    }
    return;
  }

  const pattern = segmentRegExp(segment, ignoreCase);
  const allowDot = segment.text.startsWith('.');
  for (const entry of entries) {
    ctx.signal?.throwIfAborted();
    if (entry.name.startsWith('.') && !allowDot) continue;
    if (!pattern.test(entry.name)) continue;
    if (last) {
      if (entry.type === 'file') addFileMatch(ctx, entry);
    } else if (entry.type === 'directory') {
      const next = await descendDirectory(ctx, entry, ancestors);
      if (next) await walk(ctx, entry.target, next, index + 1);
    }
  }
}

async function expandAlternative(
  state: ExpandState,
  chars: readonly MaskedChar[],
  seen: Set<string>,
  sources: ExpandedSource[],
): Promise<void> {
  const { word, fs, cwd, signal } = state;
  const segments = splitSegments(chars, word);
  const firstPattern = segments.findIndex(segment => segment.kind !== 'literal');
  if (firstPattern === -1) {
    const source = await resolveLiteralSource(state, textOf(chars), 'pattern', true);
    if (source) recordSource(state, seen, sources, source);
    return;
  }
  const prefixText = textOf(chars.slice(0, segments[firstPattern]!.start));
  const basePath = prefixText.length > 0 ? prefixText : '.';
  signal?.throwIfAborted();
  let base: FsTarget;
  let info: FsInfo | undefined;
  try {
    base = await fs.resolve(basePath, { cwd, signal });
    info = await fs.stat(base, signal);
  } catch (error) {
    if (signal?.aborted) signal.throwIfAborted();
    if (isMissingFsError(error) || errorCode(error) === 'FS_NOT_DIRECTORY') return;
    throw error;
  }
  signal?.throwIfAborted();
  // A provider may report only files from `stat`. The directory check here is
  // best-effort: an explicit non-directory answer rules the prefix out, while
  // an absent answer falls through to `listDir`, which reports a missing or
  // non-directory base without matching anything.
  if (info !== undefined && info.type !== 'directory') return;
  const context: WalkContext = {
    fs, word, cwd, signal, segments,
    budget: state.budget, maxTraversal: state.maxTraversal, matches: [], caseInsensitive: new Map(),
  };
  await walk(context, base, new Set([String(base.targetKey)]), firstPattern);
  context.matches.sort((left, right) => {
    const byPath = compareCodePoints(normalizedSortPath(left.path), normalizedSortPath(right.path));
    return byPath !== 0 ? byPath : compareCodePoints(left.key, right.key);
  });
  for (const match of context.matches) {
    const source: ExpandedSource = {
      word,
      path: match.path,
      canonical: match.path,
      key: match.key,
      isDocio: false,
      matchedBy: 'pattern',
      target: match.target,
      ...(match.version === undefined ? {} : { version: match.version }),
    };
    recordSource(state, seen, sources, source);
  }
}

async function expandWord(state: ExpandState): Promise<ExpressionResult> {
  const { word, signal } = state;
  let chars = flattenWord(word);
  const decoded = textOf(chars);

  if (DOCIO_SCHEME.test(decoded)) {
    let canonical: string;
    try {
      canonical = parseResourceUri(decoded, {
        ...(state.maxEmbeddedDepth === undefined ? {} : { maxEmbeddedDepth: state.maxEmbeddedDepth }),
        preferImage: false,
      }).canonicalUri;
    } catch (error) {
      throw new QuerySourceError(detailOf(error, 'Invalid docio resource URI'), word.range, 'QUERY_SOURCE_INVALID_URI');
    }
    const source: ExpandedSource = {
      word,
      path: canonical,
      canonical,
      key: canonical,
      isDocio: true,
      matchedBy: 'literal',
    };
    const seen = new Set<string>();
    const sources: ExpandedSource[] = [];
    recordSource(state, seen, sources, source);
    return { word, kind: 'docio', sources, empty: false };
  }

  if (FILE_SCHEME.test(decoded)) chars = fileUriToPathChars(chars, word);

  const isPattern = chars.some(char => char.active && GLOB_CHARS.has(char.ch));
  if (!isPattern) {
    const source = await resolveLiteralSource(state, textOf(chars), 'literal', false);
    const seen = new Set<string>();
    const sources: ExpandedSource[] = [];
    if (source) recordSource(state, seen, sources, source);
    return { word, kind: 'literal', sources, empty: false };
  }

  signal?.throwIfAborted();
  const alternatives = expandBraces(chars, word);
  const seen = new Set<string>();
  const sources: ExpandedSource[] = [];
  for (const alternative of alternatives) {
    signal?.throwIfAborted();
    await expandAlternative(state, alternative, seen, sources);
  }
  return { word, kind: 'pattern', sources, empty: sources.length === 0 };
}

/**
 * Expand ordered path words into ordered source expressions.
 *
 * The result has one entry per input word, in the same order. Literal paths and
 * `docio://` URIs always produce exactly one source or a `QuerySourceError`;
 * pattern expressions never throw for "no match" and instead return
 * `sources: []` with `empty: true`. Duplicate bindings are removed within one
 * word (first occurrence wins); the caller deduplicates across words.
 */
export async function expandPathExpressions(
  fs: QueryFs,
  words: readonly QueryWord[],
  options: ExpandOptions,
): Promise<ExpressionResult[]> {
  const maxSources = optionLimit(options.maxSources, DEFAULT_MAX_SOURCES, 'maxSources');
  const maxTraversal = optionLimit(options.maxTraversal, DEFAULT_MAX_TRAVERSAL, 'maxTraversal');
  const budget: Budget = { sources: 0, traversal: 0 };
  const results: ExpressionResult[] = [];
  for (const word of words) {
    options.signal?.throwIfAborted();
    results.push(await expandWord({
      fs,
      word,
      cwd: options.cwd,
      ...(options.signal === undefined ? {} : { signal: options.signal }),
      maxSources,
      maxTraversal,
      ...(options.maxEmbeddedDepth === undefined ? {} : { maxEmbeddedDepth: options.maxEmbeddedDepth }),
      budget,
    }));
  }
  return results;
}
