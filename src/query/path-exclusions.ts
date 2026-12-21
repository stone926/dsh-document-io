/**
 * Path-pattern exclusions for one source list. Exclusion words never touch the
 * filesystem; they are compiled into segment matchers and compared with the
 * candidate source's display path. Relative patterns are anchored at the
 * calling workspace just like positive path expressions.
 */
import * as path from 'node:path';
import type { FsTarget } from '@deepseek-ai/dsh-fs';
import {
  createPathSegment, expandBraces, fileUriToPathChars, flattenWord, flipNameCase, isPathSeparator, sameName,
  segmentMatches, textOf, type MaskedChar, type PathSegment,
} from './path-pattern.js';
import { QuerySourceError, type QuerySourceList, type QueryWord, type SourceRange } from './syntax-types.js';

const WINDOWS = process.platform === 'win32';
const FILE_SCHEME = /^file:/iu;

export const MAX_EXCLUSIONS_PER_LIST = 64;
export const MAX_EXCLUSION_WORD_LENGTH = 4096;

export interface ExclusionListIssue {
  readonly message: string;
  readonly range: SourceRange;
}

/**
 * Shared static validation for a source list's exclusion words. Compilation
 * turns the issue into a query validation error; direct expansion tests get a
 * QuerySourceError with the same message and range.
 */
export function exclusionListIssue(list: QuerySourceList): ExclusionListIssue | undefined {
  if (list.positive.length === 0 && list.exclusions.length > 0) {
    return {
      message: 'An exclusion needs at least one positive path expression in the same source list',
      range: list.exclusions[0]!.range,
    };
  }
  if (list.exclusions.length > MAX_EXCLUSIONS_PER_LIST) {
    return {
      message: `A source list may contain at most ${MAX_EXCLUSIONS_PER_LIST} exclusion path words`,
      range: list.exclusions[MAX_EXCLUSIONS_PER_LIST]!.range,
    };
  }
  for (const exclusion of list.exclusions) {
    const length = [...exclusion.text].length;
    if (length <= 1) {
      return { message: 'Exclusion path must not be empty', range: exclusion.range };
    }
    if (length > MAX_EXCLUSION_WORD_LENGTH) {
      return {
        message: `Exclusion path words must be at most ${MAX_EXCLUSION_WORD_LENGTH} characters`,
        range: exclusion.range,
      };
    }
  }
  return undefined;
}

interface CompiledExclusion {
  readonly root: string;
  readonly segments: readonly PathSegment[];
}

interface NormalizedPath {
  readonly root: string;
  readonly segments: readonly string[];
}

export interface ExclusionMatcher {
  /** True when at least one exclusion alternative matches this candidate. */
  matches(candidatePath: string, target: FsTarget): Promise<boolean>;
}

interface SplitMaskedPath {
  readonly absolute: boolean;
  readonly root: string;
  readonly segments: readonly MaskedChar[][];
}

function normalizedRoot(root: string): string {
  return WINDOWS ? root.replaceAll('\\', '/') : root;
}

function splitAbsolutePath(value: string): NormalizedPath {
  const absolute = path.resolve(value);
  const root = path.parse(absolute).root;
  const rest = absolute.slice(root.length);
  const splitter = WINDOWS ? /[\\/]+/u : /\/+/u;
  return {
    root: normalizedRoot(root),
    segments: rest.split(splitter).filter(segment => segment.length > 0),
  };
}

function splitMaskedPath(chars: readonly MaskedChar[]): SplitMaskedPath {
  const text = textOf(chars);
  const absolute = path.isAbsolute(text);
  const root = absolute ? normalizedRoot(path.parse(text).root) : '';
  const rootLength = root.length > 0 && text.startsWith(path.parse(text).root) ? [...path.parse(text).root].length : 0;
  const segments: MaskedChar[][] = [];
  let start = rootLength;
  let cursor = rootLength;
  const push = (end: number): void => {
    if (end > start) segments.push(chars.slice(start, end));
  };
  while (cursor < chars.length) {
    if (isPathSeparator(chars[cursor]!.ch)) {
      push(cursor);
      while (cursor < chars.length && isPathSeparator(chars[cursor]!.ch)) cursor += 1;
      start = cursor;
    } else {
      cursor += 1;
    }
  }
  push(chars.length);
  return { absolute, root, segments };
}

/** Lexically normalize `.` and `..` segments while preserving quote activity. */
function normalizeSegments(segments: readonly MaskedChar[][]): MaskedChar[][] {
  const stack: MaskedChar[][] = [];
  for (const segment of segments) {
    const text = textOf(segment);
    if (text === '.') continue;
    if (text === '..') {
      stack.pop();
      continue;
    }
    stack.push([...segment]);
  }
  return stack;
}

function literalPathChains(value: string): MaskedChar[][] {
  const { segments } = splitAbsolutePath(value);
  return segments.map(segment => [...segment].map(ch => ({ ch, active: false })));
}

function compileAlternative(chars: readonly MaskedChar[], cwd: string): CompiledExclusion {
  const parsed = splitMaskedPath(chars);
  let root: string;
  let segments: MaskedChar[][];
  if (parsed.absolute) {
    root = parsed.root;
    segments = normalizeSegments(parsed.segments);
  } else {
    const base = splitAbsolutePath(path.resolve(cwd));
    root = base.root;
    segments = normalizeSegments([...literalPathChains(path.resolve(cwd)), ...parsed.segments]);
  }
  return { root, segments: segments.map(segment => createPathSegment(segment)) };
}

function matchSegments(pattern: readonly PathSegment[], candidate: readonly string[], ignoreCase: boolean): boolean {
  const memo = new Map<number, boolean>();
  const width = candidate.length + 1;
  const visit = (patternIndex: number, candidateIndex: number): boolean => {
    const key = patternIndex * width + candidateIndex;
    const cached = memo.get(key);
    if (cached !== undefined) return cached;
    let answer = false;
    if (patternIndex === pattern.length) {
      answer = candidateIndex === candidate.length;
    } else {
      const segment = pattern[patternIndex]!;
      if (segment.kind === 'globstar') {
        if (patternIndex === pattern.length - 1) {
          // A trailing `**` matches one or more non-dot path segments.
          answer = candidateIndex < candidate.length
            && candidate.slice(candidateIndex).every(name => !name.startsWith('.'));
        } else {
          answer = visit(patternIndex + 1, candidateIndex);
          if (!answer && candidateIndex < candidate.length && !candidate[candidateIndex]!.startsWith('.')) {
            answer = visit(patternIndex, candidateIndex + 1);
          }
        }
      } else if (candidateIndex < candidate.length) {
        const name = candidate[candidateIndex]!;
        answer = (segment.kind === 'literal' || !name.startsWith('.') || segment.allowDot)
          && segmentMatches(segment, name, ignoreCase)
          && visit(patternIndex + 1, candidateIndex + 1);
      }
    }
    memo.set(key, answer);
    return answer;
  };
  return visit(0, 0);
}

function flippedPathSpelling(value: string): string {
  const root = path.parse(value).root;
  return root + flipNameCase(value.slice(root.length));
}

/**
 * Build one shared matcher for all exclusions in a source list. An exclusion
 * with no valid brace alternatives matches nothing; malformed brace/class
 * syntax is literal and therefore never throws.
 */
export async function createExclusionMatcher(
  fs: { resolve(path: string, opts?: { cwd?: string; signal?: AbortSignal }): Promise<FsTarget> },
  exclusions: readonly QueryWord[],
  cwd: string,
  signal?: AbortSignal,
): Promise<ExclusionMatcher> {
  const compiled: CompiledExclusion[] = [];
  for (const word of exclusions) {
    const chars = flattenWord(word);
    if (chars.length === 0 || chars[0]!.ch !== '!' || !chars[0]!.active) {
      throw new QuerySourceError('Exclusion path must start with an unquoted "!"', word.range, 'QUERY_SOURCE_INVALID_PATTERN');
    }
    let body = chars.slice(1);
    if (body.length === 0) {
      throw new QuerySourceError('Exclusion path must not be empty', word.range, 'QUERY_SOURCE_INVALID_PATTERN');
    }
    if (FILE_SCHEME.test(textOf(body))) body = fileUriToPathChars(body, word);
    const expansion = expandBraces(body, word);
    for (const alternative of expansion.alternatives) {
      if (textOf(alternative).length === 0) continue;
      compiled.push(compileAlternative(alternative, cwd));
    }
  }
  const caseCache = new Map<string, boolean>();
  const caseInsensitive = async (candidatePath: string, target: FsTarget): Promise<boolean> => {
    const directory = path.dirname(candidatePath);
    const cached = caseCache.get(directory);
    if (cached !== undefined) return cached;
    const flipped = flippedPathSpelling(candidatePath);
    if (flipped === candidatePath) return false;
    let result = false;
    try {
      const probe = await fs.resolve(flipped, signal === undefined ? undefined : { signal });
      result = String(probe.targetKey) === String(target.targetKey);
    } catch {
      result = false;
      if (signal?.aborted) signal.throwIfAborted();
    }
    caseCache.set(directory, result);
    return result;
  };
  return {
    async matches(candidatePath: string, target: FsTarget): Promise<boolean> {
      if (compiled.length === 0) return false;
      const absolute = path.resolve(candidatePath);
      const candidate = splitAbsolutePath(absolute);
      const ignoreCase = await caseInsensitive(absolute, target);
      return compiled.some(alternative =>
        sameName(alternative.root, candidate.root, ignoreCase)
        && matchSegments(alternative.segments, candidate.segments, ignoreCase));
    },
  };
}
