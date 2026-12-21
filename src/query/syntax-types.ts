import type { Interval } from '../view/intervals.js';

/** UTF-16 character offsets into the original query string. */
export interface SourceRange {
  start: number;
  end: number;
}

/** One quoted or unquoted spelling fragment of a word. */
export interface WordFragment {
  /** Decoded fragment text: quote delimiters removed, doubled quotes collapsed. Backslashes stay literal. */
  text: string;
  /** True when written with single or double quotes. Quoted characters never trigger glob, brace or operator syntax. */
  quoted: boolean;
  /** Exact source spelling including quote delimiters. */
  raw: string;
  range: SourceRange;
}

/**
 * One whitespace-delimited lexical word, possibly assembled from adjacent quoted
 * and unquoted fragments (`'Annual Reports'/*.pdf`). Operators are separate tokens.
 */
export interface QueryWord {
  /** Concatenation of every decoded fragment. */
  text: string;
  /** Exact original spelling of the word. */
  raw: string;
  fragments: WordFragment[];
  range: SourceRange;
}

/**
 * All path words belonging to one `paths` origin. Positive words are sources;
 * exclusion words filter every positive word in the same list.
 */
export interface QuerySourceList {
  readonly positive: QueryWord[];
  readonly exclusions: QueryWord[];
}

/**
 * True when the word's first decoded character is an unquoted `!`. Empty
 * fragments do not hide the first real character; quoted `!` is always literal.
 */
export function isExclusionWord(word: QueryWord): boolean {
  if (word.fragments.length === 0) return word.text.startsWith('!');
  for (const fragment of word.fragments) {
    if (fragment.text.length === 0) continue;
    const first = [...fragment.text][0];
    return !fragment.quoted && first === '!';
  }
  return false;
}

export type QuerySearchField = 'value' | 'formula' | 'comment' | 'link';

/** Validated options of one `rg` stage. */
export interface QuerySearchSpec {
  /** Decoded pattern (quotes removed; inner whitespace preserved verbatim). */
  pattern: string;
  /** `-F`: interpret the pattern as a literal string instead of RE2. */
  literal: boolean;
  /** `-i`: case-insensitive matching. */
  ignoreCase: boolean;
  /** `--raw`: disable NFKC/layout/line-joining enhancements. */
  raw: boolean;
  before: number;
  after: number;
  field?: QuerySearchField;
}

export interface PathsOrigin {
  kind: 'paths';
  paths: QueryWord[];
  range: SourceRange;
}

export interface GroupOrigin {
  kind: 'group';
  query: QueryAst;
  range: SourceRange;
}

export type QueryOrigin = PathsOrigin | GroupOrigin;

export interface BranchArm {
  kind: 'arm';
  steps: QueryStep[];
  range: SourceRange;
}

export type QueryStep =
  | { kind: 'recalc' | 'visible' | 'hidden' | 'all' | 'outline'; word: QueryWord; range: SourceRange }
  | { kind: 'pages' | 'lines'; intervals: Interval[]; spelling: string; word: QueryWord; range: SourceRange }
  | { kind: 'range'; areas: QueryWord[]; range: SourceRange }
  | { kind: 'search'; spec: QuerySearchSpec; range: SourceRange }
  | { kind: 'group'; arms: BranchArm[]; range: SourceRange };

export interface QueryRootPipe {
  kind: 'root';
  origin: QueryOrigin;
  steps: QueryStep[];
  range: SourceRange;
}

export interface QueryAst {
  kind: 'query';
  roots: QueryRootPipe[];
  range: SourceRange;
}

export type QueryTool = 'read' | 'read_image' | 'export';

/** Syntax errors carry the UTF-16 span of the offending query fragment. */
export class QuerySyntaxError extends Error {
  readonly range: SourceRange;

  constructor(message: string, range: SourceRange) {
    super(message);
    this.name = 'QuerySyntaxError';
    this.range = range;
  }
}

/** Semantic errors found while validating a parsed query; range is always present when known. */
export class QueryValidationError extends QuerySyntaxError {
  constructor(message: string, range: SourceRange) {
    super(message, range);
    this.name = 'QueryValidationError';
  }
}

/**
 * Source-expression expansion error (missing literal file, malformed glob,
 * exhausted traversal budget, ...). `code` is a stable identifier such as
 * `QUERY_SOURCE_NOT_FOUND`; `range` points at the offending query word.
 */
export class QuerySourceError extends Error {
  readonly range: SourceRange;
  readonly code: string;

  constructor(message: string, range: SourceRange, code: string) {
    super(message);
    this.name = 'QuerySourceError';
    this.range = range;
    this.code = code;
  }
}
