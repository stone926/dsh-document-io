import { DocumentError } from '../errors.js';
import { formatIntervals, parseIntervals, type Interval } from '../view/intervals.js';
import { tokenizeQuery, type QueryOperatorToken, type QueryToken, type QueryWordToken } from './lexer.js';
import {
  QuerySyntaxError,
  type BranchArm,
  type QueryAst,
  type QueryOrigin,
  type QueryRootPipe,
  type QuerySearchField,
  type QuerySearchSpec,
  type QueryStep,
  type QueryWord,
  type SourceRange,
} from './syntax-types.js';

export { QuerySyntaxError, QueryValidationError } from './syntax-types.js';

type SimpleKeyword = 'recalc' | 'visible' | 'hidden' | 'all' | 'outline';
type IntervalKeyword = 'pages' | 'lines';

const SIMPLE_KEYWORDS: readonly SimpleKeyword[] = ['recalc', 'visible', 'hidden', 'all', 'outline'];
const KEYWORDS: ReadonlySet<string> = new Set([
  ...SIMPLE_KEYWORDS, 'pages', 'range', 'lines', 'rg',
]);
const SEARCH_FIELDS: ReadonlySet<string> = new Set<QuerySearchField>(['value', 'formula', 'comment', 'link']);
const STAGE_LIST = 'recalc, visible, hidden, all, outline, pages, range, lines, rg';

/** A stage keyword is one word that was written entirely without quotes. */
function isPlainWord(word: QueryWord): boolean {
  return word.fragments.length === 1 && word.fragments[0]!.quoted === false;
}

function describeToken(token: QueryToken): string {
  return token.kind === 'word' ? JSON.stringify(token.word.text) : `'${token.operator}'`;
}

function unknownOptionMessage(word: QueryWord): string {
  let message = `Unknown rg option ${JSON.stringify(word.text)}. Allowed flags: -F, -i, -Fi, -iF, --raw, -A N, -B N, -C N, --field value|formula|comment|link.`;
  if (/^-[ABC]\d+$/u.test(word.text)) {
    message += ` Write context counts with a space, e.g. ${word.text.slice(0, 2)} ${word.text.slice(2)}.`;
  }
  message += " To search for a pattern that starts with '-', put '--' before it, e.g. rg -F -- -draft.";
  return message;
}

function isSearchField(value: string): value is QuerySearchField {
  return SEARCH_FIELDS.has(value);
}

class QueryParser {
  private index = 0;

  constructor(private readonly source: string, private readonly tokens: readonly QueryToken[]) {}

  parse(): QueryAst {
    const sequence = this.parseQuerySequence(false);
    return {
      kind: 'query',
      roots: sequence.roots,
      range: { start: sequence.start, end: sequence.end },
    };
  }

  private peek(): QueryToken | undefined {
    return this.tokens[this.index];
  }

  private consume(): QueryToken {
    const token = this.tokens[this.index];
    if (!token) throw new QuerySyntaxError('Unexpected end of query.', this.endRange());
    this.index++;
    return token;
  }

  private endRange(): SourceRange {
    return { start: this.source.length, end: this.source.length };
  }

  private atOperator(operator: QueryOperatorToken['operator']): boolean {
    const token = this.peek();
    return token?.kind === 'operator' && token.operator === operator;
  }

  private unclosedGroup(open: QueryOperatorToken): QuerySyntaxError {
    return new QuerySyntaxError(
      "Unclosed group: add ')' to close this '('. Groups may span lines.",
      { start: open.range.start, end: this.source.length },
    );
  }

  private parseQuerySequence(nested: boolean): { roots: QueryRootPipe[]; start: number; end: number } {
    const start = this.peek()?.range.start ?? this.source.length;
    const roots: QueryRootPipe[] = [];
    for (;;) {
      const token = this.peek();
      if (!token) return { roots, start, end: roots.at(-1)?.range.end ?? start };
      if (token.kind === 'operator' && token.operator === ';') {
        throw new QuerySyntaxError("Empty branch: expected a query before ';'.", token.range);
      }
      if (token.kind === 'operator' && token.operator === ')') {
        if (nested && roots.length === 0) {
          throw new QuerySyntaxError("Empty group: expected a query inside '(...)'.", token.range);
        }
        if (nested) return { roots, start, end: roots.at(-1)!.range.end };
        throw new QuerySyntaxError("Unexpected ')' without a matching '('.", token.range);
      }
      if (token.kind === 'operator' && token.operator === '|') {
        throw new QuerySyntaxError(
          "Missing origin before '|': start each branch with a file path, glob or docio:// URI.",
          token.range,
        );
      }
      const root = this.parseRootPipe();
      roots.push(root);
      const next = this.peek();
      if (!next) return { roots, start, end: root.range.end };
      if (next.kind === 'operator' && next.operator === ';') {
        this.index++;
        const after = this.peek();
        if (!after) {
          throw new QuerySyntaxError(
            "Empty branch after ';': add another query or remove the trailing ';'.",
            next.range,
          );
        }
        if (after.kind === 'operator' && after.operator === ')') {
          if (nested) {
            throw new QuerySyntaxError(
              "Empty branch after ';': add a query before ')' or remove the trailing ';'.",
              next.range,
            );
          }
          throw new QuerySyntaxError("Unexpected ')' without a matching '('.", after.range);
        }
        if (after.kind === 'operator' && after.operator === ';') {
          throw new QuerySyntaxError("Empty branch: expected a query between ';' separators.", after.range);
        }
        continue;
      }
      if (next.kind === 'operator' && next.operator === ')') {
        if (nested) return { roots, start, end: root.range.end };
        throw new QuerySyntaxError("Unexpected ')' without a matching '('.", next.range);
      }
      throw new QuerySyntaxError(
        `Unexpected ${describeToken(next)} after a query; separate independent queries with ';' or apply a stage with '|'.`,
        next.range,
      );
    }
  }

  private parseRootPipe(): QueryRootPipe {
    const origin = this.parseOrigin();
    const steps: QueryStep[] = [];
    let end = origin.range.end;
    let previousWasSearch = false;
    while (this.atOperator('|')) {
      const pipe = this.consume() as QueryOperatorToken;
      const next = this.peek();
      if (!next) {
        throw new QuerySyntaxError(
          "Missing stage after '|': add a stage such as outline, all or rg, or remove the trailing '|'.",
          pipe.range,
        );
      }
      if (next.kind === 'operator' && (next.operator === ';' || next.operator === ')' || next.operator === '|')) {
        throw new QuerySyntaxError("Missing stage after '|': add a stage before this separator.", pipe.range);
      }
      const step = this.parseStep(previousWasSearch);
      steps.push(step);
      end = step.range.end;
      previousWasSearch = step.kind === 'search';
    }
    return { kind: 'root', origin, steps, range: { start: origin.range.start, end } };
  }

  private parseOrigin(): QueryOrigin {
    const token = this.peek();
    if (!token) throw new QuerySyntaxError('Query is empty: start with a file path, glob or docio:// URI.', this.endRange());
    if (token.kind === 'word') {
      const paths: QueryWord[] = [];
      while (this.peek()?.kind === 'word') paths.push((this.consume() as QueryWordToken).word);
      return {
        kind: 'paths',
        paths,
        range: { start: paths[0]!.range.start, end: paths[paths.length - 1]!.range.end },
      };
    }
    if (token.operator === '(') return this.parseGroupOrigin();
    if (token.operator === '|') {
      throw new QuerySyntaxError(
        "Missing origin before '|': start each branch with a file path, glob or docio:// URI.",
        token.range,
      );
    }
    if (token.operator === ';') {
      throw new QuerySyntaxError("Empty branch: expected a query before ';'.", token.range);
    }
    throw new QuerySyntaxError("Unexpected ')' without a matching '('.", token.range);
  }

  private parseGroupOrigin(): QueryOrigin {
    const open = this.consume() as QueryOperatorToken;
    const immediate = this.peek();
    if (immediate?.kind === 'operator' && immediate.operator === ')') {
      throw new QuerySyntaxError(
        "Empty group: expected a query inside '(...)'.",
        { start: open.range.start, end: immediate.range.end },
      );
    }
    const sequence = this.parseQuerySequence(true);
    const close = this.peek();
    if (!close) throw this.unclosedGroup(open);
    if (!(close.kind === 'operator' && close.operator === ')')) {
      throw new QuerySyntaxError("Expected ')' to close this '('.", { start: open.range.start, end: this.source.length });
    }
    this.index++;
    return {
      kind: 'group',
      query: {
        kind: 'query',
        roots: sequence.roots,
        range: { start: sequence.start, end: sequence.end },
      },
      range: { start: open.range.start, end: close.range.end },
    };
  }

  private parseStep(previousWasSearch: boolean): QueryStep {
    const token = this.peek();
    if (!token) throw new QuerySyntaxError('Missing stage.', this.endRange());
    if (token.kind === 'operator') {
      if (token.operator === '(') return this.parseGroupStep();
      throw new QuerySyntaxError("Missing stage after '|'.", token.range);
    }
    const word = token.word;
    const plain = isPlainWord(word);
    if (plain) {
      const simple = SIMPLE_KEYWORDS.find(keyword => keyword === word.text);
      if (simple) return this.parseSimpleStep(word, simple);
      if (word.text === 'pages' || word.text === 'lines') return this.parseIntervalsStep(word, word.text);
      if (word.text === 'range') return this.parseRangeStep(word);
      if (word.text === 'rg') return this.parseSearchStep(word);
    }
    if (!plain && KEYWORDS.has(word.text)) {
      throw new QuerySyntaxError(
        `Unknown step ${JSON.stringify(word.raw)}: stage names must be unquoted words (${STAGE_LIST}).`,
        word.range,
      );
    }
    if (previousWasSearch) {
      throw new QuerySyntaxError(
        `Unknown step ${JSON.stringify(word.text)} after '|'. To search for a regular-expression alternation, quote the whole pattern, e.g. rg 'a|b'.`,
        word.range,
      );
    }
    if (!plain) {
      throw new QuerySyntaxError(
        `Unknown step ${JSON.stringify(word.raw)}: stage names must be unquoted words (${STAGE_LIST}).`,
        word.range,
      );
    }
    throw new QuerySyntaxError(
      `Unknown step ${JSON.stringify(word.text)} after '|'. Stages are ${STAGE_LIST}.`,
      word.range,
    );
  }

  private parseSimpleStep(word: QueryWord, kind: SimpleKeyword): QueryStep {
    this.index++;
    const next = this.peek();
    if (next?.kind === 'word') {
      throw new QuerySyntaxError(
        `Unexpected extra operand ${JSON.stringify(next.word.text)} after '${kind}'; '${kind}' takes no operand. Separate stages with '|'.`,
        next.word.range,
      );
    }
    return { kind, word, range: word.range };
  }

  private parseIntervalsStep(word: QueryWord, kind: IntervalKeyword): QueryStep {
    this.index++;
    const token = this.peek();
    if (!token || token.kind !== 'word') {
      throw new QuerySyntaxError(
        `${kind} requires a selection such as 1-3 or 2,5, e.g. ${kind} 1-3.`,
        word.range,
      );
    }
    const spanWord = (this.consume() as QueryWordToken).word;
    let intervals: Interval[];
    try {
      intervals = parseIntervals(spanWord.text, kind);
    } catch (error) {
      if (error instanceof DocumentError) throw new QuerySyntaxError(error.message, spanWord.range);
      throw error;
    }
    const after = this.peek();
    if (after?.kind === 'word') {
      throw new QuerySyntaxError(
        `Unexpected extra operand ${JSON.stringify(after.word.text)} after ${kind} ${JSON.stringify(spanWord.text)}; ${kind} takes one comma-separated selection.`,
        after.word.range,
      );
    }
    return {
      kind,
      intervals,
      // Canonical spelling: compile/description/dedupe compare steps by this value,
      // while `word` keeps the original spans text and source range.
      spelling: formatIntervals(intervals),
      word: spanWord,
      range: { start: word.range.start, end: spanWord.range.end },
    };
  }

  private parseRangeStep(word: QueryWord): QueryStep {
    this.index++;
    const areas: QueryWord[] = [];
    while (this.peek()?.kind === 'word') areas.push((this.consume() as QueryWordToken).word);
    if (areas.length === 0) {
      throw new QuerySyntaxError(
        'range requires at least one worksheet area such as Sales!A1:F20, Sales!2:8 or *.',
        word.range,
      );
    }
    return {
      kind: 'range',
      areas,
      range: { start: word.range.start, end: areas[areas.length - 1]!.range.end },
    };
  }

  private parseSearchStep(keywordWord: QueryWord): QueryStep {
    this.index++;
    let literal = false;
    let ignoreCase = false;
    let raw = false;
    let beforeCount: number | undefined;
    let afterCount: number | undefined;
    let centerCount: number | undefined;
    let field: QuerySearchField | undefined;
    let patternWord: QueryWord | undefined;

    for (;;) {
      const token = this.peek();
      if (!token || token.kind !== 'word') break;
      const word = token.word;
      const plain = isPlainWord(word);
      if (plain && word.text === '--') {
        this.index++;
        const patternToken = this.peek();
        if (!patternToken || patternToken.kind !== 'word') {
          throw new QuerySyntaxError("rg requires a search pattern after '--'.", word.range);
        }
        patternWord = (this.consume() as QueryWordToken).word;
        break;
      }
      if (!plain || !word.text.startsWith('-')) {
        patternWord = word;
        this.index++;
        break;
      }
      const flag = word.text;
      if (flag === '-F') {
        if (literal) {
          throw new QuerySyntaxError("Duplicate rg option '-F': this flag is already set; each flag may appear only once.", word.range);
        }
        literal = true;
        this.index++;
        continue;
      }
      if (flag === '-i') {
        if (ignoreCase) {
          throw new QuerySyntaxError("Duplicate rg option '-i': this flag is already set; each flag may appear only once.", word.range);
        }
        ignoreCase = true;
        this.index++;
        continue;
      }
      if (flag === '-Fi' || flag === '-iF') {
        if (literal || ignoreCase) {
          const repeated = literal && ignoreCase ? '-Fi' : literal ? '-F' : '-i';
          throw new QuerySyntaxError(
            `Duplicate rg option ${flag}: it repeats the '${repeated}' flag, which is already set. Write -Fi once.`,
            word.range,
          );
        }
        literal = true;
        ignoreCase = true;
        this.index++;
        continue;
      }
      if (flag === '--raw') {
        if (raw) {
          throw new QuerySyntaxError("Duplicate rg option '--raw': this flag is already set; each flag may appear only once.", word.range);
        }
        raw = true;
        this.index++;
        continue;
      }
      if (flag === '-A' || flag === '-B' || flag === '-C') {
        this.index++;
        const countToken = this.peek();
        if (!countToken || countToken.kind !== 'word') {
          throw new QuerySyntaxError(
            `Option '${flag}' requires a non-negative integer count, e.g. ${flag} 1.`,
            word.range,
          );
        }
        if (isPlainWord(countToken.word) && countToken.word.text === '--') {
          throw new QuerySyntaxError(
            `Option '${flag}' requires a non-negative integer count before '--', e.g. ${flag} 1 -- pattern.`,
            word.range,
          );
        }
        const countWord = (this.consume() as QueryWordToken).word;
        if (!/^\d+$/u.test(countWord.text) || !Number.isSafeInteger(Number(countWord.text))) {
          throw new QuerySyntaxError(
            `Option '${flag}' requires a non-negative safe integer count, got ${JSON.stringify(countWord.text)}.`,
            countWord.range,
          );
        }
        const count = Number(countWord.text);
        if (flag === '-C') {
          if (beforeCount !== undefined || afterCount !== undefined) {
            throw new QuerySyntaxError(
              "rg context option '-C' conflicts with -A/-B: -C cannot be combined with per-side context flags. Use either -C N or separate -A N/-B N.",
              word.range,
            );
          }
          if (centerCount !== undefined) {
            throw new QuerySyntaxError(
              "Duplicate rg option '-C': this context flag is already set; each flag may appear only once.",
              word.range,
            );
          }
          centerCount = count;
        } else if (flag === '-A') {
          if (centerCount !== undefined) {
            throw new QuerySyntaxError(
              "rg context option '-A' conflicts with -C: -C cannot be combined with -A/-B. Use either -C N or separate -A N/-B N.",
              word.range,
            );
          }
          if (afterCount !== undefined) {
            throw new QuerySyntaxError(
              "Duplicate rg option '-A': this context flag is already set; each flag may appear only once.",
              word.range,
            );
          }
          afterCount = count;
        } else {
          if (centerCount !== undefined) {
            throw new QuerySyntaxError(
              "rg context option '-B' conflicts with -C: -C cannot be combined with -A/-B. Use either -C N or separate -A N/-B N.",
              word.range,
            );
          }
          if (beforeCount !== undefined) {
            throw new QuerySyntaxError(
              "Duplicate rg option '-B': this context flag is already set; each flag may appear only once.",
              word.range,
            );
          }
          beforeCount = count;
        }
        continue;
      }
      if (flag === '--field') {
        this.index++;
        const fieldToken = this.peek();
        if (!fieldToken || fieldToken.kind !== 'word') {
          throw new QuerySyntaxError("Option '--field' requires one of value, formula, comment or link.", word.range);
        }
        if (isPlainWord(fieldToken.word) && fieldToken.word.text === '--') {
          throw new QuerySyntaxError("Option '--field' requires a field name before '--': value, formula, comment or link.", word.range);
        }
        const fieldWord = (this.consume() as QueryWordToken).word;
        if (!isSearchField(fieldWord.text)) {
          throw new QuerySyntaxError(
            `Unknown --field value ${JSON.stringify(fieldWord.text)}; use value, formula, comment or link.`,
            fieldWord.range,
          );
        }
        if (field !== undefined) {
          throw new QuerySyntaxError("Duplicate rg option '--field': this flag is already set; each field may be set only once.", word.range);
        }
        field = fieldWord.text;
        continue;
      }
      throw new QuerySyntaxError(unknownOptionMessage(word), word.range);
    }

    if (!patternWord) {
      const blocking = this.peek();
      if (blocking?.kind === 'operator' && blocking.operator === '(') {
        throw new QuerySyntaxError(
          "Unexpected '(' after 'rg': put the whole regular expression in quotes, e.g. rg 'a|b' or rg 'foo(bar)'.",
          blocking.range,
        );
      }
      throw new QuerySyntaxError(
        'rg requires a search pattern, e.g. rg -Fi risk or rg -F -- -draft.',
        keywordWord.range,
      );
    }

    const trailing = this.peek();
    if (trailing?.kind === 'word') {
      throw new QuerySyntaxError(
        `Unexpected extra operand ${JSON.stringify(trailing.word.text)} after the rg pattern. Put the whole pattern in quotes if it contains spaces.`,
        trailing.word.range,
      );
    }
    if (trailing?.kind === 'operator' && trailing.operator === '(') {
      throw new QuerySyntaxError(
        "Unexpected '(' after the rg pattern: put the whole regular expression in quotes, e.g. rg 'a|b' or rg 'foo(bar)'.",
        trailing.range,
      );
    }

    const pattern = patternWord.text;
    const codePoints = [...pattern].length;
    if (codePoints < 1 || codePoints > 200) {
      throw new QuerySyntaxError(
        `rg pattern must contain 1 to 200 Unicode code points; got ${codePoints}.`,
        patternWord.range,
      );
    }

    const spec: QuerySearchSpec = {
      pattern,
      literal,
      ignoreCase,
      raw,
      before: beforeCount ?? centerCount ?? 0,
      after: afterCount ?? centerCount ?? 0,
    };
    if (field !== undefined) spec.field = field;
    return {
      kind: 'search',
      spec,
      range: { start: keywordWord.range.start, end: patternWord.range.end },
    };
  }

  private parseGroupStep(): QueryStep {
    const open = this.consume() as QueryOperatorToken;
    const arms: BranchArm[] = [];
    for (;;) {
      const token = this.peek();
      if (!token) throw this.unclosedGroup(open);
      if (token.kind === 'operator' && token.operator === ')') {
        if (arms.length === 0) {
          throw new QuerySyntaxError(
            "Empty group: expected at least one stage inside '(...)'.",
            { start: open.range.start, end: token.range.end },
          );
        }
        throw new QuerySyntaxError("Empty branch after ';': add a stage before ')'.", token.range);
      }
      if (token.kind === 'operator' && token.operator === ';') {
        throw new QuerySyntaxError("Empty branch: expected a stage before ';'.", token.range);
      }
      if (token.kind === 'operator' && token.operator === '|') {
        throw new QuerySyntaxError("Missing stage before '|' in the grouped stage.", token.range);
      }
      const arm = this.parseArm();
      arms.push(arm);
      const next = this.peek();
      if (!next) throw this.unclosedGroup(open);
      if (next.kind === 'operator' && next.operator === ';') {
        this.index++;
        continue;
      }
      if (next.kind === 'operator' && next.operator === ')') {
        this.index++;
        if (arms.length < 2) {
          throw new QuerySyntaxError(
            "A grouped stage needs at least two alternatives separated by ';', e.g. (outline; all).",
            { start: open.range.start, end: next.range.end },
          );
        }
        return { kind: 'group', arms, range: { start: open.range.start, end: next.range.end } };
      }
      throw new QuerySyntaxError(`Unexpected ${describeToken(next)} after a grouped stage.`, next.range);
    }
  }

  private parseArm(): BranchArm {
    const first = this.peek();
    if (!first) throw new QuerySyntaxError('Missing stage in grouped stage.', this.endRange());
    const start = first.range.start;
    const steps: QueryStep[] = [];
    let previousWasSearch = false;
    for (;;) {
      const step = this.parseStep(previousWasSearch);
      steps.push(step);
      previousWasSearch = step.kind === 'search';
      const next = this.peek();
      if (!next) break;
      if (next.kind === 'operator' && (next.operator === ';' || next.operator === ')')) break;
      if (next.kind === 'operator' && next.operator === '|') {
        this.index++;
        const after = this.peek();
        if (!after) {
          throw new QuerySyntaxError(
            "Missing stage after '|': add a stage such as outline, all or rg, or remove the trailing '|'.",
            next.range,
          );
        }
        if (after.kind === 'operator' && (after.operator === ';' || after.operator === ')' || after.operator === '|')) {
          throw new QuerySyntaxError("Missing stage after '|': add a stage before this separator.", next.range);
        }
        continue;
      }
      throw new QuerySyntaxError(
        `Unexpected ${describeToken(next)} after a stage; separate stages with '|' or alternatives with ';'.`,
        next.range,
      );
    }
    return {
      kind: 'arm',
      steps,
      range: { start, end: steps[steps.length - 1]!.range.end },
    };
  }
}

/**
 * Parse one unified query string into its syntax tree (`§3.1`). Only grammar,
 * quoting and static primitive-argument errors are reported here; stage order,
 * tool capability and source/area semantics are validated by the compiler.
 */
export function parseQuery(source: string): QueryAst {
  if (typeof source !== 'string') throw new TypeError('query must be a string');
  const tokens = tokenizeQuery(source);
  if (tokens.length === 0) {
    throw new QuerySyntaxError(
      'Query is empty: start with a file path, glob or docio:// URI.',
      { start: 0, end: source.length },
    );
  }
  return new QueryParser(source, tokens).parse();
}
