import { QuerySyntaxError, type QueryWord, type SourceRange, type WordFragment } from './syntax-types.js';

/** One lexical word: adjacent quoted/unquoted fragments with no whitespace between them. */
export interface QueryWordToken {
  kind: 'word';
  word: QueryWord;
  range: SourceRange;
}

/** One of the four operators that are recognised only outside quotes. */
export interface QueryOperatorToken {
  kind: 'operator';
  operator: '|' | ';' | '(' | ')';
  range: SourceRange;
}

export type QueryToken = QueryWordToken | QueryOperatorToken;

const WHITESPACE = /\s/u;

function isOperatorChar(char: string): char is '|' | ';' | '(' | ')' {
  return char === '|' || char === ';' || char === '(' || char === ')';
}

function isQuoteChar(char: string): char is "'" | '"' {
  return char === "'" || char === '"';
}

/**
 * Split a query into operator and word tokens following §3.2 of the unified
 * query design: single and double quotes both quote, a doubled same quote is
 * one literal quote, backslash is literal (never an escape), adjacent quoted
 * and unquoted fragments form one word, and `| ; ( )` are operators only
 * outside quotes. Commas stay inside words so spans and brace lists lex as one
 * token.
 */
export function tokenizeQuery(source: string): QueryToken[] {
  if (typeof source !== 'string') throw new TypeError('query source must be a string');
  const tokens: QueryToken[] = [];
  let index = 0;
  while (index < source.length) {
    const char = source[index]!;
    if (WHITESPACE.test(char)) {
      index++;
      continue;
    }
    if (isOperatorChar(char)) {
      tokens.push({ kind: 'operator', operator: char, range: { start: index, end: index + 1 } });
      index++;
      continue;
    }
    const wordStart = index;
    const fragments: WordFragment[] = [];
    while (index < source.length) {
      const current = source[index]!;
      if (WHITESPACE.test(current) || isOperatorChar(current)) break;
      if (isQuoteChar(current)) {
        const quote = current;
        const quoteStart = index;
        index++;
        let text = '';
        let closed = false;
        while (index < source.length) {
          const inner = source[index]!;
          if (inner === quote) {
            if (source[index + 1] === quote) {
              text += quote;
              index += 2;
              continue;
            }
            index++;
            closed = true;
            break;
          }
          text += inner;
          index++;
        }
        if (!closed) {
          const kind = quote === "'" ? 'single' : 'double';
          throw new QuerySyntaxError(
            `Unterminated quote: add the closing ${kind} quote (${quote}) before the end of the query.`,
            { start: quoteStart, end: source.length },
          );
        }
        fragments.push({
          text,
          quoted: true,
          raw: source.slice(quoteStart, index),
          range: { start: quoteStart, end: index },
        });
        continue;
      }
      const fragmentStart = index;
      while (index < source.length) {
        const inner = source[index]!;
        if (WHITESPACE.test(inner) || isOperatorChar(inner) || isQuoteChar(inner)) break;
        index++;
      }
      const text = source.slice(fragmentStart, index);
      fragments.push({
        text,
        quoted: false,
        raw: text,
        range: { start: fragmentStart, end: index },
      });
    }
    const raw = source.slice(wordStart, index);
    tokens.push({
      kind: 'word',
      word: {
        text: fragments.map(fragment => fragment.text).join(''),
        raw,
        fragments,
        range: { start: wordStart, end: index },
      },
      range: { start: wordStart, end: index },
    });
  }
  return tokens;
}
