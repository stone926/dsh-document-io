
export interface EscapeLineOptions {
  keepTab?: boolean;
  embedded?: boolean;
}

const UNSAFE_CLASS = String.raw`\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F-\u009F\u061C\u200E\u200F`
  + String.raw`\u202A-\u202E\u2066-\u2069\u2028\u2029\uFFF9-\uFFFB\uD800-\uDFFF\u{E0000}-\u{E007F}`;

function unsafePattern(extra: string): RegExp {
  return new RegExp(String.raw`\r\n?|\n|[${extra}${UNSAFE_CLASS}]|(?<!^)\uFEFF`, 'gu');
}

const UNSAFE_KEEPING_TAB = unsafePattern('');
const UNSAFE = unsafePattern(String.raw`\u0009`);

function escapeMatch(match: string): string {
  if (match === '\n' || match === '\r' || match === '\r\n') {
    return '\\u000a';
  }
  const codePoint = match.codePointAt(0) ?? 0;
  if (codePoint > 0xffff) {
    return `\\u{${codePoint.toString(16)}}`;
  }
  return `\\u${codePoint.toString(16).padStart(4, '0')}`;
}

export function escapeLine(text: string, options: EscapeLineOptions = {}): string {
  const escaped = text.replace(options.keepTab ? UNSAFE_KEEPING_TAB : UNSAFE, escapeMatch);
  return options.embedded && escaped.startsWith('\uFEFF') ? `\\ufeff${escaped.slice(1)}` : escaped;
}
