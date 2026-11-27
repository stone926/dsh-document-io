export const WORD_TEXT_SPACE = '\\p{White_Space}\\x1c-\\x1f';

const SPACE_CHARACTER = new RegExp(`[${WORD_TEXT_SPACE}]`, 'u');
const NON_SPACE_CHARACTER = new RegExp(`[^${WORD_TEXT_SPACE}]`, 'u');
const SPACE_RUN = new RegExp(`[${WORD_TEXT_SPACE}]+`, 'u');

export function isWordSpace(char: string): boolean {
  return SPACE_CHARACTER.test(char);
}

export function hasNonspace(text: string): boolean {
  return NON_SPACE_CHARACTER.test(text);
}

export function stripWordSpace(text: string): string {
  let start = 0, end = text.length;
  while (start < end && isWordSpace(text[start]!)) start++;
  while (end > start && isWordSpace(text[end - 1]!)) end--;
  return text.slice(start, end);
}

export function wordTokens(text: string | undefined): string[] {
  return text ? text.split(SPACE_RUN).filter(Boolean) : [];
}
