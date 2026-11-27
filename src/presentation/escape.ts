import { escapeLine } from '../line-escape.js';
export { escapeLine, type EscapeLineOptions } from '../line-escape.js';

export const ELLIPSIS = '…';

const PARTIAL_ESCAPE = /\\(?:u(?:[0-9a-f]{0,3}|\{[0-9a-f]{0,6}))?$/u;

export function codePointLength(text: string): number {
  let length = 0;
  for (const _character of text) {
    length += 1;
  }
  return length;
}

export function truncate(text: string, cap: number, ellipsis: string = ELLIPSIS): string {
  if (text.length <= cap) {
    return text;
  }
  const kept = Math.max(0, cap - codePointLength(ellipsis));
  let keptEnd = 0;
  let count = 0;
  let index = 0;
  for (const character of text) {
    if (count === kept) {
      keptEnd = index;
    }
    count += 1;
    index += character.length;
    if (count > cap) {
      return `${text.slice(0, keptEnd)}${ellipsis}`;
    }
  }
  return text;
}

export function truncateEscaped(text: string, cap: number): string {
  const characters = Array.from(text);
  if (characters.length <= cap) {
    return text;
  }
  const kept = characters.slice(0, Math.max(0, cap - 1)).join('').replace(PARTIAL_ESCAPE, '');
  return `${kept}${ELLIPSIS}`;
}

export function quote(text: string, cap?: number): string {
  return escapeLine(JSON.stringify(cap === undefined ? text : truncate(text, cap)));
}
