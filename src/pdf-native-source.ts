import type { PdfiumPage } from './pdfium-engine.js';

const whitespace = /[\p{White_Space}\u001c-\u001f]/u;
export const isPdfWhitespace = (text: string) => whitespace.test(text);
export const pdfWhitespaceOnly = (text: string) => /^[\p{White_Space}\u001c-\u001f]*$/u.test(text);

export function pdfSourceLines(text: string): string[] {
  if (!text) return [];
  const lines = text.split(/\r\n?|\n/);
  if (text.endsWith('\r') || text.endsWith('\n')) lines.pop();
  return lines;
}

export function exactPageCharacters(page: PdfiumPage): PdfiumPage['characters'] | undefined {
  let offset = 0;
  for (const character of page.characters) {
    if (!page.text.startsWith(character.text, offset)) return;
    offset += character.text.length;
  }
  if (offset === page.text.length) return page.characters;
}

export function* sourceScalars(text: string) {
  let offset = 0, line = 1, previousCr = false;
  for (const character of text) {
    yield { character, offset, line };
    offset += character.length;
    if (character === '\r' || character === '\n' && !previousCr) line++;
    previousCr = character === '\r';
  }
}
