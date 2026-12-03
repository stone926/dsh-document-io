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

export function expandPdfTabs(text: string): string {
  if (!text.includes('\t')) return text;
  let column = 0;
  const segments = text.split('\t');
  let value = '';
  for (const [index, segment] of segments.entries()) {
    if (index) {
      const spaces = 4 - column % 4;
      value += ' '.repeat(spaces);
      column += spaces;
    }
    value += segment;
    for (const _ of segment) column++;
  }
  return value;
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

export type PdfOffsetRange = [number, number];

export function pdfDeclarationLines(text: string, lines: readonly string[],
  declarations: readonly { logicalRange: PdfOffsetRange }[]): Map<number, PdfOffsetRange> {
  const references = new Map<number, PdfOffsetRange>();
  if (!declarations.length) return references;
  let start = 0, first = 0;
  for (const [ordinal, line] of lines.entries()) {
    let end = start + line.length;
    if (text[end] === '\r') end++;
    if (text[end] === '\n') end++;
    while (first < declarations.length) {
      const [a, b] = declarations[first]!.logicalRange;
      if (b > start || a === b && a === start) break;
      first++;
    }
    let after = first;
    while (after < declarations.length) {
      const [a, b] = declarations[after]!.logicalRange;
      if (a >= end && !(a === b && a === end && ordinal + 1 === lines.length)) break;
      after++;
    }
    if (after > first) references.set(ordinal + 1, [first, after]);
    start = end;
  }
  return references;
}
