import type { PdfiumCharacter, PdfiumPage } from './pdfium-engine.js';
import { withoutPdfFontSubset } from './pdfium-engine-font.js';
import { symbolFontTable } from './symbol-maps.js';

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

export function normalizePdfWrapHyphens(
  text: string,
  characters: readonly PdfiumCharacter[] | undefined,
  declarations: readonly { logicalRange: PdfOffsetRange }[] = [],
): { text: string; characters: PdfiumCharacter[] | undefined; lines: Set<number>; offsets: number[] } {
  const lines = new Set<number>();
  const offsets: number[] = [];
  if (!characters || !text.includes('￾')) {
    return { text, characters: characters ? [...characters] : undefined, lines, offsets };
  }
  let declaredIndex = 0;
  let offset = 0;
  let line = 1;
  let previousCr = false;
  const normalizedChars = characters.map(character => {
    const start = offset;
    const end = start + character.text.length;
    while (declaredIndex < declarations.length && declarations[declaredIndex]!.logicalRange[1] <= start) {
      declaredIndex++;
    }
    const declared = declaredIndex < declarations.length
      && declarations[declaredIndex]!.logicalRange[0] <= start
      && declarations[declaredIndex]!.logicalRange[1] >= end;
    offset = end;
    const result = character.text === '￾' && character.isHyphen && !declared
      ? (offsets.push(start), lines.add(line), { ...character, text: '-' })
      : character;
    for (const scalar of character.text) {
      if (scalar === '\r' || scalar === '\n' && !previousCr) line++;
      previousCr = scalar === '\r';
    }
    return result;
  });
  if (!offsets.length) {
    return { text, characters: [...characters], lines, offsets };
  }
  return {
    text: normalizedChars.map(character => character.text).join(''),
    characters: normalizedChars,
    lines,
    offsets,
  };
}

export function decodePdfSymbolControlBytes(
  text: string,
  characters: readonly PdfiumCharacter[] | undefined,
  declarations: readonly { kind?: string; logicalRange: PdfOffsetRange }[] = [],
): { replacements: Map<number, string>; lines: Set<number>; controlOffsets: Set<number> } {
  const replacements = new Map<number, string>();
  const lines = new Set<number>();
  const controlOffsets = new Set<number>();
  if (!characters?.length) return { replacements, lines, controlOffsets };
  const actualTexts = declarations.filter(decl => decl.kind === 'ActualText');
  let actualIdx = 0;
  let offset = 0;
  let line = 1;
  let previousCr = false;
  for (const character of characters) {
    const start = offset;
    const end = start + character.text.length;
    offset = end;
    while (actualIdx < actualTexts.length && actualTexts[actualIdx]!.logicalRange[1] <= start) actualIdx++;
    const inActualText = actualIdx < actualTexts.length
      && actualTexts[actualIdx]!.logicalRange[0] <= start
      && actualTexts[actualIdx]!.logicalRange[1] >= end;
    if (!inActualText && !character.generated && character.text.length === 1 && character.fontName) {
      const code = character.text.charCodeAt(0);
      const isC1Control = code >= 0x80 && code <= 0x9f;
      const isUnmappedLegacyByte = Boolean(character.unicodeMapError) && code >= 0x20 && code <= 0xff;
      if (isC1Control || isUnmappedLegacyByte) {
        const table = symbolFontTable(withoutPdfFontSubset(character.fontName));
        const decoded = table?.bytes.get(code);
        if (decoded) {
          replacements.set(start, decoded);
          lines.add(line);
          if (isC1Control) controlOffsets.add(start);
        }
      }
    }
    for (const scalar of character.text) {
      if (scalar === '\r' || scalar === '\n' && !previousCr) line++;
      previousCr = scalar === '\r';
    }
  }
  return { replacements, lines, controlOffsets };
}

export function applyPdfSymbolControlReplacements(text: string, replacements: ReadonlyMap<number, string>): string {
  if (!replacements.size) return text;
  let result = '';
  let cursor = 0;
  for (const [offset, replacement] of replacements) {
    result += text.slice(cursor, offset) + replacement;
    cursor = offset + 1;
  }
  return result + text.slice(cursor);
}
