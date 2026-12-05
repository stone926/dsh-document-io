import { glyphNameToUnicode } from './font-pua.js';
import { PDFArray, PDFDict } from './pdf-native-declaration-library.js';
import { pdfInteger, pdfName, readObject, resolveObject } from './pdf-native-declaration-objects.js';
import { symbolFontTable, type SymbolFontTable } from './symbol-maps.js';
import { withoutPdfFontSubset } from './pdfium-engine-font.js';

type Encoding = { differences: ReadonlyMap<number, string>; explicitBase: boolean } | 'unavailable';
export interface PdfSimpleFontEncoding {
  table: SymbolFontTable;
  base14: boolean;
  encoding?: Encoding;
}

function readDifferences(encoding: PDFDict): ReadonlyMap<number, string> | undefined {
  const names = new Map<number, string>();
  if (readObject(encoding, 'Differences') === undefined) return names;
  const array = resolveObject(encoding, 'Differences');
  if (!(array instanceof PDFArray) || array.size() > 512) return;
  let code = -1, needsGlyph = false;
  for (let index = 0; index < array.size(); index++) {
    const item = array.lookup(index), next = pdfInteger(item);
    if (next !== undefined) {
      if (next < 0 || next > 255 || needsGlyph) return;
      code = next;
      needsGlyph = true;
    } else {
      const name = pdfName(item);
      if (code < 0 || code > 255 || !name || names.has(code)) return;
      names.set(code++, name);
      needsGlyph = false;
    }
  }
  if (!needsGlyph) return names;
}

export function readPdfSimpleFontEncoding(font: PDFDict, baseFont: string, subtype: string): PdfSimpleFontEncoding | undefined {
  const name = withoutPdfFontSubset(baseFont), table = symbolFontTable(name);
  if (!table) return;
  const base14 = subtype === 'Type1' && (name === 'Symbol' || name === 'ZapfDingbats');
  const original = readObject(font, 'Encoding');
  if (original === undefined) return { table, base14 };
  const encoding = font.context.lookup(original);
  const differences = encoding instanceof PDFDict && readDifferences(encoding);
  return { table, base14, encoding: differences && encoding instanceof PDFDict
    ? { differences, explicitBase: readObject(encoding, 'BaseEncoding') !== undefined } : 'unavailable' };
}

export const requiresSimpleFontCheck = (font: PdfSimpleFontEncoding, embedded: boolean) => font.encoding !== undefined || font.base14 && !embedded;

export function simplePdfGlyphName(table: SymbolFontTable, name: unknown): string | undefined {
  const unicode = glyphNameToUnicode(name);
  if (unicode !== undefined) return unicode;
  for (const [byte, glyphName] of table.technicalGlyphNames) {
    if (name === glyphName) return table.bytes.get(byte);
  }
}

export function simplePdfGlyph(font: PdfSimpleFontEncoding, sourceCode: string, embedded: boolean):
  { byte: number } | { name: string; text: string } | { reason: 'embedded-font-notdef' | 'unverified-simple-font-encoding' } | undefined {
  if (!/^[0-9A-F]{2}$/.test(sourceCode)) return;
  const byte = Number.parseInt(sourceCode, 16);
  const { encoding } = font;
  if (encoding === 'unavailable') return { reason: 'unverified-simple-font-encoding' };
  const name = encoding?.differences.get(byte);
  if (name) {
    if (name === '.notdef') return { reason: 'embedded-font-notdef' };
    const text = simplePdfGlyphName(font.table, name);
    return text === undefined ? { reason: 'unverified-simple-font-encoding' } : { name, text };
  }
  if (encoding?.explicitBase) return { reason: 'unverified-simple-font-encoding' };
  if (font.base14 && !embedded) return font.table.bytes.has(byte) ? { byte } : { reason: 'unverified-simple-font-encoding' };
}
