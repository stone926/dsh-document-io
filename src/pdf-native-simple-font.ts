import { glyphNameToUnicode } from './font-pua.js';
import { PDFArray, PDFDict } from './pdf-native-declaration-library.js';
import { pdfInteger, pdfName, readObject, resolveObject } from './pdf-native-declaration-objects.js';
import { decodeSymbol, symbolFontTable, type SymbolFontTable } from './symbol-maps.js';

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
  const name = baseFont.replace(/^[A-Z]{6}\+/, ''), table = symbolFontTable(name);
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

export function simpleLockedMappingRejection(font: PdfSimpleFontEncoding, sourceCode: string, point: number,
  embedded: boolean): 'conflicting-simple-font-encoding' | 'unverified-simple-font-encoding' | undefined {
  const [decoded, proof] = decodeSymbol(font.table.name, point.toString(16));
  if (!decoded) return;
  const operand = Number.parseInt(sourceCode, 16);
  const { encoding } = font;
  if (encoding === 'unavailable') return 'unverified-simple-font-encoding';
  const name = encoding?.differences.get(operand);
  if (name) {
    if (name === proof.glyphName) return;
    const text = glyphNameToUnicode(name);
    if (text === undefined) return 'unverified-simple-font-encoding';
    if (text !== decoded) return 'conflicting-simple-font-encoding';
  } else if (encoding?.explicitBase) {
    return 'unverified-simple-font-encoding';
  } else if (font.base14 && !embedded && operand !== proof.mappedByte) {
    return 'conflicting-simple-font-encoding';
  }
}
