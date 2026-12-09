import { inflateSync } from 'node:zlib';
import { createHash } from 'node:crypto';
import { decodePDFRawStream, PDFArray, PDFDict, PDFHexString, PDFName, PDFNull, PDFNumber, PDFRawStream, PDFRef,
  PDFString, pdfDocEncodingDecode, type PDFContext, type PDFObject } from './pdf-native-declaration-library.js';
import { DocumentError, memoryFailure } from './errors.js';
import { PDF_CMAP_MAX_BYTES } from './pdf-native-cmap.js';
import type { PdfCMapDeclaration } from './pdf-native-cmap.js';
import { parseCmap, sfntTableBuffers } from './font-sfnt.js';
import { auditPdfToUnicodeCMap, hasPdfToUnicodeMappings } from './pdf-native-tounicode.js';
import { readPdfByteString, unusablePdfSource } from './pdf-native-declaration-lex.js';
import { readType1Encoding, type1GlyphText, type Type1Encoding, type Type1Glyph } from './pdf-native-type1-encoding.js';
import { PDFIUM_MAX_EMBEDDED_FONT_BYTES } from './pdfium-engine-font.js';
import { readPdfCidFont, type PdfCidFont } from './pdf-native-embedded-font.js';
import { readPdfSimpleFontEncoding, type PdfSimpleFontEncoding } from './pdf-native-simple-font.js';

export const exactName = (name: string) => PDFName.of(name.replaceAll('#', '#23'));
export const readObject = (dict: PDFDict, key: string) => dict.get(exactName(key), true);
export const resolveObject = (dict: PDFDict, key: string) => dict.context.lookup(readObject(dict, key));
export const pdfName = (value: PDFObject | undefined) => value instanceof PDFName
  ? Buffer.from(value.asBytes()).toString('latin1') : undefined;
export const pdfInteger = (value: PDFObject | undefined) => value instanceof PDFNumber && Number.isSafeInteger(value.asNumber())
  ? value.asNumber() : undefined;

export const maxDecodedPage = 64 * 1024 ** 2;
const maxTextBytes = 1024 * 1024;

export function preservePdfSourceFailure(error: unknown): void {
  const memory = memoryFailure(error);
  if (memory) throw memory;
  if (error instanceof Error && (error.name === 'AbortError' || error instanceof DocumentError && error.code === 'FS_ABORTED')) {
    throw error;
  }
}

const filters = new Map([
  ['Fl', 'FlateDecode'], ['FlateDecode', 'FlateDecode'],
  ['LZW', 'LZWDecode'], ['LZWDecode', 'LZWDecode'],
  ['AHx', 'ASCIIHexDecode'], ['ASCIIHexDecode', 'ASCIIHexDecode'],
  ['A85', 'ASCII85Decode'], ['ASCII85Decode', 'ASCII85Decode'],
  ['RL', 'RunLengthDecode'], ['RunLengthDecode', 'RunLengthDecode'],
]);

export function decodedDeclarationStream(stream: PDFRawStream, limit: number,
  predict?: (bytes: Uint8Array, params: PDFDict, predictor: number) => Uint8Array): Uint8Array {
  if (limit < 1 || stream.transform || readObject(stream.dict, 'F')) unusablePdfSource();
  const filterSource = readObject(stream.dict, 'Filter');
  const parameterSource = readObject(stream.dict, 'DecodeParms');
  const filter = stream.dict.context.lookup(filterSource);
  const params = stream.dict.context.lookup(parameterSource);
  if (filterSource !== undefined && filter === undefined || parameterSource !== undefined && params === undefined) unusablePdfSource();
  const stages = filter instanceof PDFArray ? filter.size() : filter === undefined || filter === PDFNull ? 0 : 1;
  if (stages > 8 || params instanceof PDFArray && params.size() !== stages ||
      stages > 1 && params !== undefined && params !== PDFNull && !(params instanceof PDFArray)) unusablePdfSource();
  let contents = stream.getContents();
  for (let i = 0; i < stages; i++) {
    const name = filters.get(pdfName(filter instanceof PDFArray ? filter.lookup(i) : filter) ?? '');
    const paramsAtStage = params instanceof PDFArray ? params.lookup(i) : params;
    if (!name || paramsAtStage !== undefined && paramsAtStage !== PDFNull && !(paramsAtStage instanceof PDFDict)) unusablePdfSource();
    const parameters = paramsAtStage instanceof PDFDict ? paramsAtStage : undefined;
    const prediction = parameters && readObject(parameters, 'Predictor');
    const predictor = prediction === undefined ? 1 : pdfInteger(stream.dict.context.lookup(prediction));
    if (predictor === undefined || predictor !== 1 && (!predict || name !== 'FlateDecode' && name !== 'LZWDecode')) unusablePdfSource();
    if (name === 'FlateDecode') {
      contents = inflateSync(contents, { maxOutputLength: limit });
    } else {
      contents = boundedFilteredBytes(stream, contents, name, parameters, limit);
    }
    if (predictor !== 1) contents = predict!(contents, parameters!, predictor);
  }
  if (contents.length > limit) unusablePdfSource();
  return contents;
}

function boundedFilteredBytes(source: PDFRawStream, contents: Uint8Array, filter: string, params: PDFDict | undefined, limit: number): Uint8Array {
  const dictionary = PDFDict.withContext(source.dict.context);
  dictionary.set(PDFName.of('Filter'), PDFName.of(filter));
  if (params) dictionary.set(PDFName.of('DecodeParms'), params);
  const decoder = decodePDFRawStream(PDFRawStream.of(dictionary, contents));
  for (let length = Math.min(4096, limit + 1); ; length = Math.min(length * 2, limit + 1)) {
    const bytes = decoder.peekBytes(length);
    if (bytes.length > limit) unusablePdfSource();
    if (bytes.length < length) return bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  }
}

const utf16 = new TextDecoder('utf-16be', { fatal: true, ignoreBOM: true });
const utf8 = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });

export function decodePdfActualText(bytes: Uint8Array): string | undefined {
  if (bytes.length > maxTextBytes || bytes[0] === 0xff && bytes[1] === 0xfe) return;
  try {
    let output = '';
    if (bytes[0] === 0xfe && bytes[1] === 0xff) {
      output = utf16.decode(bytes.subarray(2));
    } else if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
      output = utf8.decode(bytes.subarray(3));
    } else {
      for (let offset = 0; offset < bytes.length; offset += 4096) {
        output += pdfDocEncodingDecode(bytes.subarray(offset, offset + 4096));
      }
    }
    if (!/[\u0000\u001b\ufffd]/u.test(output)) return output;
  } catch (error) {
    preservePdfSourceFailure(error);
  }
}

export function readPdfActualText(value: PDFObject | undefined): string | undefined {
  if (!(value instanceof PDFString || value instanceof PDFHexString)) return;
  const raw = value.asString();
  if (raw.length > maxTextBytes * 4) return;
  const enclosing = value instanceof PDFString ? `(${raw})` : `<${raw}>`;
  return decodePdfActualText(readPdfByteString(Buffer.from(enclosing, 'latin1'), 0)!.bytes);
}

export type PdfFontTrustReason = 'symbolic-custom-differences' | 'corrupt-tounicode' | 'symbolic-unmapped-truetype' | 'cid-identity-unmapped';

export interface PdfFontTrustIssue {
  fontId: string;
  baseFont?: string;
  reason: PdfFontTrustReason;
}

export interface PdfDeclarationFont {
  id: string;
  subtype?: string;
  baseFont?: string;
  encoding?: PdfCMapDeclaration;
  toUnicode?: PdfCMapDeclaration;
  toUnicodeId?: string;
  type1?: Type1Encoding;
  cidFont?: PdfCidFont;
  simpleEncoding?: PdfSimpleFontEncoding;
  unverifiedEncoding?: PdfFontTrustReason;
}

const ASCII_PUNCT_GLYPHS = new Set([
  'exclam', 'quotedbl', 'numbersign', 'dollar', 'percent', 'ampersand', 'quoteright', 'quotesingle',
  'parenleft', 'parenright', 'asterisk', 'plus', 'comma', 'hyphen', 'period', 'slash', 'colon',
  'semicolon', 'less', 'equal', 'greater', 'question', 'at', 'bracketleft', 'backslash', 'bracketright',
  'asciicircum', 'underscore', 'grave', 'braceleft', 'bar', 'braceright', 'asciitilde',
]);

function isSymbolicCustomDifferences(font: PDFDict): boolean {
  const descriptor = resolveObject(font, 'FontDescriptor');
  if (!(descriptor instanceof PDFDict)) return false;
  const flags = pdfInteger(resolveObject(descriptor, 'Flags'));
  if (flags === undefined || !(flags & 4) || (flags & 32)) return false;
  const encoding = resolveObject(font, 'Encoding');
  if (!(encoding instanceof PDFDict) || readObject(encoding, 'BaseEncoding') !== undefined) return false;
  const differences = resolveObject(encoding, 'Differences');
  if (!(differences instanceof PDFArray) || differences.size() < 16) return false;
  let asciiPunct = 0;
  const limit = Math.min(differences.size(), 512);
  for (let i = 0; i < limit; i++) {
    const name = pdfName(differences.lookup(i));
    if (name && ASCII_PUNCT_GLYPHS.has(name)) asciiPunct++;
  }
  return asciiPunct >= 8;
}

const TAG_CMAP = 0x636d6170;

function isUnmappedSymbolicTrueType(
  font: PDFDict,
  readFontBytes: (stream: PDFRawStream) => Uint8Array | undefined,
): boolean {
  if (readObject(font, 'Encoding') !== undefined) return false;
  const descriptor = resolveObject(font, 'FontDescriptor');
  if (!(descriptor instanceof PDFDict)) return false;
  const flags = pdfInteger(resolveObject(descriptor, 'Flags'));
  if (flags === undefined || !(flags & 4) || (flags & 32)) return false;
  const fontFile = resolveObject(descriptor, 'FontFile2');
  if (!(fontFile instanceof PDFRawStream)) return true;
  const bytes = readFontBytes(fontFile);
  if (!bytes) return true;
  const cmapTable = sfntTableBuffers(Buffer.from(bytes), 0).get(TAG_CMAP);
  const cmap = cmapTable ? parseCmap(cmapTable) : undefined;
  return !cmap?.hasUnicode;
}

function isUnmappedIdentityCidFont(
  font: PDFDict,
  encoding: PdfCMapDeclaration | undefined,
  readFontBytes: (stream: PDFRawStream) => Uint8Array | undefined,
): boolean {
  if (!encoding || !('name' in encoding) || (encoding.name !== 'Identity-H' && encoding.name !== 'Identity-V')) return false;
  const descendants = resolveObject(font, 'DescendantFonts');
  if (!(descendants instanceof PDFArray) || descendants.size() !== 1) return false;
  const descendant = descendants.lookup(0);
  if (!(descendant instanceof PDFDict)) return false;
  const descendantSubtype = pdfName(resolveObject(descendant, 'Subtype'));
  if (descendantSubtype !== 'CIDFontType0' && descendantSubtype !== 'CIDFontType2') return false;
  const info = resolveObject(descendant, 'CIDSystemInfo');
  const ordering = info instanceof PDFDict ? readPdfActualText(resolveObject(info, 'Ordering')) : undefined;
  if (ordering && !/^(?:Identity|UCS)$/i.test(ordering)) return false;
  if (descendantSubtype === 'CIDFontType0') return true;
  const descriptor = resolveObject(descendant, 'FontDescriptor');
  if (!(descriptor instanceof PDFDict)) return true;
  const fontFile = resolveObject(descriptor, 'FontFile2');
  if (!(fontFile instanceof PDFRawStream)) return true;
  const bytes = readFontBytes(fontFile);
  if (!bytes) return true;
  const cmapTable = sfntTableBuffers(Buffer.from(bytes), 0).get(TAG_CMAP);
  const cmap = cmapTable ? parseCmap(cmapTable) : undefined;
  return !cmap?.hasUnicode;
}

export class PdfDeclarationFonts {
  private readonly fonts = new Map<string, PdfDeclarationFont>();
  private readonly cmaps = new WeakMap<PDFRawStream, PdfCMapDeclaration>();
  private readonly fontBytes = new WeakMap<PDFRawStream, Uint8Array | null>();
  private remaining = 32 * 1024 ** 2;
  private remainingFontBytes = 16 * 1024 ** 2;

  read(context: PDFContext, raw: PDFObject | undefined, identity: string): PdfDeclarationFont | undefined {
    const font = context.lookup(raw);
    if (!(font instanceof PDFDict)) return;
    const id = raw instanceof PDFRef ? raw.toString() : identity;
    const previous = this.fonts.get(id);
    if (previous) return previous;
    const toUnicode = readObject(font, 'ToUnicode');
    const subtype = pdfName(resolveObject(font, 'Subtype')), baseFont = pdfName(resolveObject(font, 'BaseFont'));
    const toUnicodeCMap = this.readCMap(font, 'ToUnicode');
    const encoding = this.readCMap(font, 'Encoding');
    const simpleEncoding = (subtype === 'Type1' || subtype === 'MMType1' || subtype === 'TrueType') && baseFont
      ? readPdfSimpleFontEncoding(font, baseFont, subtype) : undefined;
    const unverifiedEncoding: PdfFontTrustReason | undefined = toUnicodeCMap && hasPdfToUnicodeMappings(toUnicodeCMap)
      ? auditPdfToUnicodeCMap(toUnicodeCMap)
      : (subtype === 'Type1' || subtype === 'MMType1' || subtype === 'TrueType') && isSymbolicCustomDifferences(font)
        ? 'symbolic-custom-differences'
        : subtype === 'TrueType' && !simpleEncoding && isUnmappedSymbolicTrueType(font, stream => this.readFontBytes(stream))
          ? 'symbolic-unmapped-truetype'
          : subtype === 'Type0' && isUnmappedIdentityCidFont(font, encoding, stream => this.readFontBytes(stream))
            ? 'cid-identity-unmapped'
            : undefined;
    const result: PdfDeclarationFont = { id, subtype, baseFont, encoding, toUnicode: toUnicodeCMap,
      toUnicodeId: toUnicode instanceof PDFRef ? toUnicode.toString() : toUnicode === undefined ? undefined : `${id}/ToUnicode`,
      type1: subtype === 'Type1' && baseFont && !readObject(font, 'Encoding') ? this.type1Encoding(font, baseFont) : undefined,
      cidFont: subtype === 'Type0' && baseFont ? readPdfCidFont(font, id, encoding, (stream, limit) => this.readFontBytes(stream, limit)) : undefined,
      simpleEncoding,
      ...(unverifiedEncoding ? { unverifiedEncoding } : {}) };
    this.fonts.set(id, result);
    return result;
  }

  private readFontBytes(stream: PDFRawStream, limit = PDFIUM_MAX_EMBEDDED_FONT_BYTES): Uint8Array | undefined {
    if (!this.fontBytes.has(stream)) {
      let bytes: Uint8Array | undefined;
      try {
        bytes = decodedDeclarationStream(stream, Math.min(limit, this.remainingFontBytes));
        this.remainingFontBytes -= bytes.length;
      } catch (error) {
        preservePdfSourceFailure(error);
      }
      this.fontBytes.set(stream, bytes ?? null);
    }
    const bytes = this.fontBytes.get(stream);
    if (bytes && bytes.length <= limit) return bytes;
  }

  private type1Encoding(font: PDFDict, name: string): Type1Encoding | undefined {
    const descriptor = resolveObject(font, 'FontDescriptor');
    if (!(descriptor instanceof PDFDict) || pdfName(resolveObject(descriptor, 'FontName')) !== name) return;
    const flags = pdfInteger(resolveObject(descriptor, 'Flags'));
    if (flags === undefined || !(flags & 4) || (flags & 32)) return;
    const charSet = new Set(readPdfActualText(resolveObject(descriptor, 'CharSet'))?.split(/[/\s]+/).filter(type1GlyphText));
    if (!charSet.size) return;
    const file = readObject(descriptor, 'FontFile'), stream = descriptor.context.lookup(file);
    if (!(file instanceof PDFRef) || !(stream instanceof PDFRawStream) || readObject(descriptor, 'FontFile2') || readObject(descriptor, 'FontFile3')) return;
    const headerSize = pdfInteger(resolveObject(stream.dict, 'Length1'));
    if (!headerSize || headerSize < 0 || headerSize > 64 * 1024) return;
    let cached: { glyphs: ReadonlyMap<number, Type1Glyph>; sha256: string } | null | undefined;
    const program = () => {
      if (cached === undefined) {
        cached = null;
        const bytes = this.readFontBytes(stream);
        if (bytes && headerSize < bytes.length) {
          const glyphs = readType1Encoding(bytes.subarray(0, headerSize), name, charSet);
          if (glyphs) cached = { glyphs, sha256: createHash('sha256').update(bytes).digest('hex') };
        }
      }
      return cached ?? undefined;
    };
    return { programId: file.toString(), program };
  }

  private readCMap(font: PDFDict, key: string): PdfCMapDeclaration | undefined {
    const raw = readObject(font, key);
    if (raw === undefined) return;
    const object = font.context.lookup(raw);
    if (object instanceof PDFName) return { name: pdfName(object)! };
    if (!(object instanceof PDFRawStream)) return { unsupported: true };
    const cached = this.cmaps.get(object);
    if (cached) return cached;
    let result: PdfCMapDeclaration = { unsupported: true };
    try {
      const inherited = readObject(object.dict, 'UseCMap');
      const useCMap = pdfName(object.dict.context.lookup(inherited));
      if (inherited === undefined || useCMap) {
        const stream = decodedDeclarationStream(object, Math.min(this.remaining, PDF_CMAP_MAX_BYTES));
        this.remaining -= stream.length;
        result = { stream, useCMap };
      }
    } catch (error) {
      preservePdfSourceFailure(error);
    }
    this.cmaps.set(object, result);
    return result;
  }
}
