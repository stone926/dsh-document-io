import iconv from 'iconv-lite';
import { DocumentError } from '../errors.js';

// Only traversed after the fatal decoder rejected the stream. A scalar may span MOBI records.
function invalidUtf8Offset(parts: readonly Uint8Array[]): number {
  let offset = 0, start = 0, remaining = 0, low = 0x80, high = 0xbf;
  for (const part of parts) for (const byte of part) {
    if (remaining) {
      if (byte < low || byte > high) return start;
      remaining--; low = 0x80; high = 0xbf;
    } else if (byte >= 0x80) {
      start = offset;
      if (byte < 0xc2 || byte > 0xf4) return start;
      remaining = byte < 0xe0 ? 1 : byte < 0xf0 ? 2 : 3;
      if (byte === 0xe0) low = 0xa0;
      if (byte === 0xed) high = 0x9f;
      if (byte === 0xf0) low = 0x90;
      if (byte === 0xf4) high = 0x8f;
    }
    offset++;
  }
  return remaining ? start : offset;
}

function invalidUtf16Offset(bytes: Uint8Array, littleEndian: boolean): number {
  const data = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let at = 0;
  while (at + 1 < bytes.length) {
    const unit = data.getUint16(at, littleEndian);
    if (unit >= 0xdc00 && unit <= 0xdfff) return at;
    if (unit >= 0xd800 && unit <= 0xdbff) {
      if (at + 3 >= bytes.length) return at;
      const next = data.getUint16(at + 2, littleEndian);
      if (next < 0xdc00 || next > 0xdfff) return at;
      at += 2;
    }
    at += 2;
  }
  return at;
}

export function ebookEncodingFailure(source: string, parts: readonly Uint8Array[], encoding = 'utf-8'): never {
  const offset = encoding === 'utf-8' ? invalidUtf8Offset(parts) : invalidUtf16Offset(parts[0]!, encoding === 'utf-16le');
  throw new DocumentError('DOCUMENT_CORRUPT', `Invalid ${encoding.toUpperCase()} in ${source} at byte ${offset}.`,
    { backend: 'node-ebook', source, encoding, byteOffset: offset });
}

export function sniffUnicodeEncoding(bytes: Uint8Array, allowXmlSniff = false): 'utf-8' | 'utf-16le' | 'utf-16be' {
  if (bytes[0] === 0xff && bytes[1] === 0xfe || allowXmlSniff && bytes[0] === 0x3c && bytes[1] === 0) return 'utf-16le';
  if (bytes[0] === 0xfe && bytes[1] === 0xff || allowXmlSniff && bytes[0] === 0 && bytes[1] === 0x3c) return 'utf-16be';
  return 'utf-8';
}

export function decodeEbookXml(bytes: Uint8Array, source: string): string {
  const encoding = sniffUnicodeEncoding(bytes, true);
  try {
    const text = new TextDecoder(encoding, { fatal: true }).decode(bytes);
    const declared = /^\s*<\?xml[^>]*encoding\s*=\s*['"]([^'"]+)/i.exec(text)?.[1]?.toLowerCase();
    if (declared && !['utf-8', 'utf8', 'utf-16', 'utf-16le', 'utf-16be', 'us-ascii'].includes(declared)) {
      throw new DocumentError('DOCUMENT_CORRUPT', `Unsupported EPUB XML encoding: ${declared}.`, { backend: 'node-ebook' });
    }
    if (declared) {
      const agrees = declared === 'us-ascii' ? encoding === 'utf-8' && !bytes.some(byte => byte > 0x7f)
        : declared === 'utf-16' ? encoding.startsWith('utf-16') : declared.replace(/^utf8$/, 'utf-8') === encoding;
      if (!agrees) {
        throw new DocumentError('DOCUMENT_CORRUPT', `EPUB text encoding declaration disagrees with the bytes in ${source}.`, { backend: 'node-ebook' });
      }
    }
    return text;
  } catch (error) {
    if (error instanceof DocumentError) throw error;
    ebookEncodingFailure(source, [bytes], encoding);
  }
}

export function decodeEpubPackageText(bytes: Uint8Array, backend = 'node-ebook-media'): string {
  try {
    return new TextDecoder(sniffUnicodeEncoding(bytes), { fatal: true }).decode(bytes);
  } catch {
    throw new DocumentError('DOCUMENT_CORRUPT', 'Invalid EPUB package text encoding.', { backend });
  }
}

const CSS_CHARSET_ALIASES: Readonly<Record<string, string>> = {
  'utf-8': 'utf-8',
  utf8: 'utf-8',
  'utf-16le': 'utf-16le',
  'utf-16be': 'utf-16be',
  'us-ascii': 'utf-8',
  ascii: 'utf-8',
  gbk: 'gb18030',
  gb2312: 'gb18030',
  'gb_2312-80': 'gb18030',
  gb18030: 'gb18030',
  big5: 'big5',
  'big5-hkscs': 'big5',
  shift_jis: 'shift_jis',
  'shift-jis': 'shift_jis',
  sjis: 'shift_jis',
  'x-sjis': 'shift_jis',
  'euc-jp': 'euc-jp',
  'euc-kr': 'euc-kr',
  'windows-1252': 'windows-1252',
  'iso-8859-1': 'windows-1252',
  latin1: 'windows-1252',
};

function cssDeclaredCharset(bytes: Uint8Array): string | undefined {
  // CSS Syntax Level 3 §3.2: byte-exact `@charset "<label>";` at byte 0 (after optional UTF-8 BOM).
  const start = bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf ? 3 : 0;
  const prefix = '@charset "';
  if (bytes.length < start + prefix.length + 3) return undefined;
  for (let i = 0; i < prefix.length; i++) {
    if (bytes[start + i] !== prefix.charCodeAt(i)) return undefined;
  }
  const labelStart = start + prefix.length;
  const maxEnd = Math.min(bytes.length - 2, labelStart + 64);
  for (let at = labelStart; at < maxEnd; at++) {
    const byte = bytes[at]!;
    if (byte === 0x22) {
      if (bytes[at + 1] !== 0x3b) return undefined;
      return Buffer.from(bytes.buffer, bytes.byteOffset + labelStart, at - labelStart).toString('ascii').toLowerCase();
    }
    if (byte < 0x20 || byte > 0x7e) return undefined;
  }
  return undefined;
}

export interface DecodedCss {
  text: string;
  encodingInvalid: boolean;
}

/**
 * Decode an EPUB/Kindle CSS stylesheet following CSS Syntax Level 3 §3.2:
 * 1. Unicode BOM (UTF-16LE / UTF-16BE / UTF-8)
 * 2. Byte-exact `@charset "<label>";` declaration (losslessly roundtrip-checked for legacy encodings)
 * 3. Strict UTF-8
 * 4. Replacement UTF-8 fallback with `encodingInvalid: true` so valid ASCII rules still apply while
 *    callers mark fonts uncertain and report `EBOOK_EXPORT_STYLESHEET_ENCODING_INVALID`.
 */
export function decodeEbookCss(bytes: Uint8Array): DecodedCss {
  const bomEncoding = bytes[0] === 0xff && bytes[1] === 0xfe ? 'utf-16le'
    : bytes[0] === 0xfe && bytes[1] === 0xff ? 'utf-16be' : undefined;
  if (bomEncoding) {
    try {
      return { text: new TextDecoder(bomEncoding, { fatal: true }).decode(bytes), encodingInvalid: false };
    } catch {
      return { text: new TextDecoder(bomEncoding, { fatal: false }).decode(bytes), encodingInvalid: true };
    }
  }
  const declared = cssDeclaredCharset(bytes);
  const canonical = declared ? CSS_CHARSET_ALIASES[declared] : undefined;
  if (canonical) {
    if (canonical === 'utf-8' || canonical === 'utf-16le' || canonical === 'utf-16be') {
      try {
        return { text: new TextDecoder(canonical, { fatal: true }).decode(bytes), encodingInvalid: false };
      } catch {
        return { text: new TextDecoder(canonical, { fatal: false }).decode(bytes), encodingInvalid: true };
      }
    }
    const raw = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const decoded = iconv.decode(raw, canonical);
    if (!decoded.includes('\ufffd') && iconv.encode(decoded, canonical).equals(raw)) {
      return { text: decoded, encodingInvalid: false };
    }
  }
  try {
    return { text: new TextDecoder('utf-8', { fatal: true }).decode(bytes), encodingInvalid: false };
  } catch {
    return { text: new TextDecoder('utf-8', { fatal: false }).decode(bytes), encodingInvalid: true };
  }
}
