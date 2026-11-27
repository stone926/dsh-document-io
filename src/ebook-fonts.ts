import { createHash } from 'node:crypto';
import { DocumentError } from './errors.js';

export const IDPF_FONT_OBFUSCATION = 'http://www.idpf.org/2008/embedding';
export const ADOBE_FONT_OBFUSCATION = 'http://ns.adobe.com/pdf/enc#RC';
export interface EpubFontObfuscation { href: string; algorithm: string }
export interface EpubFontResource {
  href: string; path: string; mimeType: string; originalPath: string;
  sourceSha256: string; sourceBytes: number; decodedSha256: string; decodedBytes: number; obfuscationAlgorithm: string;
}
function corrupt(message: string): never { throw new DocumentError('DOCUMENT_CORRUPT', message, { backend: 'node-ebook-fonts' }); }
function encrypted(): never { throw new DocumentError('DOCUMENT_ENCRYPTED', 'EPUB encrypted content is unsupported.', { backend: 'node-ebook-fonts' }); }

export function epubFontObfuscation(metadata: Record<string, unknown>, maxEntries = 20_000): EpubFontObfuscation[] {
  const declarations = metadata.fontObfuscation;
  if (declarations === undefined) return [];
  if (!Array.isArray(declarations)) corrupt('Invalid EPUB font obfuscation metadata.');
  if (declarations.length > maxEntries) throw new DocumentError('DOCUMENT_TOO_LARGE', 'EPUB font declaration count exceeds its budget.');
  return declarations.map(value => {
    if (!value || typeof value !== 'object' || typeof value.href !== 'string' || typeof value.algorithm !== 'string') corrupt('Invalid EPUB font obfuscation metadata.');
    if (![IDPF_FONT_OBFUSCATION, ADOBE_FONT_OBFUSCATION].includes(value.algorithm)) encrypted();
    if (!value.href || /[\\\u0000-\u001f\u007f]/u.test(value.href) || value.href.startsWith('/') || /^[a-z][a-z\d+.-]*:/i.test(value.href)
        || value.href.split('/').some((part: string) => part === '.' || part === '..' || !part)) corrupt('Unsafe EPUB obfuscated font reference.');
    return { href: value.href, algorithm: value.algorithm };
  });
}

function fontKey(algorithm: string, metadata: Record<string, unknown>) {
  if (algorithm === IDPF_FONT_OBFUSCATION) {
    if (typeof metadata.uniqueIdentifier !== 'string') corrupt('EPUB IDPF font obfuscation has no unique identifier.');
    const identifier = metadata.uniqueIdentifier.replace(/[\u0020\u0009\u000d\u000a]/g, '');
    if (!identifier) corrupt('EPUB IDPF font obfuscation has an empty unique identifier.');
    return { bytes: createHash('sha1').update(identifier, 'utf8').digest(), length: 1040 };
  }
  if (algorithm === ADOBE_FONT_OBFUSCATION) {
    const value = typeof metadata.adobeFontIdentifier === 'string' ? metadata.adobeFontIdentifier.trim() : '';
    if (!/^urn:uuid:[\da-f]{8}-[\da-f]{4}-[\da-f]{4}-[\da-f]{4}-[\da-f]{12}$/i.test(value)) corrupt('EPUB Adobe font obfuscation has no valid UUID URN identifier.');
    return { bytes: Buffer.from(value.slice(9).replaceAll('-', ''), 'hex'), length: 1024 };
  }
  return encrypted();
}

function fontType(bytes: Buffer): { extension: string; mimeType: string } {
  if (bytes.length < 12) corrupt('Truncated deobfuscated EPUB font.');
  const magic = bytes.toString('ascii', 0, 4);
  if (magic === 'wOFF' || magic === 'wOF2') {
    const header = magic === 'wOFF' ? 44 : 48;
    if (bytes.length < header) corrupt('Truncated deobfuscated EPUB WOFF header.');
    const tables = bytes.readUInt16BE(12);
    if (bytes.readUInt32BE(8) !== bytes.length || !tables || bytes.readUInt16BE(14) || !bytes.readUInt32BE(16)) corrupt('Invalid deobfuscated EPUB WOFF header.');
    if (magic === 'wOFF') {
      const directoryEnd = header + tables * 20;
      if (directoryEnd > bytes.length) corrupt('Invalid deobfuscated EPUB WOFF directory.');
      for (let i = 0; i < tables; i++) {
        const at = header + i * 20, offset = bytes.readUInt32BE(at + 4), length = bytes.readUInt32BE(at + 8), original = bytes.readUInt32BE(at + 12);
        if (length > original || offset + length > bytes.length || length && offset < directoryEnd) corrupt('Deobfuscated EPUB WOFF table exceeds font data.');
      }
    } else if (bytes.readUInt32BE(20) > bytes.length - header) corrupt('Deobfuscated EPUB WOFF2 compressed data exceeds font data.');
    return { extension: magic === 'wOFF' ? 'woff' : 'woff2', mimeType: magic === 'wOFF' ? 'font/woff' : 'font/woff2' };
  }
  if (bytes.readUInt32BE(0) !== 0x00010000 && !['OTTO', 'true'].includes(magic)) corrupt('Unrecognized deobfuscated EPUB font data.');
  const tables = bytes.readUInt16BE(4), directoryEnd = 12 + tables * 16;
  if (!tables || directoryEnd > bytes.length) corrupt('Invalid deobfuscated EPUB font table directory.');
  for (let i = 0; i < tables; i++) {
    const at = 12 + i * 16, offset = bytes.readUInt32BE(at + 8), length = bytes.readUInt32BE(at + 12);
    if (offset + length > bytes.length || length && offset < directoryEnd) corrupt('Deobfuscated EPUB font table exceeds font data.');
  }
  return { extension: magic === 'OTTO' ? 'otf' : 'ttf', mimeType: magic === 'OTTO' ? 'font/otf' : 'font/ttf' };
}

export function decodeEpubFont(source: Buffer, algorithm: string, metadata: Record<string, unknown>, maxBytes: number): { bytes: Buffer; extension: string; mimeType: string } {
  if (!Number.isSafeInteger(maxBytes) || maxBytes < 1 || source.length > maxBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'EPUB font exceeds its byte budget.', { backend: 'node-ebook-fonts' });
  const key = fontKey(algorithm, metadata), bytes = Buffer.from(source);
  for (let at = 0; at < Math.min(bytes.length, key.length); at++) bytes[at] = bytes[at]! ^ key.bytes[at % key.bytes.length]!;
  return { bytes, ...fontType(bytes) };
}
