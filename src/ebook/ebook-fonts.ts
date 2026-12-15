import { createHash } from 'node:crypto';
import { DocumentError } from '../errors.js';
import { inspectFontBuffer, validateFontContainer, type FontEmbeddingPermission } from '../font/font-sfnt.js';

export const IDPF_FONT_OBFUSCATION = 'http://www.idpf.org/2008/embedding';
export const ADOBE_FONT_OBFUSCATION = 'http://ns.adobe.com/pdf/enc#RC';
export interface EpubFontObfuscation { href: string; algorithm: string }
export interface EpubFontResource {
  href: string; path: string; mimeType: string; originalPath: string;
  sourceSha256: string; sourceBytes: number; decodedSha256: string; decodedBytes: number; obfuscationAlgorithm: string;
  embeddingPermission?: FontEmbeddingPermission; fsType?: number; families?: string[];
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

function fontType(bytes: Buffer): { extension: string; mimeType: string; embeddingPermission?: FontEmbeddingPermission; fsType?: number; families?: string[] } {
  const container = validateFontContainer(bytes);
  if (!container || container.kind === 'ttc') corrupt('Invalid or unrecognized deobfuscated EPUB font data.');
  const face = container.kind === 'ttf' || container.kind === 'otf' ? inspectFontBuffer(bytes)[0] : undefined;
  return {
    extension: container.extension,
    mimeType: container.mimeType,
    ...(face && { embeddingPermission: face.embeddingPermission, fsType: face.fsType, ...(face.families.length && { families: face.families }) }),
  };
}

export function decodeEpubFont(source: Buffer, algorithm: string, metadata: Record<string, unknown>, maxBytes: number): {
  bytes: Buffer; extension: string; mimeType: string; embeddingPermission?: FontEmbeddingPermission; fsType?: number; families?: string[];
} {
  if (!Number.isSafeInteger(maxBytes) || maxBytes < 1 || source.length > maxBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'EPUB font exceeds its byte budget.', { backend: 'node-ebook-fonts' });
  const key = fontKey(algorithm, metadata), bytes = Buffer.from(source);
  for (let at = 0; at < Math.min(bytes.length, key.length); at++) bytes[at] = bytes[at]! ^ key.bytes[at % key.bytes.length]!;
  return { bytes, ...fontType(bytes) };
}

export function inspectEbookFontMetadata(bytes: Buffer): { embeddingPermission?: FontEmbeddingPermission; fsType?: number; families?: string[] } {
  const face = inspectFontBuffer(bytes)[0];
  return face ? { embeddingPermission: face.embeddingPermission, fsType: face.fsType, ...(face.families.length && { families: face.families }) } : {};
}
