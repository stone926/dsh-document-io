import type { EbookArchive } from './ebook-archive.js';
import type { EbookImageManifest } from './ebook-images.js';
import { matchesMediaContainer, mediaPath as mediaRoute, type MediaPart } from '../image/media-containers.js';
import { posix } from 'node:path';
import { DEFAULT_CONFIG, positiveConfigValue } from '../config.js';
import { DocumentError } from '../errors.js';
import { prepareEbookMetadataXml } from './ebook-xml.js';
import type { DocumentConfig } from '../service-types.js';

export interface EbookMediaType { extension: string; mimeType: string }
export interface EpubMediaDeclaration { href: string; mimeType: string }
const mediaTypes: Record<string, EbookMediaType> = {
  'audio/mpeg': { extension: 'mp3', mimeType: 'audio/mpeg' }, 'audio/mp3': { extension: 'mp3', mimeType: 'audio/mpeg' },
  'video/mp4': { extension: 'mp4', mimeType: 'video/mp4' }, 'audio/mp4': { extension: 'm4a', mimeType: 'audio/mp4' }, 'audio/x-m4a': { extension: 'm4a', mimeType: 'audio/mp4' },
  'audio/ogg': { extension: 'ogg', mimeType: 'audio/ogg' }, 'video/ogg': { extension: 'ogv', mimeType: 'video/ogg' },
  'audio/webm': { extension: 'webm', mimeType: 'audio/webm' }, 'video/webm': { extension: 'webm', mimeType: 'video/webm' },
  'audio/wav': { extension: 'wav', mimeType: 'audio/wav' }, 'audio/x-wav': { extension: 'wav', mimeType: 'audio/wav' }, 'audio/vnd.wave': { extension: 'wav', mimeType: 'audio/wav' },
};
function corrupt(message: string): never { throw new DocumentError('DOCUMENT_CORRUPT', message, { backend: 'node-ebook-media' }); }
function budget(message: string): never { throw new DocumentError('DOCUMENT_TOO_LARGE', message, { backend: 'node-ebook-media' }); }
const trimAscii = (value: string) => value.replace(/^[\t\n\f\r ]+|[\t\n\f\r ]+$/g, '');
export function declaredEbookMediaType(mimeType: string): EbookMediaType | undefined { const key = trimAscii(mimeType).toLowerCase(); return Object.hasOwn(mediaTypes, key) ? mediaTypes[key] : undefined; }
export function ebookMediaByteBudget(config: Pick<DocumentConfig, 'maxInputBytes' | 'maxArtifactBytes'>): number {
  return Math.min(
    positiveConfigValue(config.maxInputBytes, DEFAULT_CONFIG.maxInputBytes),
    positiveConfigValue(config.maxArtifactBytes, DEFAULT_CONFIG.maxArtifactBytes),
  );
}

export function ebookMediaType(bytes: Uint8Array, declaredMime: string): EbookMediaType | undefined {
  const type = declaredEbookMediaType(declaredMime); if (!type) return;
  return matchesMediaContainer(bytes, type.extension) ? type : undefined;
}

function entities(value: string): string {
  return value.replace(/&([^;\s]+);/g, (_all, entity: string) => {
    const named: Record<string, string> = { amp: '&', lt: '<', gt: '>', apos: "'", quot: '"' };
    if (Object.hasOwn(named, entity)) return named[entity]!;
    const code = /^#x[\da-f]+$/i.test(entity) ? Number.parseInt(entity.slice(2), 16) : /^#\d+$/.test(entity) ? Number(entity.slice(1)) : NaN;
    if (!Number.isInteger(code) || code < 1 || code > 0x10ffff || code >= 0xd800 && code <= 0xdfff) corrupt('Invalid EPUB media manifest entity.');
    return String.fromCodePoint(code);
  });
}
function mediaPath(base: string, reference: string): string {
  const value = trimAscii(reference);
  if (!value || /^[a-z][a-z\d+.-]*:|^[\/\\]/i.test(value) || value.includes('\\')) corrupt('External or unsafe EPUB media manifest reference.');
  let decoded: string;
  try { decoded = decodeURIComponent(value.split(/[?#]/)[0]!); } catch { return corrupt('Invalid EPUB media URI encoding.'); }
  if (!decoded || /^[a-z][a-z\d+.-]*:|^[\/\\]/i.test(decoded) || /[\\\u0000-\u001f\u007f]/u.test(decoded)) corrupt('Unsafe EPUB media manifest reference.');
  const path = posix.normalize(posix.join(posix.dirname(base), decoded));
  if (path === '..' || path.startsWith('../')) corrupt('EPUB media manifest reference escapes the archive.');
  return path;
}

export function epubMediaDeclarations(source: string, packagePath: string, maxBytes: number, maxEntries = 20_000): EpubMediaDeclaration[] {
  if (Buffer.byteLength(source) > maxBytes) budget('EPUB media manifest exceeds its byte budget.');
  const text = prepareEbookMetadataXml(source), stack: string[] = [], result: EpubMediaDeclaration[] = []; let at = 0, tokens = 0;
  while (at < text.length) {
    const start = text.indexOf('<', at); if (start < 0) break;
    let terminator: string | undefined;
    if (text.startsWith('<!--', start)) terminator = '-->';
    else if (text.startsWith('<?', start)) terminator = '?>';
    else if (text.startsWith('<![CDATA[', start)) terminator = ']]>';
    if (terminator) { const end = text.indexOf(terminator, start + 2); if (end < 0) corrupt('Unterminated EPUB media manifest XML.'); at = end + terminator.length; continue; }
    let end = start + 1, quote = '';
    for (; end < text.length; end++) { const char = text[end]!; if (quote) { if (char === quote) quote = ''; } else if (char === '"' || char === "'") quote = char; else if (char === '>') break; }
    if (end === text.length) corrupt('Unterminated EPUB media manifest tag.');
    if (++tokens > 1_000_000) budget('EPUB media manifest token count exceeds its budget.');
    const tag = text.slice(start, end + 1); at = end + 1;
    if (tag.startsWith('</')) { const name = /^<\/([\w:.-]+)\s*>$/.exec(tag)?.[1]; if (!name || stack.pop() !== name) corrupt('Mismatched EPUB media manifest element.'); continue; }
    const match = /^<([\w:.-]+)([\s\S]*?)(\/?)>$/.exec(tag); if (!match) corrupt('Malformed EPUB media manifest element.');
    const attributes: Record<string, string> = Object.create(null), body = match[2]!, attribute = /\s+([\w:.-]+)\s*=\s*(?:"([^"<]*)"|'([^'<]*)')/g; let consumed = 0;
    for (const item of body.matchAll(attribute)) { if (item.index !== consumed || Object.hasOwn(attributes, item[1]!)) corrupt('Malformed EPUB media manifest attributes.'); consumed += item[0].length; attributes[item[1]!] = entities(item[2] ?? item[3] ?? ''); }
    if (body.slice(consumed).trim()) corrupt('Malformed EPUB media manifest attributes.');
    if (match[1]!.split(':').pop() === 'item' && stack.at(-1)?.split(':').pop() === 'manifest' && declaredEbookMediaType(attributes['media-type'] ?? '')) {
      if (!attributes.href) corrupt('EPUB media manifest href is absent.');
      if (result.length >= maxEntries) budget('EPUB media resource count exceeds its budget.');
      result.push({ href: mediaPath(packagePath, attributes.href), mimeType: attributes['media-type']! });
    }
    if (!match[3]) { stack.push(match[1]!); if (stack.length > 512) budget('EPUB media manifest depth exceeds its budget.'); }
  }
  if (stack.length) corrupt('Incomplete EPUB media manifest XML.');
  return result;
}

export function decodeEpubPackageText(bytes: Uint8Array): string {
  try { return new TextDecoder(bytes[0] === 0xff && bytes[1] === 0xfe ? 'utf-16le' : bytes[0] === 0xfe && bytes[1] === 0xff ? 'utf-16be' : 'utf-8', { fatal: true }).decode(bytes); }
  catch { return corrupt('Invalid EPUB package text encoding.'); }
}

// Bind a single ordered source per occurrence. Aliases of one physical member
// retain the same ordinal, while identical files in two parts stay distinct.
export function epubMediaCatalog(archive: EbookArchive, manifest: EbookImageManifest) {
  const allowed = new Map<string, MediaPart>();
  for (const resource of manifest.resources ?? []) {
    const type = declaredEbookMediaType(resource.mimeType);
    const entry = type && archive.byName.get(resource.href);
    if (!entry || !type || !resource.sourceSha256 || !resource.sourceBytes || entry.size !== resource.sourceBytes) continue;
    allowed.set(resource.href, { part: entry.name, bytes: entry.size, sha256: resource.sourceSha256,
      extension: type.extension, kind: type.mimeType.startsWith('audio/') ? 'audio' : 'video' });
  }
  const items: MediaPart[] = [];
  const routes = new Map<string, string>();
  return {
    items,
    bind(base: string, sources: readonly string[], kind: MediaPart['kind']) {
      for (const reference of sources) {
        let path: string;
        try { path = mediaPath(base, reference); }
        catch (error) {
          if (error instanceof DocumentError && error.code === 'DOCUMENT_CORRUPT') continue;
          throw error;
        }
        const item = allowed.get(path);
        if (item?.kind !== kind) continue;
        let route = routes.get(item.part);
        if (!route) {
          route = mediaRoute(item, items.push(item));
          routes.set(item.part, route);
        }
        return route;
      }
    },
  };
}
export type EpubMediaCatalog = ReturnType<typeof epubMediaCatalog>;
