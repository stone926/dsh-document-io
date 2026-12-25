import type { EbookArchive } from './ebook-archive.js';
import type { EbookImageManifest } from './ebook-images.js';
import { matchesMediaContainer, mediaPath as mediaRoute, type MediaPart } from '../image/media-containers.js';
import { DEFAULT_CONFIG, positiveConfigValue } from '../config.js';
import { DocumentError } from '../errors.js';
import { requireEpubArchivePath } from './ebook-paths.js';
import { decodeEpubPackageText } from './ebook-text-encoding.js';
import { parseEbookXml, xmlChildren, xmlDescendants } from './ebook-xml.js';
import type { DocumentConfig } from '../service-types.js';

export { decodeEpubPackageText } from './ebook-text-encoding.js';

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

function mediaPath(base: string, reference: string): string {
  return requireEpubArchivePath(base, reference, { trim: true, rejectControls: true }, 'node-ebook-media');
}

export function epubMediaDeclarations(source: string, packagePath: string, maxBytes: number, maxEntries = 20_000): EpubMediaDeclaration[] {
  const root = parseEbookXml(source, { xml: maxBytes, objects: 1_000_000, depth: 512 }, 'node-ebook-media');
  const result: EpubMediaDeclaration[] = [];
  for (const manifest of xmlDescendants(root, 'manifest')) {
    for (const item of xmlChildren(manifest, 'item')) {
      if (!declaredEbookMediaType(item.attrs['media-type'] ?? '')) continue;
      if (!item.attrs.href) corrupt('EPUB media manifest href is absent.');
      if (result.length >= maxEntries) budget('EPUB media resource count exceeds its budget.');
      result.push({ href: mediaPath(packagePath, item.attrs.href), mimeType: item.attrs['media-type']! });
    }
  }
  return result;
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
