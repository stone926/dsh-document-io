import { DEFAULT_CONFIG, positiveConfigValue } from '../config.js';
import { createHash } from 'node:crypto';
import { writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { EbookArchive } from './ebook-archive.js';
import type { EbookImageManifest } from './ebook-images.js';
import type { DocumentConfig } from '../service-types.js';
import { DocumentError } from '../errors.js';
import { decodeEpubFont, epubFontObfuscation, inspectEbookFontMetadata, type EpubFontResource } from './ebook-fonts.js';
import { declaredEbookMediaType, decodeEpubPackageText, ebookMediaByteBudget, ebookMediaType, epubMediaDeclarations } from './ebook-media.js';

export async function extractEbookPackage(archive: EbookArchive, outputDir: string, manifest: EbookImageManifest, config: DocumentConfig, metadata: Record<string, unknown> = {}) {
  const seen = new Set(manifest.files.map(file => file.path));
  manifest.resources ??= [];
  const { entries, byName: entryMap } = archive;
  manifest.packageEntries = [...entryMap.keys()];
  const media = new Map<string, { mimeType: string; hrefs: Set<string> }>();
  if (typeof metadata.packagePath === 'string') {
    const packageEntry = entryMap.get(metadata.packagePath);
    if (!packageEntry) throw new DocumentError('DOCUMENT_CORRUPT', 'Selected EPUB media package is absent.');
    const maxPackageBytes = positiveConfigValue(config.maxUncompressedBytes, DEFAULT_CONFIG.maxUncompressedBytes);
    const source = decodeEpubPackageText(archive.read(packageEntry, maxPackageBytes));
    for (const declaration of epubMediaDeclarations(source, metadata.packagePath, maxPackageBytes, config.maxArchiveEntries)) {
      const entry = entryMap.get(declaration.href);
      if (!entry) { manifest.issues.push({ key: `media:${declaration.href}`, source: declaration.href, code: 'EBOOK_MEDIA_RESOURCE_MISSING', message: 'Declared media is absent from the EPUB archive.' }); continue; }
      const previous = media.get(entry.name);
      if (previous) previous.hrefs.add(declaration.href);
      else media.set(entry.name, { mimeType: declaration.mimeType, hrefs: new Set([declaration.href]) });
    }
  }
  const declarations = epubFontObfuscation(metadata, config.maxArchiveEntries ?? 20_000);
  if (entryMap.has('META-INF/encryption.xml') && !declarations.length) throw new DocumentError('DOCUMENT_ENCRYPTED', 'EPUB encryption requires verified font obfuscation metadata.');
  const obfuscation = new Map<string, { algorithm: string; hrefs: Set<string> }>();
  for (const declaration of declarations) {
    const entry = entryMap.get(declaration.href);
    if (!entry) { manifest.issues.push({ key: `font:${declaration.href}`, source: declaration.href, code: 'EBOOK_FONT_RESOURCE_MISSING', message: 'Declared obfuscated font is absent from the EPUB archive.' }); continue; }
    const previous = obfuscation.get(entry.name);
    if (previous && previous.algorithm !== declaration.algorithm) throw new DocumentError('DOCUMENT_ENCRYPTED', 'Conflicting EPUB font obfuscation algorithms.');
    if (previous) previous.hrefs.add(declaration.href);
    else obfuscation.set(entry.name, { algorithm: declaration.algorithm, hrefs: new Set([declaration.href]) });
  }
  const save = async (content: Buffer, extension: string, mimeType: string) => {
    const sha256 = createHash('sha256').update(content).digest('hex'), path = `${sha256}.original.${extension}`;
    if (!seen.has(path)) {
      if (manifest.bytes + content.length > config.maxArtifactBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Electronic book package assets exceed their byte budget.');
      await writeFile(join(outputDir, path), content, { mode: 0o600, flag: 'wx' });
      manifest.files.push({ path, sha256, bytes: content.length, mimeType }); manifest.bytes += content.length; seen.add(path);
    }
    return { sha256, path };
  };
  for (const entry of entries) {
    const encrypted = obfuscation.get(entry.name), multimedia = media.get(entry.name), extension = /\.(css|ttf|otf|woff2?)$/i.exec(entry.name)?.[1]?.toLowerCase();
    if (!extension && !encrypted && !multimedia) continue;
    const content = archive.read(entry, multimedia && !encrypted ? ebookMediaByteBudget(config) : extension === 'css' ? positiveConfigValue(config.maxArtifactBytes, DEFAULT_CONFIG.maxArtifactBytes) : config.maxImageBytes);
    if (encrypted) {
      const source = await save(content, extension && extension !== 'css' ? extension : 'ttf', 'application/octet-stream');
      try {
        const font = decodeEpubFont(content, encrypted.algorithm, metadata, config.maxImageBytes), decoded = await save(font.bytes, font.extension, font.mimeType);
        for (const href of new Set([entry.name, ...(entry.aliases ?? []), ...encrypted.hrefs])) {
          const resource: EpubFontResource = { href, path: decoded.path, mimeType: font.mimeType, originalPath: source.path,
            sourceSha256: source.sha256, sourceBytes: content.length, decodedSha256: decoded.sha256, decodedBytes: font.bytes.length, obfuscationAlgorithm: encrypted.algorithm,
            ...(font.embeddingPermission && { embeddingPermission: font.embeddingPermission }),
            ...(font.fsType !== undefined && { fsType: font.fsType }),
            ...(font.families && { families: font.families }) };
          manifest.resources.push(resource);
        }
      } catch (error) {
        if (error instanceof DocumentError && ['DOCUMENT_TOO_LARGE', 'DOCUMENT_ENCRYPTED'].includes(error.code)) throw error;
        manifest.issues.push({ key: `font:${entry.name}`, source: entry.name, code: 'EBOOK_FONT_DEOBFUSCATION_FAILED', message: error instanceof Error ? error.message : 'EPUB font deobfuscation failed.' });
      }
      continue;
    }
    if (multimedia) {
      const type = ebookMediaType(content, multimedia.mimeType), original = await save(content, (type ?? declaredEbookMediaType(multimedia.mimeType)!).extension, type?.mimeType ?? 'application/octet-stream');
      if (!type) { manifest.issues.push({ key: `media:${entry.name}`, source: entry.name, code: 'EBOOK_MEDIA_TYPE_UNAVAILABLE', message: 'Declared media has no matching supported container/header signature; original bytes are retained.' }); continue; }
      for (const href of new Set([entry.name, ...(entry.aliases ?? []), ...multimedia.hrefs])) manifest.resources.push({ href, path: original.path, mimeType: type.mimeType, originalPath: original.path, sourceSha256: original.sha256, sourceBytes: content.length });
      continue;
    }
    const mimeType = ({ css: 'text/css', ttf: 'font/ttf', otf: 'font/otf', woff: 'font/woff', woff2: 'font/woff2' } as Record<string, string>)[extension!]!;
    const { path } = await save(content, extension!, mimeType);
    const fontInfo = extension === 'ttf' || extension === 'otf' ? inspectEbookFontMetadata(content) : {};
    for (const href of [entry.name, ...(entry.aliases ?? [])]) manifest.resources.push({ href, path, mimeType, ...fontInfo });
  }
}
