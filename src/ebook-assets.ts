import { createHash } from 'node:crypto';
import { DEFAULT_CONFIG } from './config.js';
import { DocumentError } from './errors.js';
import type { EbookImageManifest } from './ebook-images.js';
import type { DocumentConfig } from './service-types.js';
import { ebookMediaByteBudget, ebookMediaType } from './ebook-media.js';
import { decodeEbookZipMember } from './ebook-archive.js';
import { ebookImageRangeSize, type EbookImageOriginal } from './ebook-image-source.js';
import { inspectOriginalImage, type OriginalImageInfo } from './original-image.js';
import type { PreparedPicture } from './resource-types.js';

export const ebookAssetByteLimit = (name: string, config: DocumentConfig) => name.endsWith('.css') ? config.maxXmlBytes : /\.original\.(?:mp3|mp4|m4a|ogg|ogv|webm|wav)$/.test(name) ? ebookMediaByteBudget(config) : config.maxImageBytes;

export async function loadEbookAssets(manifestBytes: Buffer, read: (name: string) => Promise<Buffer>, config: DocumentConfig, source?: { size: number; format: string; snapshotBytes?: () => Promise<Buffer> }): Promise<Record<string, Buffer>> {
  const fail = (): never => { throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid electronic book image artifact inventory.'); };
  let manifest: EbookImageManifest;
  try { manifest = JSON.parse(manifestBytes.toString('utf8')); } catch { return fail(); }
  if (manifest.schema !== 'ebook-images-v1' || !Array.isArray(manifest.assets) || !Array.isArray(manifest.issues) || !Array.isArray(manifest.files) || manifest.assets.length > (config.maxArchiveEntries ?? DEFAULT_CONFIG.maxArchiveEntries)) fail();
  const files: Record<string, Buffer> = { 'ebook-images.json': manifestBytes };
  const verified = new Map<string, { sha: string; size: number }>();
  let total = 0;
  const load = async (name: string, sha: string, size?: number) => {
    if (typeof name !== 'string' || !/^[a-f\d]{64}(?:\.[a-f\d]{64})?\.(?:png|original\.(?:png|jpg|gif|webp|tiff|bmp|svg|css|ttf|otf|woff2?|mp3|mp4|m4a|ogg|ogv|webm|wav))$/.test(name) || !/^[a-f\d]{64}$/.test(sha)) fail();
    const previous = verified.get(name);
    if (previous) { if (previous.sha !== sha || size !== undefined && previous.size !== size) fail(); return files[name]!; }
    let value = files[name];
    if (!value) { value = await read(name); files[name] = value; total += value.length; }
    if (value.length > ebookAssetByteLimit(name, config) || (size !== undefined && value.length !== size) || createHash('sha256').update(value).digest('hex') !== sha || total + manifestBytes.length > config.maxArtifactBytes) fail();
    verified.set(name, { sha, size: value.length });
    return value;
  };
  for (const file of manifest.files) {
    if (!file || typeof file.path !== 'string' || verified.has(file.path)) fail();
    if (file.sourceRange !== undefined) {
      const format = source?.format ?? (file.sourceRange?.kind === 'epub' ? 'epub' : 'mobi');
      const size = ebookImageRangeSize(file.sourceRange, source?.size ?? config.maxInputBytes, format);
      if (size === undefined || size !== file.bytes || !/\.original\.(?:png|jpg|gif|webp|tiff|bmp|svg)$/.test(file.path)) fail();
    }
    if (file.sourceRange && source?.snapshotBytes) {
      const { offset, length } = file.sourceRange;
      const snapshot = await source.snapshotBytes();
      const data = snapshot.subarray(offset, offset + length);
      files[file.path] = file.sourceRange.kind === 'epub' ? decodeEbookZipMember(data, file.sourceRange, config.maxImageBytes) : data;
      total += files[file.path]!.length;
    }
    const bytes = await load(file.path, file.sha256, file.bytes);
    if (/\.original\.(?:mp3|mp4|m4a|ogg|ogv|webm|wav)$/.test(file.path) && file.mimeType !== 'application/octet-stream' && !ebookMediaType(bytes, file.mimeType)) fail();
  }
  const inventory = new Set(manifest.files.map(file => file.path));
  const verify = (name: string) => { if (!inventory.has(name)) fail(); };
  for (const resource of manifest.resources ?? []) {
    verify(resource.path);
    if (/\.original\.(?:mp3|mp4|m4a|ogg|ogv|webm|wav)$/.test(resource.path) || /^(?:audio|video)\//.test(resource.mimeType)) {
      const bytes = files[resource.path]!;
      if (!ebookMediaType(bytes, resource.mimeType) || resource.originalPath !== resource.path || resource.sourceBytes !== bytes.length || resource.sourceSha256 !== verified.get(resource.path)?.sha) fail();
    }
    if (resource.originalPath) { verify(resource.originalPath); await load(resource.originalPath, resource.sourceSha256!, resource.sourceBytes); }
    if (resource.decodedSha256) await load(resource.path, resource.decodedSha256, resource.decodedBytes);
  }
  const originalImages = new Map<string, OriginalImageInfo>();
  for (const asset of manifest.assets) {
    verify(asset.originalPath);
    const original = await load(asset.originalPath, asset.sourceSha256, asset.originalBytes);
    const maxDimension = config.maxImageDimension ?? DEFAULT_CONFIG.maxImageDimension;
    if (asset.normalizationDeferred && (!Number.isSafeInteger(asset.width) || !Number.isSafeInteger(asset.height) || !asset.width || !asset.height || asset.width * asset.height > config.maxImagePixels || Math.max(asset.width, asset.height) > maxDimension)) fail();
    if (asset.originalMediaType !== undefined) {
      if (asset.originalMediaType !== asset.sourceMimeType || !asset.normalizationDeferred || asset.dependencies?.length) fail();
      const image = originalImages.get(asset.originalPath) ?? inspectOriginalImage(original, config, asset.originalMediaType);
      if (!image || image.mediaType !== asset.originalMediaType || image.width !== asset.width || image.height !== asset.height ||
          image.frames !== asset.sourceFrames || (image.orientation ?? 1) !== asset.sourceOrientation ||
          (image.frames > 1) !== asset.firstFrameOnly) return fail();
      originalImages.set(asset.originalPath, image);
    }
    if (asset.pngPath) {
      verify(asset.pngPath);
      const png = await load(asset.pngPath, asset.pngSha256!, asset.pngBytes);
      if (png.length < 24 || png.toString('hex', 0, 8) !== '89504e470d0a1a0a' || png.readUInt32BE(16) !== asset.width || png.readUInt32BE(20) !== asset.height || !asset.width || !asset.height || asset.width * asset.height > config.maxImagePixels || Math.max(asset.width, asset.height) > maxDimension) fail();
    }
    for (const dependency of asset.dependencies ?? []) {
      verify(dependency.originalPath);
      await load(dependency.originalPath, dependency.sourceSha256, dependency.originalBytes);
      if (dependency.pngPath) { verify(dependency.pngPath); await load(dependency.pngPath, dependency.pngSha256!); }
    }
  }
  if (total !== manifest.bytes) fail();
  if (source?.snapshotBytes) for (const file of manifest.files) if (file.sourceRange) delete files[file.path];
  return files;
}

export async function prepareEbookPictures(
  manifest: EbookImageManifest, artifacts: Record<string, Buffer>, put: (bytes: Buffer, suffix: 'bin' | 'png') => Promise<string>,
): Promise<PreparedPicture[]> {
  const files = new Map(manifest.files.map(file => [file.path, file]));
  const stored = new Map<string, string>();
  const store = async (path: string, suffix: 'bin' | 'png') => {
    let artifact = stored.get(path);
    if (!artifact) {
      artifact = await put(artifacts[path]!, suffix);
      stored.set(path, artifact);
    }
    return artifact;
  };
  const original = async (path: string, sha256: string): Promise<EbookImageOriginal> => {
    const range = files.get(path)?.sourceRange;
    return range ? { range, sha256 } : { artifact: await store(path, 'bin'), sha256 };
  };
  const pictures: PreparedPicture[] = [];
  for (const asset of manifest.assets) {
    const pictureIndex = Number(asset.key), width = asset.width!, height = asset.height!;
    if (asset.normalizationDeferred) {
      const dependencies = [];
      for (const dependency of asset.dependencies ?? []) {
        dependencies.push({ reference: dependency.reference ?? dependency.source, ...await original(dependency.originalPath, dependency.sourceSha256) });
      }
      pictures.push({ pictureIndex, evidenceKind: 'embedded-asset', width, height, ebookSource: {
        ...await original(asset.originalPath, asset.sourceSha256), dependencies, ...(asset.originalMediaType && { mediaType: asset.originalMediaType }),
      } });
    } else if (asset.pngPath) {
      pictures.push({ pictureIndex, evidenceKind: 'embedded-asset', artifact: await store(asset.pngPath, 'png'), imageHash: asset.pngSha256, width, height });
    } else pictures.push({ pictureIndex, reason: asset.issue ?? 'Image normalization unavailable.' });
  }
  return pictures;
}
