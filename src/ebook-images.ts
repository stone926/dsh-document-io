import { createHash } from 'node:crypto';
import { mkdir, writeFile } from 'node:fs/promises';
import { join, posix } from 'node:path';
import { parse, serializeOuter, type DefaultTreeAdapterMap } from 'parse5';
import type { ImageMediaType } from '@deepseek-ai/dsh-attachment';
import { imageExtension } from './image-delivery.js';
import { inspectOriginalImage, sniffOriginalImageMediaType } from './original-image.js';
import { pngAnimation } from './png-animation.js';
import { EbookArchive } from './ebook-archive.js';
import { inspectKindleResourceRecords } from './ebook-kindle-resources.js';
import type { EbookImageSourceRange } from './ebook-image-source.js';
import { DEFAULT_CONFIG, positiveConfigValue } from './config.js';
import { DocumentError, memoryFailure } from './errors.js';
import type { DocumentConfig } from './service-types.js';
import { requireSharp } from './sharp-runtime.js';

export interface EbookImageReference {
  key: string; source: string; href: string; section: number; alt?: string; inlineSvg?: string;
}
export interface EbookImageAsset extends Omit<EbookImageReference, 'inlineSvg'> {
  sourceSha256: string; sourceMimeType: string; originalPath: string; originalBytes: number;
  originalMediaType?: ImageMediaType;
  pngPath?: string; pngSha256?: string; pngBytes?: number; width?: number; height?: number;
  sourceFrames?: number; firstFrameOnly?: boolean; sourceOrientation?: number; normalizationDeferred?: boolean; issue?: string;
  dependencies?: EbookImageDependency[];
}
export interface EbookImageDependency {
  source: string; reference: string; sourceSha256: string; sourceMimeType: string; originalPath: string; originalBytes: number;
  pngPath?: string; pngSha256?: string; sourceFrames: number; firstFrameOnly: boolean;
}
export interface EbookImageIssue { key: string; source: string; code: string; message: string }
export interface EbookAssetFile {
  path: string; sha256: string; bytes: number; mimeType: string;
  sourceRange?: EbookImageSourceRange;
}
export interface EbookImageManifest {
  schema: 'ebook-images-v1'; assets: EbookImageAsset[]; issues: EbookImageIssue[]; bytes: number;
  files: EbookAssetFile[];
  resources?: { href: string; path: string; mimeType: string; originalPath?: string; sourceSha256?: string; sourceBytes?: number; decodedSha256?: string; decodedBytes?: number; obfuscationAlgorithm?: string; embeddingPermission?: string; fsType?: number; families?: string[] }[];
  packageEntries?: string[];
}
export interface MobiImageCore {
  resourceStart: number;
  loadResource(index: number): { type?: string; raw?: Uint8Array };
}
export interface ExtractEbookImagesOptions {
  bytes: Buffer; format: string; references: EbookImageReference[]; assetDir: string;
  config: Pick<DocumentConfig, 'maxArchiveEntries' | 'maxUncompressedBytes' | 'maxImageBytes' | 'maxImagePixels' | 'maxImageDimension' | 'maxArtifactBytes'> & Partial<Pick<DocumentConfig, 'maxXmlNodes'>>;
  archive?: EbookArchive;
  deferSourceImages?: boolean;
  mobiCore?: MobiImageCore;
}
function error(code: string, message: string): never { throw new DocumentError(code, message, { backend: 'node-ebook-images' }); }
function hash(bytes: Uint8Array) { return createHash('sha256').update(bytes).digest('hex'); }

export function ebookImageType(bytes: Uint8Array): { mime: string; extension: string } | undefined {
  const b = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const mediaType = sniffOriginalImageMediaType(b);
  if (mediaType) return { mime: mediaType, extension: imageExtension(mediaType) };
  if (b.length >= 4 && (b.subarray(0, 4).equals(Buffer.from([73, 73, 42, 0])) || b.subarray(0, 4).equals(Buffer.from([77, 77, 0, 42])))) return { mime: 'image/tiff', extension: 'tiff' };
  if (b.length >= 2 && b.toString('ascii', 0, 2) === 'BM') return { mime: 'image/bmp', extension: 'bmp' };
  if (/^\s*(?:<\?xml[^?]*\?>\s*)?(?:<!--[\s\S]*?-->\s*)*<svg(?:\s|>)/i.test(b.toString('utf8', 0, Math.min(b.length, 4096)).replace(/^\ufeff/, ''))) return { mime: 'image/svg+xml', extension: 'svg' };
  return undefined;
}

export function assertSafeEbookSvg(bytes: Uint8Array, controlledDataImages: ReadonlySet<string> = new Set(), maxNodes = DEFAULT_CONFIG.maxXmlNodes): void {
  let text: string;
  try { text = new TextDecoder('utf-8', { fatal: true }).decode(bytes); } catch { error('EBOOK_IMAGE_UNSAFE_SVG', 'SVG must use valid UTF-8.'); }
  if (/<!DOCTYPE|<!ENTITY|<\?(?!xml\s)/i.test(text)) error('EBOOK_IMAGE_UNSAFE_SVG', 'SVG declarations and processing instructions are unavailable.');
  let tokens = 0;
  for (const _token of text.matchAll(/</g)) if (++tokens > maxNodes) error('DOCUMENT_TOO_LARGE', 'SVG token count exceeds its budget.');
  type Node = DefaultTreeAdapterMap['node'];
  const pending: Node[] = [parse(text)]; let count = 0;
  const safeCss = (css: string) => {
    if (/[\\@]|\/\*/.test(css)) error('EBOOK_IMAGE_UNSAFE_SVG', 'SVG CSS contains a resource reference or unsupported escape.');
    for (const match of css.matchAll(/url\s*\(([^)]*)\)/gi)) {
      const value = match[1]!.trim().replace(/^(['"])([\s\S]*)\1$/, '$2');
      if (!/^#[\w:.-]+$/.test(value)) error('EBOOK_IMAGE_UNSAFE_SVG', 'SVG CSS contains an external resource reference.');
    }
  };
  while (pending.length) {
    const node = pending.pop()!;
    if (++count > maxNodes) error('DOCUMENT_TOO_LARGE', 'SVG object count exceeds its budget.');
    if ('tagName' in node) {
      if (['script', 'foreignobject', 'iframe', 'object', 'embed', 'link', 'animate', 'animatetransform', 'animatemotion', 'set'].includes(node.tagName.toLowerCase().split(':').pop()!)) error('EBOOK_IMAGE_UNSAFE_SVG', 'SVG active or animated content is unavailable.');
      for (const attr of node.attrs) {
        if (/^on/i.test(attr.name)) error('EBOOK_IMAGE_UNSAFE_SVG', 'SVG event handlers are unavailable.');
        const embeddedImage = node.tagName.toLowerCase() === 'image' && attr.name === 'href' && controlledDataImages.has(attr.value);
        if (['href', 'src', 'base'].includes(attr.name) && attr.value && !attr.value.startsWith('#') && !embeddedImage) error('EBOOK_IMAGE_UNSAFE_SVG', 'SVG external references are unavailable.');
        safeCss(attr.value);
      }
      if (node.tagName === 'style' && 'childNodes' in node) for (const child of node.childNodes) if ('value' in child) safeCss(child.value);
    }
    if ('childNodes' in node) pending.push(...node.childNodes);
  }
}

function epubPath(base: string, source: string): string {
  source = source.replace(/^[\t\n\f\r ]+|[\t\n\f\r ]+$/g, '');
  if (/^[a-z][a-z\d+.-]*:|^[\/\\]/i.test(source) || source.includes('\\')) error('EBOOK_IMAGE_EXTERNAL_REFERENCE', 'Image reference is external or absolute.');
  let decoded: string;
  try { decoded = decodeURIComponent(source.split('#')[0]!.split('?')[0]!); } catch { error('EBOOK_IMAGE_INVALID_REFERENCE', 'Image reference has invalid URI encoding.'); }
  if (!decoded || /[\0\\]/.test(decoded) || decoded.startsWith('/') || /^[a-z][a-z\d+.-]*:/i.test(decoded)) error('EBOOK_IMAGE_INVALID_REFERENCE', 'Image reference is invalid.');
  const path = posix.normalize(posix.join(posix.dirname(base), decoded));
  if (path === '..' || path.startsWith('../')) error('EBOOK_IMAGE_INVALID_REFERENCE', 'Image reference escapes the archive.');
  return path;
}
function dataImage(source: string, maxBytes: number): Buffer | undefined {
  if (!/^data:/i.test(source)) return undefined;
  const match = /^data:image\/(?:png|jpeg|gif|webp|bmp|tiff|svg\+xml);base64,([A-Za-z\d+/]*={0,2})$/i.exec(source);
  if (!match || match[1]!.length % 4 !== 0) error('EBOOK_IMAGE_INVALID_REFERENCE', 'Embedded image data URI must use canonical image base64.');
  if (match[1]!.length > Math.ceil(maxBytes / 3) * 4) error('DOCUMENT_TOO_LARGE', 'Embedded image data exceeds its byte budget.');
  const bytes = Buffer.from(match[1]!, 'base64');
  if (bytes.toString('base64') !== match[1]) error('EBOOK_IMAGE_INVALID_REFERENCE', 'Embedded image data URI has invalid base64.');
  return bytes;
}

type LocatedImage = { raw: Buffer; range?: EbookImageSourceRange };

function locateMobiImages(bytes: Buffer, maxEntries: number, core?: MobiImageCore) {
  const records = inspectKindleResourceRecords(bytes, maxEntries);
  if (core && (typeof core.loadResource !== 'function' || core.resourceStart !== records.start)) error('DOCUMENT_BACKEND_UNAVAILABLE', 'MOBI image resource bridge is incompatible.');
  return (source: string, maxBytes: number): LocatedImage => {
    const kindle = /^kindle:embed:([0-9a-v]+)(?:\?[^#]*)?$/i.exec(source);
    const number = kindle ? Number.parseInt(kindle[1]!, 32) : /^\d+$/.test(source) ? Number(source) : NaN;
    const record = records.locate(number);
    if (!record) error('EBOOK_IMAGE_INVALID_REFERENCE', 'MOBI image reference does not identify an embedded record.');
    if (record.length > maxBytes) error('DOCUMENT_TOO_LARGE', 'MOBI image record exceeds its byte budget.');
    const raw = bytes.subarray(record.offset, record.offset + record.length);
    if (!ebookImageType(raw)) error('EBOOK_IMAGE_UNSUPPORTED', 'MOBI resource is not a recognized embedded image.');
    if (core) {
      const loaded = core.loadResource(number - 1).raw;
      if (!(loaded instanceof Uint8Array) || loaded.byteLength !== raw.length || !raw.equals(loaded)) error('DOCUMENT_BACKEND_UNAVAILABLE', 'MOBI image bridge returned inconsistent resource bytes.');
    }
    return { raw, range: { kind: 'mobi', ...record } };
  };
}

export function createMobiImageReader(bytes: Buffer, core?: MobiImageCore): (source: string, maxBytes: number) => Buffer {
  const locate = locateMobiImages(bytes, 0xffff, core);
  return (source, maxBytes) => locate(source, maxBytes).raw;
}

type EbookImageNormalizationConfig = Pick<DocumentConfig, 'maxImageBytes' | 'maxImagePixels' | 'maxImageDimension'>;
async function inspectEbookRaster(raw: Buffer, mime: string, limits: Required<EbookImageNormalizationConfig>) {
  const original = inspectOriginalImage(raw, limits, mime);
  if (original) return { ...original, orientation: original.orientation ?? 1 };
  return { ...await imageMetadata(raw, limits.maxImagePixels, limits.maxImageDimension), mediaType: undefined };
}

async function imageMetadata(raw: Buffer, maxPixels: number, maxDimension: number, stage: 'decode' | 'render' = 'decode') {
  const sharp = requireSharp({ stage });
  const input = { limitInputPixels: maxPixels, failOn: 'warning' as const, pages: 1, animated: false, density: 72 };
  const metadata = await sharp(raw, input).metadata().catch(cause => {
    if (cause instanceof Error && /exceeds pixel limit/i.test(cause.message)) error('DOCUMENT_TOO_LARGE', 'Image dimensions exceed their pixel budget.');
    throw cause;
  });
  const storedWidth = metadata.width ?? 0, storedHeight = metadata.pageHeight ?? metadata.height ?? 0;
  const swap = (metadata.orientation ?? 1) >= 5;
  const width = swap ? storedHeight : storedWidth, height = swap ? storedWidth : storedHeight;
  if (!width || !height) error('EBOOK_IMAGE_DECODE_FAILED', 'Image dimensions are unavailable.');
  if (width > maxDimension || height > maxDimension || width * height > maxPixels) error('DOCUMENT_TOO_LARGE', 'Image dimensions exceed their pixel budget.');
  let frames = metadata.pages ?? 1;
  if (ebookImageType(raw)?.extension === 'png') frames = Math.max(frames, pngAnimation(raw)?.frames ?? 1);
  return { width, height, frames, orientation: metadata.orientation ?? 1 };
}

async function pngBytes(raw: Buffer, maxBytes: number, maxPixels: number, maxDimension: number) {
  const metadata = await imageMetadata(raw, maxPixels, maxDimension, 'render');
  if (maxBytes < 1) error('DOCUMENT_TOO_LARGE', 'Normalized image has no remaining artifact byte budget.');
  const sharp = requireSharp({ stage: 'render' });
  const stream = sharp(raw, { limitInputPixels: maxPixels, failOn: 'warning', pages: 1, animated: false, density: 72 }).timeout({ seconds: 15 }).autoOrient().png();
  const chunks: Buffer[] = []; let total = 0;
  try {
    for await (const piece of stream) {
      const chunk = Buffer.from(piece); total += chunk.length;
      if (total > maxBytes) error('DOCUMENT_TOO_LARGE', 'Normalized image exceeds its byte budget.');
      chunks.push(chunk);
    }
  } finally { stream.destroy(); }
  return { bytes: Buffer.concat(chunks, total), ...metadata };
}

export async function normalizeEbookImage(raw: Buffer, config: EbookImageNormalizationConfig & Partial<Pick<DocumentConfig, 'maxXmlNodes'>>, options: { dependencies?: Readonly<Record<string, Buffer>> } = {}) {
  const maxBytes = positiveConfigValue(config.maxImageBytes, DEFAULT_CONFIG.maxImageBytes);
  const maxPixels = positiveConfigValue(config.maxImagePixels, DEFAULT_CONFIG.maxImagePixels);
  const maxDimension = positiveConfigValue(config.maxImageDimension, DEFAULT_CONFIG.maxImageDimension);
  const maxNodes = positiveConfigValue(config.maxXmlNodes, DEFAULT_CONFIG.maxXmlNodes);
  if (!raw.length) error('EBOOK_IMAGE_EMPTY', 'Referenced embedded image contains zero bytes.');
  if (raw.length > maxBytes) error('DOCUMENT_TOO_LARGE', 'Embedded image exceeds its byte budget.');
  const type = ebookImageType(raw);
  if (!type) error('EBOOK_IMAGE_UNSUPPORTED', 'Embedded resource has an unsupported image signature.');
  try {
    let renderBytes = raw;
    if (type.extension === 'svg') {
      const embedded = await embeddedSvg(raw, maxBytes, async reference => {
        const dependent = options.dependencies && Object.hasOwn(options.dependencies, reference) ? options.dependencies[reference] : dataImage(reference, maxBytes);
        if (!dependent) error('EBOOK_IMAGE_EXTERNAL_REFERENCE', 'SVG dependency does not identify a verified embedded book resource.');
        if (!dependent.length) error('EBOOK_IMAGE_EMPTY', 'Referenced SVG image dependency contains zero bytes.');
        if (dependent.length > maxBytes) error('DOCUMENT_TOO_LARGE', 'SVG image dependency exceeds its byte budget.');
        const dependentType = ebookImageType(dependent);
        if (!dependentType || dependentType.extension === 'svg') error('EBOOK_IMAGE_UNSUPPORTED', 'SVG dependencies must be recognized raster images.');
        const metadata = await imageMetadata(dependent, maxPixels, maxDimension, 'render');
        const needsSnapshot = metadata.orientation !== 1 || metadata.frames > 1 || !['png', 'jpg'].includes(dependentType.extension);
        const raster = needsSnapshot ? await pngBytes(dependent, maxBytes, maxPixels, maxDimension) : undefined;
        return { data: raster?.bytes ?? dependent, dependency: { source: reference, reference, sourceSha256: hash(dependent), sourceMimeType: raster ? 'image/png' : dependentType.mime, originalPath: '', originalBytes: dependent.length, sourceFrames: metadata.frames, firstFrameOnly: metadata.frames > 1 } };
      }, false, maxNodes);
      renderBytes = embedded.output;
    }
    return await pngBytes(renderBytes, maxBytes, maxPixels, maxDimension);
  }
  catch (cause) {
    const exhausted = memoryFailure(cause);
    if (exhausted) throw exhausted;
    if (cause instanceof DocumentError) throw cause;
    error('EBOOK_IMAGE_DECODE_FAILED', 'Embedded image could not be normalized.');
  }
}

async function embeddedSvg(raw: Buffer, maxBytes: number, resolve: (source: string) => Promise<{ data: Buffer; dependency: EbookImageDependency }>, metadataOnly = false, maxNodes = DEFAULT_CONFIG.maxXmlNodes) {
  let text: string;
  try { text = new TextDecoder('utf-8', { fatal: true }).decode(raw); } catch { error('EBOOK_IMAGE_UNSAFE_SVG', 'SVG must use valid UTF-8.'); }
  if (/<!DOCTYPE|<!ENTITY|<\?(?!xml\s)/i.test(text)) error('EBOOK_IMAGE_UNSAFE_SVG', 'SVG declarations and processing instructions are unavailable.');
  let tokens = 0;
  for (const _token of text.matchAll(/</g)) if (++tokens > maxNodes) error('DOCUMENT_TOO_LARGE', 'SVG token count exceeds its budget.');
  type Node = DefaultTreeAdapterMap['node'];
  const pending: Node[] = [parse(text)];
  let svg: DefaultTreeAdapterMap['element'] | undefined;
  const dependencies: EbookImageDependency[] = [], controlled = new Set<string>(), cache = new Map<string, { value: string; bytes: number }>();
  let expandedBytes = raw.length;
  while (pending.length) {
    const node = pending.pop()!;
    if ('tagName' in node) {
      if (node.tagName === 'svg' && !svg) svg = node;
      if (node.tagName === 'a') node.attrs = node.attrs.filter(attr => !['href', 'target'].includes(attr.name));
      if (node.tagName === 'image') for (const attr of node.attrs) {
        if (attr.name !== 'href' || !attr.value || attr.value.startsWith('#')) continue;
        const previous = cache.get(attr.value);
        if (previous) {
          expandedBytes += previous.bytes;
          if (expandedBytes > maxBytes) error('DOCUMENT_TOO_LARGE', 'SVG with embedded image dependencies exceeds its byte budget.');
          attr.value = previous.value; continue;
        }
        const source = attr.value, value = await resolve(source);
        const prefix = `data:${value.dependency.sourceMimeType};base64,`;
        const encodedBytes = Buffer.byteLength(prefix) + Math.ceil(value.data.length / 3) * 4;
        expandedBytes += encodedBytes;
        if (expandedBytes > maxBytes) error('DOCUMENT_TOO_LARGE', 'SVG with embedded image dependencies exceeds its byte budget.');
        const data = metadataOnly ? `#ebook-image-${dependencies.length}` : `${prefix}${value.data.toString('base64')}`;
        dependencies.push(value.dependency); controlled.add(data); cache.set(source, { value: data, bytes: encodedBytes }); attr.value = data;
      }
    }
    if ('childNodes' in node) pending.push(...node.childNodes);
  }
  if (!svg) error('EBOOK_IMAGE_DECODE_FAILED', 'SVG root element is unavailable.');
  const viewBox = svg.attrs.find(attr => attr.name.toLowerCase() === 'viewbox')?.value.trim().split(/[\s,]+/).map(Number);
  if (viewBox?.length === 4 && viewBox.every(Number.isFinite) && viewBox[2]! > 0 && viewBox[3]! > 0) {
    for (const [name, index] of [['width', 2], ['height', 3]] as const) {
      const attr = svg.attrs.find(attr => attr.name === name);
      if (!attr) svg.attrs.push({ name, value: String(viewBox[index]) });
      else if (/^\s*\d+(?:\.\d+)?%\s*$/.test(attr.value)) attr.value = String(viewBox[index]);
    }
  }
  const output = Buffer.from(serializeOuter(svg));
  if (output.length > maxBytes) error('DOCUMENT_TOO_LARGE', 'SVG with embedded image dependencies exceeds its byte budget.');
  assertSafeEbookSvg(output, controlled, maxNodes);
  return { output, dependencies };
}

export async function extractEbookImages(options: ExtractEbookImagesOptions): Promise<EbookImageManifest> {
  const { bytes, format, references, assetDir, config, mobiCore } = options;
  const maxBytes = positiveConfigValue(config.maxImageBytes, DEFAULT_CONFIG.maxImageBytes);
  const maxTotal = positiveConfigValue(config.maxArtifactBytes, DEFAULT_CONFIG.maxArtifactBytes);
  const maxPixels = positiveConfigValue(config.maxImagePixels, DEFAULT_CONFIG.maxImagePixels);
  const maxDimension = positiveConfigValue(config.maxImageDimension, DEFAULT_CONFIG.maxImageDimension);
  const limits = { maxImageBytes: maxBytes, maxImagePixels: maxPixels, maxImageDimension: maxDimension };
  const maxCount = positiveConfigValue(config.maxArchiveEntries, DEFAULT_CONFIG.maxArchiveEntries);
  if (references.length > maxCount) error('DOCUMENT_TOO_LARGE', 'Electronic book image occurrence count exceeds its budget.');
  const archive = format === 'epub' ? options.archive ?? new EbookArchive(bytes, config) : undefined;
  const mobi = format === 'mobi' || format === 'azw3' ? locateMobiImages(bytes, maxCount, mobiCore) : undefined;
  if (!archive && !mobi) error('FORMAT_UNSUPPORTED', 'Unsupported electronic book image container.');
  const locate = (source: string, resolved: string, missing: string): LocatedImage => {
    const embedded = dataImage(source, maxBytes);
    if (embedded) return { raw: embedded };
    if (!archive) return mobi!(source, maxBytes);
    const entry = archive.byName.get(resolved);
    if (!entry) error('EBOOK_IMAGE_MISSING', missing);
    const { dataOffset: offset, compressedSize: length, method, size, crc } = entry;
    return { raw: archive.read(entry, maxBytes), range: { kind: 'epub', offset, length, method, size, crc } };
  };
  const result: EbookImageManifest = { schema: 'ebook-images-v1', assets: [], issues: [], bytes: 0, files: [] };
  const cached = new Map<string, Omit<EbookImageAsset, keyof EbookImageReference>>();
  const resources = new Map<string, Omit<EbookImageAsset, keyof EbookImageReference>>();
  const rasterResources = new Map<string, { data: Buffer; dependency: EbookImageDependency }>();
  const written = new Map<string, EbookAssetFile>();
  await mkdir(assetDir, { recursive: true });
  const persist = async (name: string, content: Buffer, sha256: string, sourceRange?: EbookImageSourceRange) => {
    const previous = written.get(name);
    if (previous) {
      if (sourceRange && !previous.sourceRange) previous.sourceRange = sourceRange;
      return;
    }
    if (result.bytes + content.length > maxTotal) error('DOCUMENT_TOO_LARGE', 'Electronic book image artifacts exceed their byte budget.');
    if (!sourceRange || !options.deferSourceImages) await writeFile(join(assetDir, name), content);
    const file: EbookAssetFile = { path: name, sha256, bytes: content.length, mimeType: ebookImageType(content)?.mime ?? 'application/octet-stream', ...(sourceRange && { sourceRange }) };
    result.bytes += content.length; written.set(name, file); result.files.push(file);
  };
  for (const reference of references) {
    try {
      const { inlineSvg: _inlineSvg, ...occurrence } = reference;
      const inline = reference.inlineSvg !== undefined, embedded = /^data:/i.test(reference.source);
      const resolved = archive && !inline && !embedded ? epubPath(reference.href, reference.source) : reference.source;
      const resourceKey = inline ? undefined : embedded ? `data:${reference.href}\0${resolved}`
        : archive ? `epub:${resolved}` : `mobi:${resolved.toLowerCase()}`;
      const known = resourceKey === undefined ? undefined : resources.get(resourceKey);
      if (known) {
        result.assets.push({ ...occurrence, ...known });
        if (known.issue) result.issues.push({ key: reference.key, source: reference.source, code: known.issue, message: 'Repeated embedded image could not be normalized; original bytes remain available.' });
        continue;
      }
      const { raw, range } = inline ? { raw: Buffer.from(reference.inlineSvg!, 'utf8'), range: undefined }
        : locate(reference.source, resolved, 'Referenced EPUB image entry is missing.');
      if (!raw.length) error('EBOOK_IMAGE_EMPTY', 'Referenced embedded image contains zero bytes.');
      if (raw.length > maxBytes) error('DOCUMENT_TOO_LARGE', 'Embedded image exceeds its byte budget.');
      const type = ebookImageType(raw);
      if (!type) error('EBOOK_IMAGE_UNSUPPORTED', 'Embedded resource has an unsupported image signature.');
      const sha = hash(raw), svgBase = archive && !inline && !embedded ? resolved : reference.href;
      const cacheKey = type.extension === 'svg' ? `${sha}:${svgBase}` : sha;
      const originalPath = `${sha}.original.${type.extension}`;
      await persist(originalPath, raw, sha, range);
      const existing = cached.get(cacheKey);
      if (existing) {
        result.assets.push({ ...occurrence, ...existing });
        if (existing.issue) result.issues.push({ key: reference.key, source: reference.source, code: existing.issue, message: 'Repeated embedded image could not be normalized; original bytes remain available.' });
        if (resourceKey !== undefined) resources.set(resourceKey, existing);
        continue;
      }
      const asset: EbookImageAsset = { ...occurrence, sourceSha256: sha, sourceMimeType: type.mime, originalPath, originalBytes: raw.length };
      try {
        let renderBytes = raw;
        if (type.extension === 'svg') {
          const embedded = await embeddedSvg(raw, maxBytes, async source => {
            const resolved = /^data:/i.test(source) ? source : archive ? epubPath(svgBase, source)
              : /^kindle:embed:[0-9a-v]+(?:\?[^#]*)?$|^\d+$/i.test(source) ? source.toLowerCase()
                : error('EBOOK_IMAGE_EXTERNAL_REFERENCE', 'SVG image dependency does not identify a safe embedded book resource.');
            const known = rasterResources.get(resolved);
            if (known) return { ...known, dependency: { ...known.dependency, reference: source } };
            const { raw: dependent, range } = locate(source, resolved, 'Referenced SVG image dependency is missing.');
            const dependentType = ebookImageType(dependent);
            if (!dependentType || dependentType.extension === 'svg') error('EBOOK_IMAGE_UNSUPPORTED', 'SVG dependencies must be recognized raster images; recursive SVG resources are unavailable.');
            if (!dependent.length) error('EBOOK_IMAGE_EMPTY', 'Referenced SVG image dependency contains zero bytes.');
            if (dependent.length > maxBytes) error('DOCUMENT_TOO_LARGE', 'SVG image dependency exceeds its byte budget.');
            const dependentSha = hash(dependent), dependentOriginal = `${dependentSha}.original.${dependentType.extension}`;
            await persist(dependentOriginal, dependent, dependentSha, range);
            const raster = await inspectEbookRaster(dependent, dependentType.mime, limits);
            const value = { data: dependent, dependency: { source: resolved, reference: source, sourceSha256: dependentSha, sourceMimeType: dependentType.mime, originalPath: dependentOriginal, originalBytes: dependent.length, sourceFrames: raster.frames, firstFrameOnly: raster.frames > 1 } };
            rasterResources.set(resolved, value); return value;
          }, true);
          renderBytes = embedded.output;
          if (embedded.dependencies.length) asset.dependencies = embedded.dependencies;
        }
        const metadata = await inspectEbookRaster(renderBytes, type.mime, limits);
        Object.assign(asset, { width: metadata.width, height: metadata.height, sourceFrames: metadata.frames, firstFrameOnly: metadata.frames > 1, sourceOrientation: metadata.orientation, normalizationDeferred: true });
        if (metadata.mediaType) asset.originalMediaType = metadata.mediaType;
      } catch (cause) {
        const exhausted = memoryFailure(cause);
        if (exhausted) throw exhausted;
        const code = cause instanceof DocumentError ? cause.code : 'EBOOK_IMAGE_DECODE_FAILED';
        asset.issue = code;
        result.issues.push({ key: reference.key, source: reference.source, code, message: cause instanceof DocumentError ? cause.message : 'Embedded image could not be normalized; original bytes remain available.' });
      }
      result.assets.push(asset);
      const { key: _key, source: _source, href: _href, section: _section, alt: _alt, ...cache } = asset;
      cached.set(cacheKey, cache);
      if (resourceKey !== undefined) resources.set(resourceKey, cache);
    } catch (cause) {
      const exhausted = memoryFailure(cause);
      if (exhausted) throw exhausted;
      if (!(cause instanceof DocumentError)) throw cause;
      result.issues.push({ key: reference.key, source: reference.source, code: cause.code, message: cause.message });
    }
  }
  return result;
}
