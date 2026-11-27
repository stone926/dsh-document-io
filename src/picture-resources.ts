import { crc32 } from 'node:zlib';
import type { DocumentConfig } from './service-types.js';
import type { PreparedPicture } from './resource-types.js';
import { DocumentError, aborted } from './errors.js';
import { readArtifact } from './cache.js';

export const PICTURE_MANIFEST = 'picture-resources.json';
export const PICTURE_MANIFEST_BYTES = 8 * 1024 * 1024;
export const MAX_PICTURES = 10000;
export const EMBEDDED_IMAGE_RENDERER_UNAVAILABLE = 'embedded-image-renderer-unavailable';
const PNG_SIGNATURE = Buffer.from('89504e470d0a1a0a', 'hex');
type PictureSource = { sourceImage?: Record<string, unknown> };
type Embedded = PictureSource & { pictureIndex: number; evidenceKind: 'embedded-asset'; artifact: string; width: number; height: number };
type Unavailable = PictureSource & { pictureIndex: number; reason: string };
type Entry = Embedded | Unavailable;

function protocol(condition: unknown): asserts condition {
  if (!condition) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid presentation picture inventory.');
}
const dimension = (value: unknown): value is number => typeof value === 'number' && Number.isSafeInteger(value) && value > 0;

function pictureManifest(bytes: Buffer): Entry[] {
  let entries: unknown;
  try { entries = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes)); }
  catch { throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid presentation picture manifest JSON.'); }
  protocol(Array.isArray(entries) && entries.length <= MAX_PICTURES);
  const seen = new Set<number>();
  return entries.map((entry: Record<string, unknown>) => {
    protocol(entry && typeof entry === 'object' && !Array.isArray(entry));
    const { pictureIndex, evidenceKind, artifact, width, height, reason, sourceImage } = entry;
    protocol(typeof pictureIndex === 'number' && Number.isSafeInteger(pictureIndex) && pictureIndex >= 0 && pictureIndex < entries.length && !seen.has(pictureIndex));
    protocol(sourceImage === undefined || sourceImage && typeof sourceImage === 'object' && !Array.isArray(sourceImage));
    const source = sourceImage === undefined ? {} : { sourceImage: sourceImage as Record<string, unknown> };
    seen.add(pictureIndex);
    if (evidenceKind === undefined) {
      protocol(typeof reason === 'string' && /^[a-z0-9-]{1,80}$/.test(reason) && artifact === undefined && width === undefined && height === undefined);
      return { pictureIndex, reason, ...source };
    }
    protocol(evidenceKind === 'embedded-asset' && reason === undefined && typeof artifact === 'string' && /^picture-\d{5}\.png$/.test(artifact) && dimension(width) && dimension(height));
    return { pictureIndex, evidenceKind, artifact, width, height, ...source };
  });
}

type PngLimits = Pick<DocumentConfig, 'maxImageBytes' | 'maxImagePixels' | 'maxImageDimension'>;

function pngSize(bytes: Buffer, config: PngLimits, staticOnly = false): { width: number; height: number } | undefined {
  if (bytes.length < 45 || bytes.length > config.maxImageBytes || !bytes.subarray(0, 8).equals(PNG_SIGNATURE) ||
      bytes.readUInt32BE(8) !== 13 || bytes.toString('ascii', 12, 16) !== 'IHDR') return;
  const width = bytes.readUInt32BE(16), height = bytes.readUInt32BE(20);
  if (!width || !height || width * height > config.maxImagePixels || Math.max(width, height) > (config.maxImageDimension ?? 8192)) return;
  let data = false;
  for (let start = 8; start <= bytes.length - 12;) {
    const length = bytes.readUInt32BE(start), end = start + 8 + length;
    if (end + 4 > bytes.length || crc32(bytes.subarray(start + 4, end)) !== bytes.readUInt32BE(end)) return;
    const type = bytes.toString('ascii', start + 4, start + 8);
    if (staticOnly && (type === 'acTL' || type === 'fcTL' || type === 'fdAT')) return;
    if (type === 'IDAT' && length) data = true;
    if (type === 'IEND') return !length && data && end + 4 === bytes.length ? { width, height } : undefined;
    start = end + 4;
  }
}

export function isStaticPng(bytes: Buffer, config: PngLimits) { return pngSize(bytes, config, true) !== undefined; }

export async function loadPictureArtifacts(outputDir: string, manifestName: unknown, pictureCount: number, remaining: number, config: DocumentConfig, signal: AbortSignal) {
  protocol(manifestName === PICTURE_MANIFEST);
  const manifest = await readArtifact(outputDir, manifestName, Math.min(PICTURE_MANIFEST_BYTES, remaining)).catch((error: NodeJS.ErrnoException) => {
    protocol(error.code !== 'ENOENT');
    throw error;
  });
  remaining -= manifest.length;
  const entries = pictureManifest(manifest);
  protocol(entries.length === pictureCount);
  const files: Record<string, Buffer> = {};
  const images = new Map<string, { image: Buffer; width: number; height: number } | { reason: string }>();
  const discarded = new Map<string, number>();
  const accepted: Entry[] = [];
  for (const entry of entries) {
    aborted(signal);
    if ('reason' in entry) { accepted.push(entry); continue; }
    let result = images.get(entry.artifact);
    if (!result) {
      try {
        const image = await readArtifact(outputDir, entry.artifact, Math.min(config.maxImageBytes, remaining));
        remaining -= image.length;
        const size = pngSize(image, config);
        result = size ? { image, ...size } : { reason: 'picture-artifact-invalid' };
      } catch (error) {
        const code = (error as NodeJS.ErrnoException).code;
        if (code !== 'ENOENT' && code !== 'DOCUMENT_TOO_LARGE') throw error;
        result = { reason: code === 'ENOENT' ? 'picture-artifact-unavailable' : 'picture-artifact-budget-exceeded' };
      }
      images.set(entry.artifact, result);
    }
    if ('image' in result && entry.width === result.width && entry.height === result.height) {
      files[entry.artifact] = result.image;
      accepted.push(entry);
    } else {
      const reason = 'reason' in result ? result.reason : 'picture-artifact-invalid';
      accepted.push({ pictureIndex: entry.pictureIndex, reason, ...(entry.sourceImage && { sourceImage: entry.sourceImage }) });
      discarded.set(reason, (discarded.get(reason) ?? 0) + 1);
    }
  }
  const count = [...discarded.values()].reduce((sum, n) => sum + n, 0);
  files[PICTURE_MANIFEST] = count ? Buffer.from(JSON.stringify(accepted)) : manifest;
  const warnings = count ? [`Discarded ${count} of ${entries.length} prepared picture artifact(s); first reason code ${discarded.keys().next().value}; codes ${[...discarded].map(([code, n]) => `${code}=${n}`).join(', ')}. Each affected figure reference discloses its own reason.`] : [];
  return { files, warnings };
}

export function preparedPictures(artifacts: Record<string, Buffer>): PreparedPicture[] {
  const bytes = artifacts[PICTURE_MANIFEST];
  const entries = bytes ? pictureManifest(bytes) : [];
  return entries.map(entry => {
    if ('reason' in entry) return entry;
    const image = artifacts[entry.artifact];
    protocol(Buffer.isBuffer(image));
    return { pictureIndex: entry.pictureIndex, evidenceKind: entry.evidenceKind, width: entry.width, height: entry.height, image,
      ...(entry.sourceImage && { sourceImage: entry.sourceImage }) };
  });
}
