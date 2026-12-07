import { createHash } from 'node:crypto';
import { setImmediate as yieldLoop } from 'node:timers/promises';
import type { ImageMediaType } from '@deepseek-ai/dsh-attachment';
import { DEFAULT_CONFIG } from './config.js';
import type { DocumentConfig } from './service-types.js';
import type { PreparedPicture } from './resource-types.js';
import { DocumentError, aborted } from './errors.js';
import { readArtifact } from './cache.js';
import { imageExtension, isImageMediaType } from './image-delivery.js';
import { inspectOriginalImage } from './original-image.js';

export const PICTURE_MANIFEST = 'picture-resources.json';
export const PICTURE_ASSETS = 'picture-assets.bin';
export const PICTURE_ASSET_HEADER_BYTES = 4;
export const PICTURE_MANIFEST_BYTES = 8 * 1024 * 1024;
export const MAX_PICTURES = 10000;
export const EMBEDDED_IMAGE_RENDERER_UNAVAILABLE = 'embedded-image-renderer-unavailable';
type PictureSource = { sourceImage?: Record<string, unknown> };
type Embedded = PictureSource & { pictureIndex: number; evidenceKind: 'embedded-asset'; artifact: string; mimeType: ImageMediaType; width: number; height: number };
type Unavailable = PictureSource & { pictureIndex: number; reason: string };
type Entry = Embedded | Unavailable;
type Image = { bytes: Buffer; sha256: string; width: number; height: number };

export function pictureScanCheckpoint(signal?: AbortSignal) {
  let bytes = 0, images = 0;
  return (length: number) => {
    bytes += length;
    images++;
    if (bytes < 4 * 1024 * 1024 && images < 32) return;
    bytes = 0;
    images = 0;
    return yieldLoop().then(() => aborted(signal));
  };
}

function protocol(condition: unknown): asserts condition {
  if (!condition) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid presentation picture inventory.');
}
const dimension = (value: unknown): value is number => typeof value === 'number' && Number.isSafeInteger(value) && value > 0;

function matchesEvidence(entry: Embedded, image: Image): boolean {
  if (entry.width !== image.width || entry.height !== image.height) return false;
  const source = entry.sourceImage;
  if (!source) return true;
  if (source.imageSha256 !== image.sha256) return false;
  if (source.imageKind === 'source') {
    return source.sourceSha256 === image.sha256 && source.sourceBytes === image.bytes.length && source.sourceMediaType === entry.mimeType &&
      source.crop === undefined && source.fillRect === undefined;
  }
  return source.imageKind === 'static-png' && entry.mimeType === 'image/png';
}

function pictureManifest(bytes: Buffer, maxPictures = DEFAULT_CONFIG.maxArchiveEntries): Entry[] {
  let entries: unknown;
  try { entries = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes)); }
  catch { throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid presentation picture manifest JSON.'); }
  protocol(Array.isArray(entries) && entries.length <= maxPictures);
  const seen = new Set<number>();
  return entries.map((entry: Record<string, unknown>) => {
    protocol(entry && typeof entry === 'object' && !Array.isArray(entry));
    const { pictureIndex, evidenceKind, artifact, mimeType, width, height, reason, sourceImage } = entry;
    protocol(typeof pictureIndex === 'number' && Number.isSafeInteger(pictureIndex) && pictureIndex >= 0 && pictureIndex < entries.length && !seen.has(pictureIndex));
    protocol(sourceImage === undefined || sourceImage && typeof sourceImage === 'object' && !Array.isArray(sourceImage));
    const source = sourceImage === undefined ? {} : { sourceImage: sourceImage as Record<string, unknown> };
    seen.add(pictureIndex);
    if (evidenceKind === undefined) {
      protocol(typeof reason === 'string' && /^[a-z0-9-]{1,80}$/.test(reason) &&
        artifact === undefined && mimeType === undefined && width === undefined && height === undefined);
      return { pictureIndex, reason, ...source };
    }
    protocol(evidenceKind === 'embedded-asset' && reason === undefined && typeof artifact === 'string' && isImageMediaType(mimeType) &&
      /^picture-\d{5}\.([a-z]+)$/.exec(artifact)?.[1] === imageExtension(mimeType) && dimension(width) && dimension(height));
    return { pictureIndex, evidenceKind, artifact, mimeType, width, height, ...source };
  });
}

async function picturePayload(outputDir: string, entries: Entry[], maxBytes: number) {
  if (!entries.some(entry => 'artifact' in entry)) return { bytes: Buffer.alloc(0) };
  try {
    const bytes = await readArtifact(outputDir, PICTURE_ASSETS, maxBytes + entries.length * PICTURE_ASSET_HEADER_BYTES);
    return { bytes };
  } catch (error) {
    const code = (error as NodeJS.ErrnoException).code;
    if (code === 'ENOENT') return { reason: 'picture-artifact-unavailable' };
    if (code === 'DOCUMENT_TOO_LARGE') return { reason: 'picture-artifact-budget-exceeded' };
    throw error;
  }
}

type PngLimits = Pick<DocumentConfig, 'maxImageBytes' | 'maxImagePixels' | 'maxImageDimension'>;

export function isStaticPng(bytes: Buffer, config: PngLimits): boolean {
  try {
    const info = inspectOriginalImage(bytes, config, 'image/png');
    return !!info && info.defaultIsFirstFrame === undefined;
  } catch (error) {
    if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_TOO_LARGE') throw error;
    return false;
  }
}

export async function loadPictureArtifacts(outputDir: string, manifestName: unknown, pictureCount: number, remaining: number, config: DocumentConfig, signal: AbortSignal) {
  protocol(manifestName === PICTURE_MANIFEST);
  const manifest = await readArtifact(outputDir, manifestName, remaining).catch((error: NodeJS.ErrnoException) => {
    protocol(error.code !== 'ENOENT');
    throw error;
  });
  remaining -= manifest.length;
  const entries = pictureManifest(manifest, config.maxArchiveEntries ?? DEFAULT_CONFIG.maxArchiveEntries);
  protocol(entries.length === pictureCount);
  const payload = await picturePayload(outputDir, entries, config.maxArtifactBytes);
  aborted(signal);
  const limits = { maxImageBytes: config.maxImageBytes, maxImagePixels: config.maxImagePixels, maxImageDimension: config.maxImageDimension ?? DEFAULT_CONFIG.maxImageDimension };
  const files: Record<string, Buffer> = {};
  const images = new Map<string, Image | { reason: string }>();
  const discarded = new Map<string, number>();
  const accepted: Entry[] = [];
  let offset = 0;
  const checkpoint = pictureScanCheckpoint(signal);
  const take = (payloadBytes: Buffer) => {
    if (offset === payloadBytes.length) return;
    protocol(payloadBytes.length - offset >= PICTURE_ASSET_HEADER_BYTES);
    const length = payloadBytes.readUInt32LE(offset);
    const start = offset + PICTURE_ASSET_HEADER_BYTES;
    protocol(length > 0 && length <= payloadBytes.length - start);
    offset = start + length;
    return payloadBytes.subarray(start, offset);
  };
  for (const entry of entries) {
    aborted(signal);
    if ('reason' in entry) { accepted.push(entry); continue; }
    let result = images.get(entry.artifact);
    if (!result) {
      const bytes = payload.bytes && take(payload.bytes);
      if (!bytes) result = { reason: payload.reason ?? 'picture-artifact-unavailable' };
      else if (bytes.length > Math.min(config.maxImageBytes, remaining)) result = { reason: 'picture-artifact-budget-exceeded' };
      else {
        remaining -= bytes.length;
        const pending = checkpoint(bytes.length);
        if (pending) await pending;
        try {
          const info = inspectOriginalImage(bytes, limits, entry.mimeType);
          result = info ? { bytes, sha256: createHash('sha256').update(bytes).digest('hex'), width: info.width, height: info.height }
            : { reason: 'picture-artifact-invalid' };
        } catch (error) {
          if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_TOO_LARGE') throw error;
          result = { reason: 'picture-artifact-budget-exceeded' };
        }
      }
      images.set(entry.artifact, result);
    }
    if ('bytes' in result && matchesEvidence(entry, result)) {
      files[entry.artifact] = result.bytes;
      accepted.push(entry);
    } else {
      const reason = 'reason' in result ? result.reason : 'picture-artifact-invalid';
      accepted.push({ pictureIndex: entry.pictureIndex, reason, ...(entry.sourceImage && { sourceImage: entry.sourceImage }) });
      discarded.set(reason, (discarded.get(reason) ?? 0) + 1);
    }
  }
  protocol(!payload.bytes || offset === payload.bytes.length);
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
    return { pictureIndex: entry.pictureIndex, evidenceKind: entry.evidenceKind, mimeType: entry.mimeType, width: entry.width, height: entry.height, image,
      ...(entry.sourceImage && { sourceImage: entry.sourceImage }) };
  });
}
