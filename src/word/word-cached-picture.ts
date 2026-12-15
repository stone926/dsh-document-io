import { createHash } from 'node:crypto';
import { officeImageCrop } from '../office/office-image-crop.js';
import { planWordImage, wordImageArtifact, type WordImageLimits } from './word-images.js';
import { SHARP_UNAVAILABLE } from '../image/sharp-runtime.js';

interface PictureMetadata {
  status?: unknown; mediaType?: unknown; sha256?: unknown; width?: unknown; height?: unknown;
  byteLength?: unknown; payloadBase64?: unknown;
  crop?: unknown;
}

export class CachedWordPictureError extends Error {
  constructor(readonly detail: string, readonly code?: string) { super(detail); }
}

export async function cachedWordPictureArtifact(picture: PictureMetadata, field: unknown, maxPictureBytes: number, limits: WordImageLimits) {
  const { status, mediaType, sha256, width, height, byteLength, payloadBase64, crop: suppliedCrop } = picture;
  if (status !== 'ready' || mediaType !== 'image/png' || typeof sha256 !== 'string' || !/^[a-f0-9]{64}$/.test(sha256)
    || [width, height, byteLength].some(value => !Number.isSafeInteger(value) || (value as number) < 1)
    || typeof payloadBase64 !== 'string' || typeof field !== 'string') throw new CachedWordPictureError('picture-metadata-invalid');
  const crop = suppliedCrop === undefined ? undefined : Array.isArray(suppliedCrop) ? officeImageCrop(suppliedCrop) : null;
  if (crop === null) throw new CachedWordPictureError('picture-crop-invalid');
  const budgetError = () => new CachedWordPictureError('picture-budget-exceeded', 'DOCUMENT_TOO_LARGE');
  if ((byteLength as number) > maxPictureBytes || payloadBase64.length > 4 * Math.floor((maxPictureBytes + 2) / 3)) throw budgetError();
  const payload = Buffer.from(payloadBase64, 'base64');
  if (payload.toString('base64') !== payloadBase64 || payload.length !== byteLength
    || createHash('sha256').update(payload).digest('hex') !== sha256) throw new CachedWordPictureError('picture-identity-mismatch');
  const plan = await planWordImage(payload, limits, false, mediaType);
  if (plan.status === 'too-large') throw budgetError();
  if (plan.status !== 'ready') {
    if (plan.details.failureReason === SHARP_UNAVAILABLE) throw new CachedWordPictureError(SHARP_UNAVAILABLE, 'DOCUMENT_BACKEND_UNAVAILABLE');
    throw new CachedWordPictureError('picture-undecodable');
  }
  if (plan.provenance.sourceMediaType !== mediaType) throw new CachedWordPictureError('picture-media-type-mismatch');
  if (plan.width !== width || plan.height !== height) throw new CachedWordPictureError('picture-dimensions-mismatch');
  const artifact = wordImageArtifact(plan, { field }, limits, { crop });
  if (!artifact) throw new CachedWordPictureError('picture-crop-invalid');
  return { artifact, provenance: plan.provenance };
}
