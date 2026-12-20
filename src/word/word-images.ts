import { pngAlphaRows } from '../image/png-image.js';
import { createHash } from 'node:crypto';
import { DocumentError } from '../errors.js';
import { inspectOriginalImage, type OriginalImageInfo } from '../image/original-image.js';
import { planOfficeImageCrop } from '../office/office-image-crop.js';
import { orientedStaticImageDimensions, planStaticImage, rasterImageProvenance, type MetafileRendererOption, type StaticImageLimits, type StaticImagePlan, type StaticImageReady } from '../office/office-static-image.js';
import type { WordPictureTransform } from './word-types.js';

export type WordImageLimits = StaticImageLimits;
type WordImageReady = StaticImageReady & { original?: OriginalImageInfo; transparent?: true };
export type WordImagePlan = Exclude<StaticImagePlan, StaticImageReady> | WordImageReady;

export async function planWordImage(data: Buffer, limits: WordImageLimits, metafileRenderer: MetafileRendererOption, declaredMediaType?: string): Promise<WordImagePlan> {
  let original;
  try { original = inspectOriginalImage(data, limits, declaredMediaType); }
  catch (error) {
    if (error instanceof DocumentError && error.code === 'DOCUMENT_TOO_LARGE') return { status: 'too-large', message: error.message };
    throw error;
  }
  if (original) {
    const { mediaType, sourceWidth: width, sourceHeight: height } = original;
    const provenance = rasterImageProvenance(data, mediaType.slice('image/'.length).toUpperCase(), mediaType, width, height,
      createHash('sha256').update(data).digest('hex'), 'validated-container');
    const mask = mediaType === 'image/png' && data.length <= 131072 && width <= 64 && height <= 64 && pngAlphaRows(data, 4096);
    return { status: 'ready', backend: 'sharp', width, height, provenance, original,
      ...(mask && !mask.rows.some(Boolean) && { transparent: true as const }), orientation: original.orientation, pages: original.frames };
  }
  return planStaticImage(data, limits, { metafileRenderer });
}

export function wordImageArtifact(plan: WordImageReady, source: { part: string } | { field: string }, limits: WordImageLimits,
  { crop, fillRect }: WordPictureTransform) {
  const { width, height } = orientedStaticImageDimensions(plan);
  const geometry = planOfficeImageCrop(width, height, crop, limits, fillRect);
  if (!geometry) return undefined;
  return { mediaType: 'image/png', width: geometry.width, height: geometry.height, ...plan.provenance,
    ...(plan.original && !crop && !fillRect && { originalMediaType: plan.original.mediaType }),
    source: { ...source, backend: plan.backend }, ...(crop && { crop }), ...(fillRect && { fillRect }) };
}
