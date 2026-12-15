import { createHash } from 'node:crypto';
import { DocumentError } from '../errors.js';
import { applyOfficeImageCrop, officeImageCrop, planOfficeImageCrop } from '../office/office-image-crop.js';
import { orientedStaticImageDimensions, planStaticImage, type StaticImageBackend, type StaticImageLimits } from '../office/office-static-image.js';
import { encodeStaticPng, staticImageInput } from '../office/office-static-png.js';
import { sharpUnavailable, SHARP_UNAVAILABLE } from '../image/sharp-runtime.js';
import type { WordPictureTransform } from './word-types.js';

export { isPngOf } from '../office/office-static-png.js';

interface WordPreviewPlan extends Pick<StaticImageLimits, 'maxImagePixels'>, WordPictureTransform {
  backend?: StaticImageBackend; width: number; height: number; maxImageBytes: number; maxImageDimension?: number;
  bytes?: number; sha256?: string;
}

export function verifyWordImageSource(image: Buffer, plan: Pick<WordPreviewPlan, 'bytes' | 'sha256'>): void {
  if (plan.bytes !== undefined && image.length !== plan.bytes || plan.sha256 && createHash('sha256').update(image).digest('hex') !== plan.sha256) {
    throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'The saved image differs from the one its source graph records.', { stage: 'render' });
  }
}

export async function rasterWordPreview(image: Buffer, plan: WordPreviewPlan, signal?: AbortSignal): Promise<Buffer> {
  verifyWordImageSource(image, plan);
  const limits = { maxImagePixels: plan.maxImagePixels, maxImageDimension: plan.maxImageDimension ?? 65535 };
  const metafileRenderer = plan.backend === 'windows-gdiplus' || plan.backend === 'metafile-svg' ? plan.backend : false;
  const source = await planStaticImage(image, limits, { metafileRenderer, sourceSha256: plan.sha256, signal });
  if (source.status === 'unavailable' && source.details.failureReason === SHARP_UNAVAILABLE) throw sharpUnavailable({ stage: 'render' });
  const failed = () => new DocumentError('DOCUMENT_RENDER_FAILED', 'Saved image is not safely decodable by the static image backend.',
    { stage: 'render', reason: 'word-image-undecodable' });
  if (source.status !== 'ready' || plan.backend && source.backend !== plan.backend) throw failed();
  const crop = plan.crop === undefined ? undefined : Array.isArray(plan.crop) ? officeImageCrop(plan.crop) : null;
  const fillRect = plan.fillRect === undefined ? undefined : Array.isArray(plan.fillRect) ? officeImageCrop(plan.fillRect) : null;
  const { width, height } = orientedStaticImageDimensions(source);
  const geometry = crop === null || fillRect === null ? undefined : planOfficeImageCrop(width, height, crop, limits, fillRect);
  if (!geometry || geometry.width !== plan.width || geometry.height !== plan.height) throw failed();
  try {
    const input = await staticImageInput(image, source, plan.maxImagePixels, true, signal);
    if (!crop && !fillRect && input.nativePng && input.nativePng.length <= plan.maxImageBytes) return input.nativePng;
    const output = input.open();
    if (crop || fillRect) applyOfficeImageCrop(output, geometry);
    return await encodeStaticPng(output, plan.width, plan.height, plan.maxImageBytes, signal);
  } catch (error) {
    if (error instanceof DocumentError && error.reason === 'static-image-undecodable') throw failed();
    throw error;
  }
}
