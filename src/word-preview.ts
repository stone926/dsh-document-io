import { createHash } from 'node:crypto';
import { DocumentError } from './errors.js';
import { planStaticImage, type StaticImageBackend, type StaticImageLimits } from './office-static-image.js';
import { encodeStaticPng, staticImageInput } from './office-static-png.js';
import { sharpUnavailable, SHARP_UNAVAILABLE } from './sharp-runtime.js';

export { isPngOf } from './office-static-png.js';

interface WordPreviewPlan extends Pick<StaticImageLimits, 'maxImagePixels'> {
  backend?: StaticImageBackend; width: number; height: number; maxImageBytes: number; maxImageDimension?: number;
  bytes?: number; sha256?: string;
}

export async function rasterWordPreview(image: Buffer, plan: WordPreviewPlan, signal?: AbortSignal): Promise<Buffer> {
  if (plan.bytes !== undefined && image.length !== plan.bytes || plan.sha256 && createHash('sha256').update(image).digest('hex') !== plan.sha256) {
    throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'The saved image differs from the one its source graph records.', { stage: 'render' });
  }
  const limits = { maxImagePixels: plan.maxImagePixels, maxImageDimension: plan.maxImageDimension ?? 8192 };
  const source = await planStaticImage(image, limits, { metafileRenderer: plan.backend === 'windows-gdiplus', sourceSha256: plan.sha256, signal });
  if (source.status === 'unavailable' && source.details.failureReason === SHARP_UNAVAILABLE) throw sharpUnavailable({ stage: 'render' });
  const failed = () => new DocumentError('DOCUMENT_RENDER_FAILED', 'Saved image is not safely decodable by the static image backend.',
    { stage: 'render', reason: 'word-image-undecodable' });
  if (source.status !== 'ready' || source.width !== plan.width || source.height !== plan.height || plan.backend && source.backend !== plan.backend) {
    throw failed();
  }
  try {
    const input = await staticImageInput(image, source, plan.maxImagePixels, false, signal);
    if (input.nativePng && input.nativePng.length <= plan.maxImageBytes) return input.nativePng;
    return await encodeStaticPng(input.open(), plan.width, plan.height, plan.maxImageBytes, signal);
  } catch (error) {
    if (error instanceof DocumentError && error.reason === 'static-image-undecodable') throw failed();
    throw error;
  }
}
