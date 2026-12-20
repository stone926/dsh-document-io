import type { ImageMediaType } from '@deepseek-ai/dsh-attachment';
import { DocumentError, sizeBudgetError } from '../errors.js';
import { inspectGifContainer } from './gif-image.js';
import { inspectJpegContainer } from './jpeg-image.js';
import { inspectPngContainer } from './png-image.js';
import { inspectWebpContainer } from './webp-image.js';
import type { ImageLimits } from '../service-types.js';

const PNG_SIGNATURE = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
const JPEG_SIGNATURE = Buffer.from([255, 216, 255]);
const inspectors = {
  'image/png': inspectPngContainer,
  'image/jpeg': inspectJpegContainer,
  'image/gif': inspectGifContainer,
  'image/webp': inspectWebpContainer,
};

/** Hint for model display only. The standalone file and its identity
 * are independent of the background used by the viewing application. */
export function mayNeedBackground(data: Buffer, mediaType: ImageMediaType) {
  return mediaType !== 'image/jpeg' && inspectors[mediaType](data)?.staticAlpha === true;
}

export interface OriginalImageInfo {
  mediaType: ImageMediaType;
  width: number;
  height: number;
  sourceWidth: number;
  sourceHeight: number;
  frames: number;
  orientation?: number;
  defaultIsFirstFrame?: boolean;
}

export function sniffOriginalImageMediaType(data: Buffer): ImageMediaType | undefined {
  if (data.subarray(0, 8).equals(PNG_SIGNATURE)) return 'image/png';
  if (data.subarray(0, 3).equals(JPEG_SIGNATURE)) return 'image/jpeg';
  const gif = data.toString('latin1', 0, 6);
  if (gif === 'GIF87a' || gif === 'GIF89a') return 'image/gif';
  if (data.toString('latin1', 0, 4) === 'RIFF' && data.toString('latin1', 8, 12) === 'WEBP') return 'image/webp';
}

function normalizedDeclaration(value?: string): string | undefined {
  const mediaType = value?.split(';', 1)[0]?.trim().toLowerCase();
  switch (mediaType) {
    case 'application/octet-stream':
    case 'binary/octet-stream':
    case '': return;
    case 'image/jpg':
    case 'image/pjpeg': return 'image/jpeg';
    case 'image/apng':
    case 'image/x-png': return 'image/png';
    default: return mediaType;
  }
}

export function inspectOriginalImage(data: Buffer, limits: ImageLimits, declaredMediaType?: string): OriginalImageInfo | undefined {
  const mediaType = sniffOriginalImageMediaType(data), declared = normalizedDeclaration(declaredMediaType);
  if (!mediaType || (declared && declared !== mediaType)) return;
  const maxBytes = Math.min(limits.maxImageBytes ?? Infinity, limits.maxMessageImageBytes ?? Infinity);
  if (data.length > maxBytes) throw sizeBudgetError('Source image exceeds its byte budget', data.length, maxBytes, { stage: 'inspect' });
  const image = inspectors[mediaType](data);
  if (!image) return;
  const { width: sourceWidth, height: sourceHeight, orientation, staticAlpha: _alpha, ...facts } = image;
  if (Math.max(sourceWidth, sourceHeight) > (limits.maxImageDimension ?? Infinity) ||
      sourceWidth > (limits.maxImagePixels ?? Infinity) / sourceHeight) {
    throw new DocumentError('DOCUMENT_TOO_LARGE', 'Source image dimensions exceed its pixel or dimension budget.', {
      stage: 'inspect', width: sourceWidth, height: sourceHeight, maxImageDimension: limits.maxImageDimension, maxImagePixels: limits.maxImagePixels,
    });
  }
  const transposed = (orientation ?? 1) >= 5;
  return { ...facts, mediaType, sourceWidth, sourceHeight, width: transposed ? sourceHeight : sourceWidth,
    height: transposed ? sourceWidth : sourceHeight, ...(orientation !== undefined && { orientation }) };
}
