import type { Sharp } from 'sharp';
import type { ImageMediaType } from '@deepseek-ai/dsh-attachment';
import { DocumentError } from '../errors.js';
import { inspectOriginalImage } from './original-image.js';
import { requireSharp } from './sharp-runtime.js';
import type { ImageLimits } from '../service-types.js';

export async function encodeAttachmentImage(image: Buffer, mediaType: ImageMediaType, limits: ImageLimits & { maxImageBytes: number }) {
  const input = inspectOriginalImage(image, limits);
  if (!input) throw new DocumentError('DOCUMENT_INVALID_FORMAT', 'The attachment image has an invalid raster format.');
  const sharp = requireSharp({ stage: 'render' });
  const pipeline = sharp(image, { pages: 1, animated: false, failOn: 'error', limitInputPixels: limits.maxImagePixels })
    .autoOrient().toColourspace('srgb').timeout({ seconds: 15 });
  return encodeRaster(pipeline, input.width, input.height, mediaType, limits.maxImageBytes);
}

export async function encodeRaster(pipeline: Sharp, width: number, height: number, mediaType: ImageMediaType, maxBytes: number) {
  switch (mediaType) {
    case 'image/jpeg': pipeline.flatten({ background: '#ffffff' }).jpeg(); break;
    case 'image/png': pipeline.png(); break;
    case 'image/webp': pipeline.webp(); break;
    case 'image/gif': pipeline.gif(); break;
  }
  const chunks: Buffer[] = [];
  let length = 0;
  try {
    for await (const chunk of pipeline) {
      length += chunk.length;
      if (length > maxBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Encoded attachment exceeds the image byte budget.');
      chunks.push(chunk);
    }
  } finally { pipeline.destroy(); }
  return { image: Buffer.concat(chunks, length), width, height, orientation: 1, frames: 1 };
}
