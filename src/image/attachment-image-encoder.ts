import type { ImageBackground } from '../resource-types.js';
import type { Sharp } from 'sharp';
import type { ImageMediaType } from '@deepseek-ai/dsh-attachment';
import { DocumentError } from '../errors.js';
import { inspectOriginalImage } from './original-image.js';
import { requireSharp } from './sharp-runtime.js';
import type { ImageLimits } from '../service-types.js';

const backgrounds = { white: '#ffffff', gray: '#888888', dark: '#202124' } as const;

// Transparent pixels may contain arbitrary RGB. Weigh only visible ink.
// A small premultiplied sample keeps the additional working set bounded.
async function chooseBackground(pipeline: Sharp): Promise<ImageBackground | undefined> {
  const preview = pipeline.clone().resize(192, 192, { fit: 'inside', withoutEnlargement: true }).ensureAlpha().raw();
  try {
    const { data, info } = await preview.toBuffer({ resolveWithObject: true });
    if (info.channels !== 4) return;
    let visible = 0, lights = 0, darks = 0, transparent = false;
    let exposed = 0, brightEdges = 0, darkEdges = 0;
    const stride = info.width * 4;
    for (let i = 0; i < data.length; i += 4) {
      const alpha = data[i + 3]!;
      if (alpha !== 255) transparent = true;
      if (!alpha) continue;
      const luma = (54 * data[i]! + 183 * data[i + 1]! + 19 * data[i + 2]!) / 256;
      visible += alpha;
      if (luma > 195) lights += alpha;
      if (luma < 72) darks += alpha;
      // Only the side facing transparency needs contrast with our matte.
      // A large filled node can otherwise hide the weight of thin arrows.
      const x = i % stride;
      const edge = alpha - Math.min(alpha,
        x ? data[i - 1]! : alpha, x + 4 < stride ? data[i + 7]! : alpha,
        i >= stride ? data[i - stride + 3]! : alpha, i + stride < data.length ? data[i + stride + 3]! : alpha);
      exposed += edge;
      if (luma > 195) brightEdges += edge;
      if (luma < 72) darkEdges += edge;
    }
    if (!transparent) return;
    const edges = exposed > 0;
    const weight = edges ? exposed : visible;
    // Even a short wire can be the only link between two large gates.
    // Use a neutral matte when the minority still has distinct edges.
    const light = edges ? brightEdges : lights, dark = edges ? darkEdges : darks;
    const minor = edges ? Math.min(8 * 255, weight * .05) : weight * .15;
    if (light > minor && dark > minor) return 'gray';
    if (light > weight * .15) return 'dark';
    return 'white';
  } finally { preview.destroy(); }
}

export async function encodeAttachmentImage(image: Buffer, mediaType: ImageMediaType,
  limits: ImageLimits & { maxImageBytes: number }, autoBackground = false) {
  const input = inspectOriginalImage(image, limits);
  if (!input) throw new DocumentError('DOCUMENT_INVALID_FORMAT', 'The attachment image has an invalid raster format.');
  const sharp = requireSharp({ stage: 'render' });
  const pipeline = sharp(image, { pages: 1, animated: false, failOn: 'error', limitInputPixels: limits.maxImagePixels })
    .autoOrient().toColourspace('srgb').timeout({ seconds: 15 });
  if (autoBackground && input.frames === 1 && input.defaultIsFirstFrame === undefined) {
    const background = await chooseBackground(pipeline);
    if (background) {
      pipeline.flatten({ background: backgrounds[background] });
      const result = await encodeRaster(pipeline, input.width, input.height, mediaType, limits.maxImageBytes);
      return { ...result, background };
    }
    if (input.mediaType === mediaType) {
      pipeline.destroy();
      return { image, width: input.width, height: input.height, frames: 1, orientation: input.orientation ?? 1 };
    }
  }
  if (mediaType === 'image/jpeg') pipeline.flatten({ background: backgrounds.white });
  return encodeRaster(pipeline, input.width, input.height, mediaType, limits.maxImageBytes);
}

export async function encodeRaster(pipeline: Sharp, width: number, height: number, mediaType: ImageMediaType, maxBytes: number) {
  switch (mediaType) {
    case 'image/jpeg': pipeline.jpeg(); break;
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
