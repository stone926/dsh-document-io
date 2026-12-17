import type { OverlayOptions } from 'sharp';
import displayWidth from 'string-width';
import type { ImageMediaType } from '@deepseek-ai/dsh-attachment';
import { DocumentError } from '../errors.js';
import { escapeHtml } from '../resource-projection-utils.js';
import { encodeRaster } from './attachment-image-encoder.js';
import { inspectOriginalImage } from './original-image.js';
import { requireSharp } from './sharp-runtime.js';

export interface OverviewRequest {
  panels: { image: Uint8Array; caption: string }[];
  maxImageDimension: number;
  maxImagePixels: number;
  maxImageBytes: number;
}

const GAP = 4;
const BAND = 26;

// Choose a row-major grid that retains the largest common scale. Reserve the
// caption band before sizing the artwork; never crop a tile or enlarge a page.
function layout(n: number, width: number, height: number, limits: OverviewRequest) {
  const { maxImageDimension, maxImagePixels } = limits;
  let best: { columns: number; width: number; height: number; tileWidth: number; tileHeight: number; scale: number } | undefined;
  for (let columns = 1; columns <= n; columns++) {
    const rows = Math.ceil(n / columns);
    const scale = Math.min(1, maxImageDimension / (columns * (width + GAP)),
      maxImageDimension / (rows * (height + BAND + GAP)),
      Math.sqrt(maxImagePixels / (rows * columns * (width + GAP) * (height + BAND + GAP))));
    const w = Math.floor((width + GAP) * scale);
    const h = Math.floor((height + BAND + GAP) * scale);
    const tileWidth = w - GAP, tileHeight = h - BAND - GAP;
    if (tileWidth < 1 || tileHeight < 1) continue;
    const retained = Math.min(tileWidth / width, tileHeight / height);
    const aspect = Math.abs(Math.log(columns * w / (rows * h)));
    if (!best || retained > best.scale || (retained === best.scale && aspect < Math.abs(Math.log(best.width / best.height)))) {
      best = { columns, width: columns * w, height: rows * h, tileWidth, tileHeight, scale: retained };
    }
  }
  if (!best) throw new DocumentError('DOCUMENT_TOO_LARGE', 'The overview cannot fit the image limits. Request a single page or a smaller worksheet range.');
  return best;
}

function captionBar(caption: string, width: number) {
  const label = caption.replace(/[\p{Cc}\p{Cf}]/gu, ' ');
  const size = Math.max(1, Math.min(15, Math.floor((width - 14) / Math.max(1, displayWidth(label) * 0.65))));
  return Buffer.from(`<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${BAND}">`
    + `<rect width="100%" height="100%" fill="#24344b"/><text x="7" y="18" font-family="sans-serif" font-size="${size}" fill="white">${escapeHtml(label)}</text></svg>`);
}

// Runs in the same isolated worker as ordinary attachment transcoding.
export async function composeOverview(request: OverviewRequest, mediaType: ImageMediaType) {
  const sharp = requireSharp({ stage: 'render' });
  const inputs = request.panels.map(({ image, caption }) => {
    const buffer = Buffer.from(image.buffer, image.byteOffset, image.byteLength);
    const info = inspectOriginalImage(buffer, request);
    if (!info) throw new DocumentError('DOCUMENT_INVALID_FORMAT', 'The overview contains an invalid image.');
    return { buffer, caption, width: info.width, height: info.height };
  });
  const { width, height, tileWidth, tileHeight, columns } = layout(inputs.length,
    inputs.reduce((w, item) => Math.max(w, item.width, 14 + 10 * displayWidth(item.caption)), 200),
    inputs.reduce((h, item) => Math.max(h, item.height), 0), request);
  const layers: OverlayOptions[] = [];
  for (const [i, item] of inputs.entries()) {
    const left = (i % columns) * (tileWidth + GAP);
    const top = Math.floor(i / columns) * (tileHeight + BAND + GAP);
    layers.push({ input: captionBar(item.caption, tileWidth), left, top });
    const { data, info } = await sharp(item.buffer, { failOn: 'error', pages: 1, limitInputPixels: request.maxImagePixels })
      .autoOrient().resize(tileWidth, tileHeight, { fit: 'inside', withoutEnlargement: true })
      .timeout({ seconds: 15 }).png().toBuffer({ resolveWithObject: true });
    layers.push({ input: data, left: left + Math.floor((tileWidth - info.width) / 2),
      top: top + BAND + Math.floor((tileHeight - info.height) / 2) });
  }
  const canvas = sharp({ create: { width, height, channels: 3, background: '#ffffff' } })
    .composite(layers).timeout({ seconds: 15 });
  return encodeRaster(canvas, width, height, mediaType, request.maxImageBytes);
}
