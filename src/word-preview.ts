import sharp from 'sharp';
import { DocumentError } from './errors.js';

export interface WordPreviewPlan { width: number; height: number; maxImagePixels: number; maxImageBytes: number }

function undecodable(): never {
  throw new DocumentError('DOCUMENT_RENDER_FAILED', 'Saved image is not safely decodable by the static image backend.',
    { stage: 'render', reason: 'word-image-undecodable' });
}

export function isPngOf(bytes: Buffer, width: number, height: number): boolean {
  return bytes.length >= 24 && bytes.readUInt32BE(0) === 0x89504e47 && bytes.readUInt32BE(4) === 0x0d0a1a0a
    && bytes.readUInt32BE(16) === width && bytes.readUInt32BE(20) === height;
}

export async function rasterWordPreview(image: Buffer, plan: WordPreviewPlan): Promise<Buffer> {
  const chunks: Buffer[] = [];
  let total = 0;
  let stream: ReturnType<typeof sharp> | undefined;
  try {
    stream = sharp(image, { limitInputPixels: plan.maxImagePixels, failOn: 'error', pages: 1, animated: false })
      .timeout({ seconds: 30 }).toColourspace('srgb').png();
    for await (const piece of stream) {
      const chunk = Buffer.from(piece as Uint8Array);
      total += chunk.length;
      if (total > plan.maxImageBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Word static image byte budget exceeded.', { stage: 'render' });
      chunks.push(chunk);
    }
  } catch (error) {
    if (error instanceof DocumentError) throw error;
    undecodable();
  } finally { stream?.destroy(); }
  const png = Buffer.concat(chunks, total);
  if (!isPngOf(png, plan.width, plan.height)) undecodable();
  return png;
}
