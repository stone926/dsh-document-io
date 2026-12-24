import type { Sharp, SharpOptions } from 'sharp';
import { DocumentError, aborted, memoryFailure } from '../errors.js';
import { decodeBitmap } from './office-bitmap.js';
import type { MetafileFontReport } from './office-gdi-fonts.js';
import { emfPreviewData, placeableWmf, WindowsMetafileRenderer } from './office-metafile.js';
import { extractPlaceableWmfEmf } from './office-metafile-blip.js';
import { rasterizeMetafileSvg } from './office-metafile-svg.js';
import { displayWmf } from './office-wmf-charset.js';
import type { StaticImageReady } from './office-static-image.js';
import { requireSharp } from '../image/sharp-runtime.js';

export function isPngOf(bytes: Buffer, width: number, height: number): boolean {
  return bytes.length >= 24 && bytes.readUInt32BE(0) === 0x89504e47 && bytes.readUInt32BE(4) === 0x0d0a1a0a
    && bytes.readUInt32BE(8) === 13 && bytes.toString('ascii', 12, 16) === 'IHDR'
    && bytes.readUInt32BE(16) === width && bytes.readUInt32BE(20) === height;
}

export function undecodable(): never {
  throw new DocumentError('DOCUMENT_RENDER_FAILED', 'Saved image is not safely decodable by the static image backend.',
    { stage: 'render', reason: 'static-image-undecodable' });
}

export async function staticImageInput(data: Buffer, plan: StaticImageReady, maxPixels: number, orient: boolean,
  signal?: AbortSignal, renderer?: WindowsMetafileRenderer): Promise<{ open: () => Sharp; nativePng?: Buffer; fontReport?: MetafileFontReport }> {
  aborted(signal);
  const options: SharpOptions = { limitInputPixels: maxPixels, failOn: 'warning', pages: 1, animated: false };
  const load = () => requireSharp({ stage: 'render' }, signal);
  const metafile = () => {
    const extracted = plan.provenance.sourceContainer === 'placeable-wmf-embedded-emf' ? extractPlaceableWmfEmf(data)?.data ?? data : data;
    const source = (plan.provenance.previewRepair ? emfPreviewData(extracted) : extracted).subarray(0, plan.metafileEnd);
    return plan.provenance.sourceFormat === 'WMF' && plan.provenance.sourceContainer !== 'placeable-wmf-embedded-emf' ? displayWmf(source) : source;
  };
  try {
    if (plan.backend === 'bmp') {
      const sharp = load();
      const { pixels, width, height } = decodeBitmap(data, maxPixels);
      return { open: () => sharp(pixels, { ...options, raw: { width, height, channels: 4 } }).timeout({ seconds: 15 }) };
    }
    if (plan.backend === 'windows-gdiplus') {
      const input = () => plan.wmfBounds ? placeableWmf(metafile(), plan.wmfBounds) : metafile();
      const maxNativeBytes = 5 * plan.width * plan.height + 256 * 1024;
      const backend = renderer ?? new WindowsMetafileRenderer(signal);
      let png: Buffer;
      let fontReport: MetafileFontReport;
      try { ({ png, fontReport } = await backend.render(input, plan.width, plan.height, maxNativeBytes, String(plan.provenance.sourceSha256))); }
      finally { if (!renderer) backend.dispose(); }
      if (!isPngOf(png, plan.width, plan.height)) return undecodable();
      return { open: () => load()(png, options).timeout({ seconds: 15 }), nativePng: png, fontReport };
    }
    if (plan.backend === 'metafile-svg') {
      const source = metafile();
      const maxNativeBytes = 5 * plan.width * plan.height + 256 * 1024;
      const { png, fontReport } = await rasterizeMetafileSvg(source, plan.width, plan.height, maxNativeBytes, {
        bounds: plan.wmfBounds,
        signal,
      });
      if (!isPngOf(png, plan.width, plan.height)) return undecodable();
      return { open: () => load()(png, options).timeout({ seconds: 15 }), nativePng: png, fontReport };
    }
    const sharp = load();
    return { open: () => {
      const input = sharp(data, options).timeout({ seconds: 15 });
      return orient ? input.autoOrient() : input;
    } };
  } catch (error) {
    aborted(signal);
    const exhausted = memoryFailure(error);
    if (exhausted) throw exhausted;
    if (error instanceof DocumentError) throw error;
    return undecodable();
  }
}

export async function encodeStaticPng(input: Sharp, width: number, height: number, maxBytes: number, signal?: AbortSignal): Promise<Buffer> {
  const chunks: Buffer[] = [];
  let total = 0;
  const stream = input.toColourspace('srgb').png({ compressionLevel: 3, adaptiveFiltering: true });
  try {
    for await (const piece of stream) {
      aborted(signal);
      const chunk = Buffer.isBuffer(piece) ? piece : Buffer.from(piece as Uint8Array);
      total += chunk.length;
      if (total > maxBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Static image byte budget exceeded.', { stage: 'render' });
      chunks.push(chunk);
    }
  } catch (error) {
    const exhausted = memoryFailure(error);
    if (exhausted) throw exhausted;
    if (error instanceof DocumentError) throw error;
    return undecodable();
  } finally { stream.destroy(); }
  const png = chunks.length === 1 ? chunks[0]! : Buffer.concat(chunks, total);
  if (!isPngOf(png, width, height)) return undecodable();
  return png;
}
