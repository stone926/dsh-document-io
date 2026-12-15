import { DocumentError, aborted, memoryFailure } from '../errors.js';
import type { FontCatalog } from '../font/font-catalog.js';
import type { MetafileFontReport } from './office-gdi-fonts.js';
import { emfToSvg } from './office-metafile-emf-svg.js';
import { wmfToSvg } from './office-metafile-wmf-svg.js';
import { requireSharp } from '../image/sharp-runtime.js';

export const crossPlatformMetafileBackend = 'metafile-svg/v3';

export interface MetafileSvgOptions {
  bounds?: readonly number[];
  catalog?: FontCatalog;
  signal?: AbortSignal;
}

export async function renderMetafileToSvg(
  data: Buffer,
  width: number,
  height: number,
  options: MetafileSvgOptions = {},
): Promise<{ svg: string; fontReport: MetafileFontReport }> {
  aborted(options.signal);
  const isEmf = data.length >= 44 && data.readUInt32LE(0) === 1 && data.toString('latin1', 40, 44) === ' EMF';
  return isEmf
    ? emfToSvg(data, width, height, options)
    : wmfToSvg(data, width, height, options);
}

export async function rasterizeMetafileSvg(
  data: Buffer,
  width: number,
  height: number,
  maxBytes: number,
  options: MetafileSvgOptions = {},
): Promise<{ png: Buffer; fontReport: MetafileFontReport }> {
  aborted(options.signal);
  const sharp = requireSharp({ stage: 'render' }, options.signal);
  const { svg, fontReport } = await renderMetafileToSvg(data, width, height, options);
  aborted(options.signal);
  try {
    const png = await sharp(Buffer.from(svg, 'utf8'), {
      limitInputPixels: Math.max(width * height * 2, 16_000_000),
      density: 96,
    })
      .resize(width, height, { fit: 'fill' })
      .ensureAlpha()
      .toColourspace('srgb')
      .png({ compressionLevel: 3, adaptiveFiltering: true })
      .toBuffer();
    aborted(options.signal);
    if (png.length > maxBytes) {
      throw new DocumentError('DOCUMENT_TOO_LARGE', 'Static image byte budget exceeded.', { stage: 'render' });
    }
    return { png, fontReport };
  } catch (error) {
    aborted(options.signal);
    const exhausted = memoryFailure(error);
    if (exhausted) throw exhausted;
    if (error instanceof DocumentError) throw error;
    throw new DocumentError('DOCUMENT_RENDER_FAILED', 'Cross-platform metafile renderer could not rasterize the SVG.', {
      stage: 'render', reason: 'metafile-svg-raster-failed',
    });
  }
}
