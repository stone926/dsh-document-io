import type { PresentationFormat } from './document-formats.js';
import { aborted, DocumentError } from './errors.js';
import { officeError } from './office-errors.js';
import type { OfficeHost, OfficeHostBinding } from './office-host.js';
import { inspectOfficeLayoutInput } from './office-layout-input.js';
import { slideMappingError, sourceSlideMap } from './office-slide-map.js';
import type { OfficeSnapshot, ValidateOfficeInput } from './office-types.js';
import { inspectOriginalImage } from './original-image.js';

interface PaintSlideOptions {
  host: OfficeHost;
  binding: OfficeHostBinding;
  snapshot: OfficeSnapshot;
  format: PresentationFormat;
  page?: number;
  dpi: number;
  maxInputBytes: number;
  maxBytes: number;
  maxPixels: number;
  maxDimension: number;
  validate: ValidateOfficeInput;
  signal: AbortSignal;
}

export async function paintOfficeSlide({ host, binding, snapshot, format, page: requestedPage, dpi, maxInputBytes, maxBytes, maxPixels,
  maxDimension, validate, signal }: PaintSlideOptions) {
  const stage = 'rasterize', backend = 'dsh-office-kit';
  const page = requestedPage ?? 1;
  let sourceMap: ReturnType<typeof sourceSlideMap> | undefined;
  let warnings: string[] = [];
  try {
    const pinned = await host.snapshotSource(snapshot, maxInputBytes, signal);
    const source = { key: pinned.key, version: pinned.version, async read(activeSignal: AbortSignal, providerLimit: number) {
      const limit = Math.min(maxInputBytes, providerLimit);
      const input = await pinned.read(activeSignal, limit);
      const checked = await inspectOfficeLayoutInput(input, format, activeSignal, limit, true, validate);
      sourceMap = sourceSlideMap(checked.inspection, format);
      if (requestedPage === undefined && sourceMap.count !== 1) throw new DocumentError('DOCUMENT_PAGE_REQUIRED',
        `Presentation has ${sourceMap.count} slides; specify page from 1 to ${sourceMap.count}.`, { stage, backend, reason: 'selector-required' });
      if (page > sourceMap.count) throw new DocumentError('DOCUMENT_PAGE_OUT_OF_RANGE', `Slide must be from 1 to ${sourceMap.count}.`, { stage, backend });
      warnings = checked.inspection?.warnings ?? [];
      return checked.read;
    } };
    const result = await binding.provider.renderImages({ extension: format, source, pages: [page], dpi, maxImages: 1,
      maxPixels, maxDimension, maxBytes }, signal);
    await host.assertCurrent(binding, signal);
    aborted(signal);
    if (!sourceMap || result?.pageCount !== sourceMap.count) throw slideMappingError();
    const image = result.images?.[0];
    if (result.images?.length !== 1 || result.dpi !== dpi || image?.page !== page
      || image.sheet !== undefined || image.range !== undefined || !(image.png instanceof Uint8Array)
      || image.png.byteLength > maxBytes || !Array.isArray(result.missingFonts) || !result.missingFonts.every(font => typeof font === 'string')) {
      throw new DocumentError('DOCUMENT_INVALID_OUTPUT', 'The Office renderer returned inconsistent slide image metadata.', { stage, backend, reason: 'invalid-output' });
    }
    const bytes = Buffer.from(image.png);
    const geometry = inspectOriginalImage(bytes, { maxImagePixels: maxPixels, maxImageDimension: maxDimension }, 'image/png');
    if (!geometry || geometry.frames !== 1 || geometry.width !== image.width || geometry.height !== image.height) {
      throw new DocumentError('DOCUMENT_INVALID_OUTPUT', 'The Office slide PNG does not match the reported dimensions.', { stage, backend, reason: 'invalid-output' });
    }
    return { image: bytes, page, width: geometry.width, height: geometry.height, count: sourceMap.count,
      hidden: sourceMap.hidden.includes(page), warnings, missingFonts: result.missingFonts };
  } catch (error) { throw officeError(error, backend, stage, signal); }
}
