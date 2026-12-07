import type { PresentationFormat } from './document-formats.js';
import { aborted, DocumentError } from './errors.js';
import { allImagePages } from './export-options.js';
import { officeError } from './office-errors.js';
import { OFFICE_RENDER_MAX_DIMENSION, OFFICE_RENDER_MAX_IMAGES, OFFICE_RENDER_MAX_PIXELS, type OfficeHost, type OfficeHostBinding } from './office-host.js';
import { inspectOfficeLayoutInput } from './office-layout-input.js';
import { slideMappingError, sourceSlideMap } from './office-slide-map.js';
import type { OfficeSnapshot, ValidateOfficeInput } from './office-types.js';
import { inspectOriginalImage } from './original-image.js';

interface PaintSlidesOptions {
  host: OfficeHost;
  binding: OfficeHostBinding;
  snapshot: OfficeSnapshot;
  format: PresentationFormat;
  pages: readonly number[] | 'all';
  requirePageOnMultiple?: boolean;
  dpi: number;
  maxInputBytes: number;
  maxImages: number;
  maxSingleBytes: number;
  maxTotalBytes: number;
  maxPixels: number;
  maxDimension: number;
  validate: ValidateOfficeInput;
  signal: AbortSignal;
}

export interface PaintedOfficeSlide {
  image: Buffer;
  page: number;
  width: number;
  height: number;
  hidden: boolean;
}

export interface PaintedOfficeSlidesResult {
  slides: PaintedOfficeSlide[];
  count: number;
  dpi: number;
  warnings: string[];
  missingFonts: string[];
}

export async function paintOfficeSlides({
  host, binding, snapshot, format, pages: requestedPages, requirePageOnMultiple = false, dpi, maxInputBytes,
  maxImages, maxSingleBytes, maxTotalBytes, maxPixels, maxDimension, validate, signal,
}: PaintSlidesOptions): Promise<PaintedOfficeSlidesResult> {
  const stage = 'rasterize', backend = 'dsh-office-kit';
  let sourceMap: ReturnType<typeof sourceSlideMap> | undefined;
  let targetPages: number[] | undefined;
  let warnings: string[] = [];
  if (Array.isArray(requestedPages)) {
    if (!requestedPages.length || requestedPages.length > maxImages) {
      throw new DocumentError('DOCUMENT_TOO_LARGE',
        `Selected ${requestedPages.length} slides, exceeding the ${maxImages}-image limit per read. Specify fewer pages.`,
        { stage, backend, reason: 'output-too-large' });
    }
  }
  try {
    const pinned = await host.snapshotSource(snapshot, maxInputBytes, signal);
    const source = { key: pinned.key, version: pinned.version, async read(activeSignal: AbortSignal, providerLimit: number) {
      const limit = Math.min(maxInputBytes, providerLimit);
      const input = await pinned.read(activeSignal, limit);
      const checked = await inspectOfficeLayoutInput(input, format, activeSignal, limit, true, validate);
      sourceMap = sourceSlideMap(checked.inspection, format);
      if (requestedPages === 'all') {
        if (requirePageOnMultiple && sourceMap.count !== 1) {
          throw new DocumentError('DOCUMENT_PAGE_REQUIRED',
            `Presentation has ${sourceMap.count} slides; specify pages from 1 to ${sourceMap.count}.`, { stage, backend, reason: 'selector-required' });
        }
        targetPages = allImagePages(sourceMap.count, maxImages, 'render');
      } else {
        const outOfRange = requestedPages.find(page => page < 1 || page > sourceMap!.count);
        if (outOfRange !== undefined) {
          throw new DocumentError('DOCUMENT_PAGE_OUT_OF_RANGE', `Slide must be from 1 to ${sourceMap.count}.`, { stage, backend });
        }
        targetPages = [...requestedPages];
      }
      warnings = checked.inspection?.warnings ?? [];
      return checked.read;
    } };
    const result = await binding.provider.renderImages({
      extension: format,
      source,
      ...(requestedPages === 'all' ? {} : { pages: requestedPages }),
      dpi,
      maxImages: Math.min(maxImages, OFFICE_RENDER_MAX_IMAGES),
      maxPixels: Math.min(maxPixels, OFFICE_RENDER_MAX_PIXELS),
      maxDimension: Math.min(maxDimension, OFFICE_RENDER_MAX_DIMENSION),
      maxBytes: maxTotalBytes,
    }, signal);
    await host.assertCurrent(binding, signal);
    aborted(signal);
    if (!sourceMap || !targetPages || result?.pageCount !== sourceMap.count) throw slideMappingError();
    if (!Array.isArray(result.images) || result.images.length !== targetPages.length || result.dpi !== dpi
      || !Array.isArray(result.missingFonts) || !result.missingFonts.every(font => typeof font === 'string')) {
      throw new DocumentError('DOCUMENT_INVALID_OUTPUT', 'The Office renderer returned inconsistent slide image metadata.', { stage, backend, reason: 'invalid-output' });
    }
    let totalBytes = 0;
    const slides: PaintedOfficeSlide[] = [];
    for (let index = 0; index < targetPages.length; index++) {
      const expectedPage = targetPages[index]!;
      const image = result.images[index];
      if (!image || image.page !== expectedPage || image.sheet !== undefined || image.range !== undefined
        || !(image.png instanceof Uint8Array)) {
        throw new DocumentError('DOCUMENT_INVALID_OUTPUT', 'The Office renderer returned inconsistent slide image metadata.', { stage, backend, reason: 'invalid-output' });
      }
      if (image.png.byteLength > maxSingleBytes) {
        throw new DocumentError('DOCUMENT_TOO_LARGE',
          `Rendered slide ${expectedPage} exceeds the ${maxSingleBytes}-byte single-image limit; lower dpi or select a smaller page.`,
          { stage, backend, reason: 'output-too-large' });
      }
      totalBytes += image.png.byteLength;
      if (totalBytes > maxTotalBytes) {
        throw new DocumentError('DOCUMENT_TOO_LARGE',
          `Rendered slides exceed the ${maxTotalBytes}-byte total image budget; select fewer pages or lower dpi.`,
          { stage, backend, reason: 'output-too-large' });
      }
      const bytes = Buffer.from(image.png);
      const geometry = inspectOriginalImage(bytes, { maxImagePixels: maxPixels, maxImageDimension: maxDimension }, 'image/png');
      if (!geometry || geometry.frames !== 1 || geometry.width !== image.width || geometry.height !== image.height) {
        throw new DocumentError('DOCUMENT_INVALID_OUTPUT', 'The Office slide PNG does not match the reported dimensions.', { stage, backend, reason: 'invalid-output' });
      }
      slides.push({
        image: bytes,
        page: expectedPage,
        width: geometry.width,
        height: geometry.height,
        hidden: sourceMap.hidden.includes(expectedPage),
      });
    }
    return { slides, count: sourceMap.count, dpi: result.dpi, warnings, missingFonts: [...result.missingFonts] };
  } catch (error) { throw officeError(error, backend, stage, signal); }
}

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

export async function paintOfficeSlide(options: PaintSlideOptions) {
  const { page: requestedPage, maxBytes, ...rest } = options;
  const painted = await paintOfficeSlides({
    ...rest,
    pages: requestedPage === undefined ? 'all' : [requestedPage],
    requirePageOnMultiple: requestedPage === undefined,
    maxImages: 1,
    maxSingleBytes: maxBytes,
    maxTotalBytes: maxBytes,
  });
  const first = painted.slides[0]!;
  return {
    image: first.image,
    page: first.page,
    width: first.width,
    height: first.height,
    count: painted.count,
    hidden: first.hidden,
    warnings: painted.warnings,
    missingFonts: painted.missingFonts,
  };
}
