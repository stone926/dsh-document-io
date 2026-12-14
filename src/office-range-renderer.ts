import { createHash } from 'node:crypto';
import { extname } from 'node:path';
import { DEFAULT_CONFIG, DEFAULT_HOST_MAX_READ_IMAGES, MAX_TOOL_RENDER_DPI, MIN_RENDER_DPI, validToolDpi } from './config.js';
import { PDF_PHYSICAL_MAX_DIMENSION } from './pdf-native-policy.js';
import { DocumentError, aborted } from './errors.js';
import { officeError } from './office-errors.js';
import { OFFICE_RENDER_MAX_DIMENSION, OFFICE_RENDER_MAX_IMAGES, OFFICE_RENDER_MAX_PIXELS, officeFingerprint, type OfficeHost } from './office-host.js';
import { normalizeSelection } from './selection.js';
import type { ImageLimits } from './service-types.js';
import type { OfficeSnapshot } from './office-types.js';

interface RangeRendererOptions {
  host?: OfficeHost; enabled?: boolean;
  maxInputBytes?: number; maxOutputBytes?: number; maxReadImages?: number; maxReadImageBytes?: number;
  maxImagePixels?: number; maxImageDimension?: number;
  renderDpi?: number; maxRangeCells?: number;
}
interface RangeRenderOptions {
  sheet?: string; range?: string; signal?: AbortSignal; imageLimits?: ImageLimits;
  dpi?: number; format?: string; expectedGeneration?: string;
  maxImages?: number; maxTotalBytes?: number;
}
export interface OfficeWorksheetAreaImage {
  image: Buffer; width: number; height: number; sheet: string; range: string; imageSha256: string;
}
export interface OfficeWorksheetAreasResult {
  images: OfficeWorksheetAreaImage[];
  pageCount: number;
  dpi: number;
  sheet?: string;
  range?: string;
  pageKind: 'worksheet-range';
  coordinateSpace: 'worksheet-cell';
  sourceSha256: string;
  renderer: string;
  renderFingerprint: string;
  representation: string;
  missingFonts: string[];
  warnings: string[];
}
export interface OfficeRangeResult {
  image: Buffer; width: number; height: number; dpi: number; sheet: string; range: string;
  pageKind: 'worksheet-range'; coordinateSpace: 'worksheet-cell'; sourceSha256: string; imageSha256: string;
  renderer: string; renderFingerprint: string; representation: string; missingFonts: string[]; warnings: string[];
}

const PNG_SIGNATURE = Buffer.from('89504e470d0a1a0a', 'hex');
const backend = 'dsh-office-kit';
const stage = 'rasterize';

function failure(reason: string, message: string, code = 'DOCUMENT_INVALID_OUTPUT') {
  return new DocumentError(code, message, { backend, stage, reason });
}

function readPng(bytes: Uint8Array, width: number, height: number) {
  const image = Buffer.from(bytes);
  if (image.length < 33 || !image.subarray(0, 8).equals(PNG_SIGNATURE) || image.readUInt32BE(8) !== 13 ||
      image.toString('ascii', 12, 16) !== 'IHDR' || image.readUInt32BE(16) !== width || image.readUInt32BE(20) !== height) {
    throw failure('invalid-output', 'Worksheet PNG does not match the reported image dimensions.');
  }
  return image;
}

function normalizeReturnedRange(range: string): string {
  const parts = range.split(':');
  return parts.length === 2 && parts[0] === parts[1] ? parts[0]! : range;
}

export class OfficeRangeRenderer {
  private readonly host?: OfficeHost;
  private readonly enabled: boolean;
  private readonly maxInputBytes: number;
  private readonly maxOutputBytes: number;
  private readonly maxReadImages: number;
  private readonly maxReadImageBytes: number;
  private readonly maxImagePixels: number;
  private readonly maxImageDimension: number;
  private readonly renderDpi: number;
  private readonly maxRangeCells: number;

  constructor({ host, enabled = DEFAULT_CONFIG.enableWorksheetRangeImages, maxInputBytes = DEFAULT_CONFIG.maxInputBytes,
    maxOutputBytes = DEFAULT_CONFIG.maxImageBytes, maxReadImages = DEFAULT_HOST_MAX_READ_IMAGES,
    maxReadImageBytes = DEFAULT_CONFIG.maxArtifactBytes, maxImagePixels = DEFAULT_CONFIG.maxImagePixels,
    maxImageDimension = PDF_PHYSICAL_MAX_DIMENSION, renderDpi = DEFAULT_CONFIG.renderDpi,
    maxRangeCells = DEFAULT_CONFIG.maxRangeCells }: RangeRendererOptions = {}) {
    this.host = host;
    this.enabled = enabled;
    this.maxInputBytes = maxInputBytes;
    this.maxOutputBytes = maxOutputBytes;
    this.maxReadImages = maxReadImages;
    this.maxReadImageBytes = maxReadImageBytes;
    this.maxImagePixels = maxImagePixels;
    this.maxImageDimension = maxImageDimension;
    this.renderDpi = renderDpi;
    this.maxRangeCells = maxRangeCells;
  }

  private async bind(signal?: AbortSignal, expectedGeneration?: string) {
    aborted(signal);
    if (!this.enabled) throw failure('worksheet-render-unavailable', 'Worksheet range images are disabled in this profile.', 'DOCUMENT_BACKEND_UNAVAILABLE');
    const host = this.host;
    if (!host) throw failure('worksheet-render-unavailable', 'Worksheet range images require the shared DSH Office Kit service.', 'DOCUMENT_BACKEND_UNAVAILABLE');
    const binding = await host.bind('renderImages', signal);
    if (expectedGeneration !== undefined && binding.generation !== expectedGeneration) throw new DocumentError(
      'DOCUMENT_BACKEND_CHANGED', 'The shared DSH Office Kit service changed during worksheet rendering. Retry the request.',
      { backend, stage, reason: 'backend-changed', retryable: true });
    const health = { backend, generation: binding.generation,
      fingerprint: officeFingerprint([binding.fingerprint, 'office-range-6']) };
    return { host, binding, health };
  }

  async health(signal?: AbortSignal) { return (await this.bind(signal)).health; }

  async assertGeneration(generation: string, signal?: AbortSignal) {
    await this.bind(signal, generation);
  }

  async renderAreas(snapshot: OfficeSnapshot, { sheet, range, signal, imageLimits = {}, dpi = this.renderDpi,
    format = 'xlsx', expectedGeneration, maxImages: requestedMaxImages, maxTotalBytes: requestedMaxTotalBytes }: RangeRenderOptions = {}): Promise<OfficeWorksheetAreasResult> {
    const selection = sheet !== undefined || range !== undefined
      ? normalizeSelection(format, { sheet, range }, { maxRangeCells: this.maxRangeCells })
      : undefined;
    if (!validToolDpi(dpi)) {
      throw failure('range-invalid', `Worksheet raster DPI must be an integer from ${MIN_RENDER_DPI} to ${MAX_TOOL_RENDER_DPI}.`, 'INVALID_ARGS');
    }
    const maxImages = Math.min(
      requestedMaxImages ?? this.maxReadImages,
      imageLimits.maxImagesPerMessage ?? this.maxReadImages,
    );
    const maxPixels = Math.min(this.maxImagePixels, imageLimits.maxImagePixels ?? this.maxImagePixels);
    const maxDimension = Math.min(this.maxImageDimension, imageLimits.maxImageDimension ?? this.maxImageDimension);
    const maxSingleBytes = Math.min(this.maxOutputBytes, imageLimits.maxImageBytes ?? this.maxOutputBytes, imageLimits.maxMessageImageBytes ?? this.maxOutputBytes);
    const maxTotalBytes = Math.min(
      requestedMaxTotalBytes ?? this.maxReadImageBytes,
      imageLimits.maxMessageImageBytes ?? this.maxReadImageBytes,
    );
    if (![maxImages, maxPixels, maxDimension, maxSingleBytes, maxTotalBytes].every(value => Number.isSafeInteger(value) && value > 0)) {
      throw failure('range-invalid', 'Worksheet image budgets must be positive integers.', 'INVALID_ARGS');
    }
    const extension = extname(snapshot.file).slice(1).toLowerCase();
    if (extension !== 'xlsx' && extension !== 'xls') throw failure('invalid-document', 'The prepared worksheet input must be an XLSX or XLS workbook.');
    const { host, binding, health } = await this.bind(signal, expectedGeneration);
    try {
      let verifiedSource = false;
      const source = await host.snapshotSource(snapshot, this.maxInputBytes, signal, () => { verifiedSource = true; });
      const nativeRange = selection?.range ? (selection.range.includes(':') ? selection.range : `${selection.range}:${selection.range}`) : undefined;
      const result = await binding.provider.renderImages({
        extension,
        source,
        ...(selection?.sheet !== undefined ? { sheet: selection.sheet } : {}),
        ...(nativeRange !== undefined ? { range: nativeRange } : {}),
        dpi,
        maxImages: Math.min(maxImages, OFFICE_RENDER_MAX_IMAGES),
        maxPixels: Math.min(maxPixels, OFFICE_RENDER_MAX_PIXELS),
        maxDimension: Math.min(maxDimension, OFFICE_RENDER_MAX_DIMENSION),
        maxBytes: maxTotalBytes,
      }, signal);
      await host.assertCurrent(binding, signal);
      aborted(signal);
      if (!verifiedSource) throw failure('invalid-output', 'Worksheet image was returned without reading the prepared workbook.');
      if (!result || result.dpi !== dpi || !Number.isSafeInteger(result.pageCount) || result.pageCount < 1 ||
          !Array.isArray(result.images) || result.images.length === 0 || !Array.isArray(result.missingFonts) || !result.missingFonts.every(font => typeof font === 'string')) {
        throw failure('invalid-output', 'The shared DSH Office Kit service returned invalid worksheet image metadata.');
      }
      if (result.images.length > maxImages) {
        throw failure('range-too-large', `The selected worksheet area produced ${result.images.length} images, exceeding the ${maxImages}-image limit; choose a smaller sheet or range, or lower dpi.`, 'DOCUMENT_TOO_LARGE');
      }
      const images: OfficeWorksheetAreaImage[] = [];
      let totalBytes = 0;
      for (const record of result.images) {
        if (!record || record.page !== undefined || typeof record.sheet !== 'string' || !record.sheet
          || (selection?.sheet !== undefined && record.sheet !== selection.sheet)
          || (record.range !== undefined && (typeof record.range !== 'string' || !record.range))
          || !Number.isSafeInteger(record.width) || !Number.isSafeInteger(record.height) || record.width <= 0 || record.height <= 0
          || !(record.png instanceof Uint8Array)) {
          throw failure('invalid-output', 'The shared DSH Office Kit service returned an inconsistent worksheet selection or PNG.');
        }
        if (nativeRange !== undefined && result.images.length === 1 && record.range !== nativeRange && record.range !== selection?.range) {
          throw failure('invalid-output', 'The shared DSH Office Kit service returned an inconsistent worksheet selection or PNG.');
        }
        const { width, height } = record;
        if (width > maxDimension || height > maxDimension || width * height > maxPixels || record.png.byteLength > maxSingleBytes) {
          throw failure('range-too-large', 'Worksheet image exceeds the single-image output budget; choose a smaller range or lower dpi.', 'DOCUMENT_TOO_LARGE');
        }
        totalBytes += record.png.byteLength;
        if (totalBytes > maxTotalBytes) {
          throw failure('range-too-large', 'Worksheet images exceed the total output byte budget; choose a smaller sheet or range, or lower dpi.', 'DOCUMENT_TOO_LARGE');
        }
        const image = readPng(record.png, width, height);
        const reportedRange = record.range ? normalizeReturnedRange(record.range) : (selection?.range ?? '');
        images.push({
          image,
          width,
          height,
          sheet: record.sheet,
          range: reportedRange,
          imageSha256: createHash('sha256').update(image).digest('hex'),
        });
      }
      const sourceSha256 = snapshot.hash;
      return {
        images,
        pageCount: result.pageCount,
        dpi,
        ...(selection?.sheet !== undefined ? { sheet: selection.sheet } : {}),
        ...(selection?.range !== undefined ? { range: selection.range } : {}),
        pageKind: 'worksheet-range',
        coordinateSpace: 'worksheet-cell',
        sourceSha256,
        renderer: 'dsh-office-kit-range',
        renderFingerprint: officeFingerprint([health.fingerprint, sourceSha256, extension, selection ?? null, dpi, maxImages, maxPixels, maxDimension, maxSingleBytes, maxTotalBytes]),
        representation: 'saved-workbook-grid',
        missingFonts: [...result.missingFonts],
        warnings: [
          ...(result.missingFonts.length ? [`Office range renderer reports missing fonts (${result.missingFonts.slice(0, 12).join(', ')}${result.missingFonts.length > 12 ? ` (+${result.missingFonts.length - 12} more)` : ''}); glyphs and layout may differ.`] : []),
          'Saved workbook grid view; imported formula display may differ from stored cached values.',
          ...(extension === 'xls' ? ['Binary missingFonts does not establish font completeness.'] : []),
        ],
      };
    } catch (error) {
      aborted(signal);
      const code = error && typeof error === 'object' && 'code' in error ? error.code : undefined;
      if (code === 'output-too-large') {
        throw failure('range-too-large', 'Worksheet area exceeds the image output budget; choose a smaller sheet or range, or lower dpi.', 'DOCUMENT_TOO_LARGE');
      }
      if (code === 'invalid-request') throw failure('range-invalid', 'The Office renderer rejected the requested worksheet range.', 'INVALID_ARGS');
      throw officeError(error, backend, stage, signal);
    }
  }

  async render(snapshot: OfficeSnapshot, options: RangeRenderOptions = {}): Promise<OfficeRangeResult> {
    const selection = normalizeSelection(options.format ?? 'xlsx', { sheet: options.sheet, range: options.range }, { maxRangeCells: this.maxRangeCells });
    if (!selection?.sheet || !selection.range) {
      throw failure('selector-required', 'Worksheet range images require both exact sheet and closed A1 range.', 'INVALID_ARGS');
    }
    const maxBytes = Math.min(this.maxOutputBytes, options.imageLimits?.maxImageBytes ?? this.maxOutputBytes, options.imageLimits?.maxMessageImageBytes ?? this.maxOutputBytes);
    const rendered = await this.renderAreas(snapshot, { ...options, maxImages: 1, maxTotalBytes: maxBytes });
    const first = rendered.images[0]!;
    return {
      image: first.image,
      width: first.width,
      height: first.height,
      dpi: rendered.dpi,
      sheet: selection.sheet,
      range: selection.range,
      pageKind: rendered.pageKind,
      coordinateSpace: rendered.coordinateSpace,
      sourceSha256: rendered.sourceSha256,
      imageSha256: first.imageSha256,
      renderer: rendered.renderer,
      renderFingerprint: rendered.renderFingerprint,
      representation: rendered.representation,
      missingFonts: rendered.missingFonts,
      warnings: rendered.warnings,
    };
  }
}
