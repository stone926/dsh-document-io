import { createHash } from 'node:crypto';
import { extname } from 'node:path';
import { DEFAULT_CONFIG } from './config.js';
import { DocumentError, aborted } from './errors.js';
import { officeError } from './office-errors.js';
import { officeFingerprint, type OfficeHost } from './office-host.js';
import { checkRangeRuntime } from './office-range-compatibility.js';
import { normalizeSelection } from './selection.js';
import type { ImageLimits } from './service-types.js';
import type { OfficeSnapshot } from './office-types.js';

interface RangeRendererOptions {
  host?: OfficeHost; enabled?: boolean;
  maxInputBytes?: number; maxOutputBytes?: number; maxImagePixels?: number; maxImageDimension?: number;
  renderDpi?: number; maxRangeCells?: number;
}
interface RangeRenderOptions {
  sheet?: string; range?: string; signal?: AbortSignal; imageLimits?: ImageLimits;
  dpi?: number; format?: string; expectedGeneration?: string;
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

export class OfficeRangeRenderer {
  private readonly host?: OfficeHost;
  private readonly enabled: boolean;
  private readonly maxInputBytes: number;
  private readonly maxOutputBytes: number;
  private readonly maxImagePixels: number;
  private readonly maxImageDimension: number;
  private readonly renderDpi: number;
  private readonly maxRangeCells: number;

  constructor({ host, enabled = DEFAULT_CONFIG.enableWorksheetRangeImages, maxInputBytes = 64 * 1024 * 1024,
    maxOutputBytes = 8 * 1024 * 1024, maxImagePixels = 16777216, maxImageDimension = 8192, renderDpi = 144, maxRangeCells = 2000000 }: RangeRendererOptions = {}) {
    this.host = host;
    this.enabled = enabled;
    this.maxInputBytes = maxInputBytes;
    this.maxOutputBytes = maxOutputBytes;
    this.maxImagePixels = Math.min(maxImagePixels, 16777216);
    this.maxImageDimension = maxImageDimension;
    this.renderDpi = renderDpi;
    this.maxRangeCells = maxRangeCells;
  }

  private async bind(signal?: AbortSignal, expectedGeneration?: string) {
    aborted(signal);
    if (!this.enabled) throw failure('worksheet-render-unavailable', 'Worksheet range images are disabled in this profile.', 'DOCUMENT_BACKEND_UNAVAILABLE');
    const host = this.host;
    if (!host) throw failure('worksheet-render-unavailable', 'Worksheet range images require the shared DSH Office Kit service.', 'DOCUMENT_BACKEND_UNAVAILABLE');
    const compatibility = checkRangeRuntime();
    if (!compatibility.supported) throw new DocumentError('DOCUMENT_BACKEND_UNAVAILABLE',
      `Worksheet range runtime is incompatible with the supported policy (${compatibility.mismatches.join(', ')}).`,
      { backend, stage, reason: 'worksheet-render-unavailable', compatibility });
    const binding = await host.bind('renderImages', signal);
    if (expectedGeneration !== undefined && binding.generation !== expectedGeneration) throw new DocumentError(
      'DOCUMENT_BACKEND_CHANGED', 'The shared DSH Office Kit service changed during worksheet rendering. Retry the request.',
      { backend, stage, reason: 'backend-changed', retryable: true });
    const health = { backend, generation: binding.generation, worksheetRangeImages: 'supported', compatibility,
      fingerprint: officeFingerprint([binding.fingerprint, 'office-range-4', compatibility.policy, compatibility.actual]) };
    return { host, binding, health };
  }

  async health(signal?: AbortSignal) { return (await this.bind(signal)).health; }

  async assertGeneration(generation: string, signal?: AbortSignal) {
    await this.bind(signal, generation);
  }

  async render(snapshot: OfficeSnapshot, { sheet, range, signal, imageLimits = {}, dpi = this.renderDpi,
    format = 'xlsx', expectedGeneration }: RangeRenderOptions = {}): Promise<OfficeRangeResult> {
    const selection = normalizeSelection(format, { sheet, range }, { maxRangeCells: this.maxRangeCells });
    if (!selection?.sheet || !selection.range) throw failure('selector-required', 'Worksheet range images require both exact sheet and closed A1 range.', 'INVALID_ARGS');
    if (!Number.isSafeInteger(dpi) || dpi < 24 || dpi > 600) throw failure('range-invalid', 'Worksheet raster DPI must be an integer from 24 to 600.', 'INVALID_ARGS');
    const maxPixels = Math.min(this.maxImagePixels, imageLimits.maxImagePixels ?? this.maxImagePixels);
    const maxDimension = Math.min(this.maxImageDimension, imageLimits.maxImageDimension ?? this.maxImageDimension, 16384);
    const maxBytes = Math.min(this.maxOutputBytes, imageLimits.maxImageBytes ?? this.maxOutputBytes, imageLimits.maxMessageImageBytes ?? this.maxOutputBytes);
    if (![maxPixels, maxDimension, maxBytes].every(value => Number.isSafeInteger(value) && value > 0)) throw failure('range-invalid', 'Worksheet image budgets must be positive integers.', 'INVALID_ARGS');
    const extension = extname(snapshot.file).slice(1).toLowerCase();
    if (extension !== 'xlsx' && extension !== 'xls') throw failure('invalid-document', 'The prepared worksheet input must be an XLSX or XLS workbook.');
    const { host, binding, health } = await this.bind(signal, expectedGeneration);
    try {
      let verifiedSource = false;
      const source = await host.snapshotSource(snapshot, this.maxInputBytes, signal, () => { verifiedSource = true; });
      const nativeRange = selection.range.includes(':') ? selection.range : `${selection.range}:${selection.range}`;
      const result = await binding.provider.renderImages({ extension, source, sheet: selection.sheet, range: nativeRange,
        dpi, maxImages: 1, maxPixels, maxDimension, maxBytes }, signal);
      await host.assertCurrent(binding, signal);
      aborted(signal);
      if (!verifiedSource) throw failure('invalid-output', 'Worksheet image was returned without reading the prepared workbook.');
      if (!result || result.dpi !== dpi || !Number.isSafeInteger(result.pageCount) || result.pageCount < 1 ||
          !Array.isArray(result.images) || !Array.isArray(result.missingFonts) || !result.missingFonts.every(font => typeof font === 'string')) {
        throw failure('invalid-output', 'The shared DSH Office Kit service returned invalid worksheet image metadata.');
      }
      if (result.images.length > 1) throw failure('range-too-large', 'The selected worksheet range does not fit one image; choose a smaller range.', 'DOCUMENT_TOO_LARGE');
      const record = result.images[0];
      if (!record || record.page !== undefined || record.sheet !== selection.sheet || record.range !== nativeRange ||
          !Number.isSafeInteger(record.width) || !Number.isSafeInteger(record.height) || record.width <= 0 || record.height <= 0 || !(record.png instanceof Uint8Array)) {
        throw failure('invalid-output', 'The shared DSH Office Kit service returned an inconsistent worksheet selection or PNG.');
      }
      const { width, height } = record;
      if (width > maxDimension || height > maxDimension || width * height > maxPixels || record.png.byteLength > maxBytes) {
        throw failure('range-too-large', 'Worksheet range exceeds the one-image output budget; choose a smaller range.', 'DOCUMENT_TOO_LARGE');
      }
      const image = readPng(record.png, width, height);
      const sourceSha256 = snapshot.hash;
      return { image, width, height, dpi, sheet: selection.sheet, range: selection.range,
        pageKind: 'worksheet-range', coordinateSpace: 'worksheet-cell', sourceSha256,
        imageSha256: createHash('sha256').update(image).digest('hex'), renderer: 'dsh-office-kit-range',
        renderFingerprint: officeFingerprint([health.fingerprint, sourceSha256, extension, selection, dpi, maxPixels, maxDimension, maxBytes]),
        representation: 'saved-workbook-grid', missingFonts: [...result.missingFonts], warnings: [
          ...(result.missingFonts.length ? ['Office range renderer reports missing fonts; glyphs and layout may differ.'] : []),
          'Saved workbook grid view; imported formula display may differ from stored cached values.',
          ...(extension === 'xls' ? ['Binary missingFonts does not establish font completeness.'] : [])] };
    } catch (error) {
      aborted(signal);
      const code = error && typeof error === 'object' && 'code' in error ? error.code : undefined;
      if (code === 'output-too-large') throw failure('range-too-large', 'Worksheet range exceeds the one-image output budget; choose a smaller range.', 'DOCUMENT_TOO_LARGE');
      if (code === 'invalid-request') throw failure('range-invalid', 'The Office renderer rejected the requested worksheet range.', 'INVALID_ARGS');
      throw officeError(error, backend, stage, signal);
    }
  }
}
