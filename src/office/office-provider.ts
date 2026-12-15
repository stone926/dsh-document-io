import type {
  OfficeConversionExportFormat,
  OfficeFormat,
  PresentationFormat,
  RecalculationExportFormat,
  WorkbookFormat,
} from '../document-formats.js';
import type { OfficeSourceRead } from './office-types.js';

export interface OfficeHostSource {
  key: string;
  version: string;
  bytes?: number;
  read: OfficeSourceRead;
}

interface Input { source: OfficeHostSource; extension: OfficeFormat }
interface ConversionRequest extends Input {
  format: OfficeConversionExportFormat;
  output: { owner: string; name: string };
}
interface RecalculationRequest extends Input {
  extension: WorkbookFormat;
  format: RecalculationExportFormat;
  output: { owner: string; name: string };
}
export interface OfficeProviderFileResult {
  path: string;
  bytes: number;
  pageCount?: number;
  missingFonts: string[];
}
interface WorksheetRequest extends Input {
  extension: WorkbookFormat; sheet?: string; range?: string; dpi: number;
  maxImages: number; maxPixels: number; maxDimension: number; maxBytes: number;
}
interface SlideRequest extends Input {
  extension: PresentationFormat | 'doc' | 'docx'; pages?: readonly number[]; dpi: number;
  maxImages: number; maxPixels: number; maxDimension: number; maxBytes: number;
}
interface ImagesResult {
  images: readonly { png: Uint8Array; width: number; height: number; sheet?: string; range?: string; page?: number }[];
  pageCount: number; dpi: number; missingFonts: string[];
}
export interface HostPdf { pdf: Uint8Array; cacheKey: string; generation: string; missingFonts: string[] }

export interface OfficeProvider {
  readonly generation?: string;
  readonly outputDirectory?: string;
  getGeneration?(signal: AbortSignal): string;
  convert(request: Input & { priority: 'foreground' }, signal?: AbortSignal): Promise<HostPdf>;
  convertTo(request: ConversionRequest, signal?: AbortSignal): Promise<OfficeProviderFileResult>;
  recalculate(request: RecalculationRequest, signal?: AbortSignal): Promise<OfficeProviderFileResult>;
  renderImages(request: WorksheetRequest | SlideRequest, signal?: AbortSignal): Promise<ImagesResult>;
}
