import type { WordFormat, WorkbookFormat, PresentationFormat } from './document-formats.js';
import type { NormalizedOfficeFormat, OfficeSourceRead } from './office-types.js';

export interface OfficeHostSource {
  key: string;
  version: string;
  bytes?: number;
  read: OfficeSourceRead;
}

type OfficeFormat = WordFormat | WorkbookFormat | PresentationFormat;
interface Input { source: OfficeHostSource; extension: OfficeFormat }
interface FileRequest extends Input { format: NormalizedOfficeFormat; output: { owner: string; name: string } }
interface FileResult { path: string; bytes: number; missingFonts: string[] }
interface WorksheetRequest extends Input {
  extension: WorkbookFormat; sheet: string; range: string; dpi: number;
  maxImages: number; maxPixels: number; maxDimension: number; maxBytes: number;
}
interface SlideRequest extends Input {
  extension: PresentationFormat; pages: readonly number[]; dpi: number;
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
  convertTo(request: FileRequest, signal?: AbortSignal): Promise<FileResult>;
  recalculate(request: FileRequest & { extension: 'xlsx'; format: 'xlsx' }, signal?: AbortSignal): Promise<FileResult>;
  renderImages(request: WorksheetRequest | SlideRequest, signal?: AbortSignal): Promise<ImagesResult>;
}
