import { DEFAULT_CONFIG, MIN_LINE_WIDTH } from './config.js';
import { DocumentError } from './errors.js';
import type { DocumentConfig } from './service-types.js';

export type PdfNativeConfig = Partial<Pick<DocumentConfig,
  'pdfPageCacheMemoryMb' | 'workerIdleMs' | 'maxPdfAttachmentTextBytes' | 'maxPdfPageImages' | 'pdfGlyphRunMin' | 'pdfPagesPerWorker' | 'pdfMaxWorkers' | 'maxPdfStructureNodes' | 'maxPdfStructureDepth' | 'maxPdfStructureBytes' |
  'maxInputBytes' | 'maxDocumentPages' | 'maxArtifactBytes' | 'maxViewBytes' | 'readMaxLineLength' | 'lineWidth' | 'maxXmlTextChars'>> & {
  maxLineChars?: number;
};

export function pdfStructurePolicy(config: PdfNativeConfig) {
  return {
    maxPdfAttachmentTextBytes: config.maxPdfAttachmentTextBytes ?? DEFAULT_CONFIG.maxPdfAttachmentTextBytes,
    maxPdfPageImages: config.maxPdfPageImages ?? DEFAULT_CONFIG.maxPdfPageImages,
    maxPdfStructureNodes: config.maxPdfStructureNodes ?? DEFAULT_CONFIG.maxPdfStructureNodes,
    maxPdfStructureDepth: config.maxPdfStructureDepth ?? DEFAULT_CONFIG.maxPdfStructureDepth,
    maxPdfStructureBytes: config.maxPdfStructureBytes ?? DEFAULT_CONFIG.maxPdfStructureBytes,
  };
}

export const maxSpatialChecks = 250_000;
export const PDF_MIN_LINE_WIDTH = MIN_LINE_WIDTH;

export function pdfProjectionPolicy(config: PdfNativeConfig) {
  const maxLineChars = config.readMaxLineLength ?? config.maxLineChars ?? DEFAULT_CONFIG.readMaxLineLength;
  const lineWidth = config.lineWidth ?? maxLineChars;
  if (![maxLineChars, lineWidth].every(width => Number.isSafeInteger(width) && width >= PDF_MIN_LINE_WIDTH)) {
    throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', `PDF projection widths must be integers of at least ${PDF_MIN_LINE_WIDTH}.`, { stage: 'pdf-text' });
  }
  return { version: 'pdf-native-projection-v11', lineWidth, maxLineChars,
    pdfGlyphRunMin: config.pdfGlyphRunMin ?? DEFAULT_CONFIG.pdfGlyphRunMin,
    counting: 'utf16-code-units', continuationPrefix: '[continued] ' } as const;
}

export type PdfProjectionPolicy = ReturnType<typeof pdfProjectionPolicy>;
