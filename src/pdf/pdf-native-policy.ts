import { CONTINUATION_PREFIX } from '../inline-markup.js';
import { DEFAULT_CONFIG, MIN_LINE_WIDTH } from '../config.js';
import { DocumentError } from '../errors.js';
import type { DocumentConfig } from '../service-types.js';

export const PDF_DEFAULT_GLYPH_RUN_MIN = 4;
export const PDF_DEFAULT_PAGES_PER_WORKER = 60;
export const PDF_PHYSICAL_MAX_DIMENSION = 65535;

export type PdfNativeConfig = Partial<Pick<DocumentConfig,
  'workerIdleMemoryMb' | 'workerIdleMs' | 'pdfMaxWorkers' | 'maxNestingDepth' |
  'maxInputBytes' | 'maxDocumentPages' | 'maxArtifactBytes' | 'readMaxLineLength'>> & {
  maxLineChars?: number;
  lineWidth?: number;
  pdfGlyphRunMin?: number;
  pdfPagesPerWorker?: number;
  maxPdfPageImages?: number;
  maxPdfStructureNodes?: number;
  maxPdfStructureBytes?: number;
};

export function pdfStructurePolicy(config: PdfNativeConfig) {
  return {
    maxNestingDepth: config.maxNestingDepth ?? DEFAULT_CONFIG.maxNestingDepth,
    maxPdfStructureNodes: config.maxPdfStructureNodes ?? Number.MAX_SAFE_INTEGER,
    maxPdfStructureBytes: config.maxPdfStructureBytes ?? (config.maxArtifactBytes ?? DEFAULT_CONFIG.maxArtifactBytes),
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
  return { lineWidth, maxLineChars,
    pdfGlyphRunMin: config.pdfGlyphRunMin ?? PDF_DEFAULT_GLYPH_RUN_MIN,
    counting: 'utf16-code-units', continuationPrefix: CONTINUATION_PREFIX } as const;
}

export type PdfProjectionPolicy = ReturnType<typeof pdfProjectionPolicy>;
