import { DEFAULT_CONFIG, MIN_LINE_WIDTH } from './config.js';
import { DocumentError } from './errors.js';
import type { DocumentConfig } from './service-types.js';

export type PdfNativeConfig = Partial<Pick<DocumentConfig,
  'maxInputBytes' | 'maxDocumentPages' | 'maxArtifactBytes' | 'maxViewBytes' | 'readMaxLineLength' | 'lineWidth' | 'maxXmlTextChars'>> & {
  maxLineChars?: number;
};

export const PDF_MIN_LINE_WIDTH = MIN_LINE_WIDTH;

export function pdfProjectionPolicy(config: PdfNativeConfig) {
  const maxLineChars = config.readMaxLineLength ?? config.maxLineChars ?? DEFAULT_CONFIG.readMaxLineLength;
  const lineWidth = config.lineWidth ?? maxLineChars;
  if (![maxLineChars, lineWidth].every(width => Number.isSafeInteger(width) && width >= PDF_MIN_LINE_WIDTH)) {
    throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', `PDF projection widths must be integers of at least ${PDF_MIN_LINE_WIDTH}.`, { stage: 'pdf-text' });
  }
  return { version: 'pdf-native-projection-v7', lineWidth, maxLineChars,
    counting: 'utf16-code-units', continuationPrefix: '[continued] ' } as const;
}

export type PdfProjectionPolicy = ReturnType<typeof pdfProjectionPolicy>;
