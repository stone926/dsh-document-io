import { DocumentError } from './errors.js';
import type { DocumentConfig } from './service-types.js';

export type PdfNativeConfig = Partial<Pick<DocumentConfig,
  'maxInputBytes' | 'maxDocumentPages' | 'maxArtifactBytes' | 'maxViewBytes' | 'maxLineChars' | 'lineWidth'>>;

export const PDF_MIN_LINE_WIDTH = 64;

export function pdfProjectionPolicy({ maxLineChars = 1200, lineWidth = maxLineChars }: PdfNativeConfig) {
  if (![maxLineChars, lineWidth].every(width => Number.isSafeInteger(width) && width >= PDF_MIN_LINE_WIDTH && width <= 2000)) {
    throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', `PDF projection widths must be integers from ${PDF_MIN_LINE_WIDTH} to 2000.`, { stage: 'pdf-text' });
  }
  return { version: 'pdf-native-projection-v3', lineWidth, maxLineChars,
    counting: 'utf16-code-units', continuationPrefix: '[continued] ' } as const;
}

export type PdfProjectionPolicy = ReturnType<typeof pdfProjectionPolicy>;
