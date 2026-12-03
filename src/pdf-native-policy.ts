import { DocumentError } from './errors.js';
import type { DocumentConfig } from './service-types.js';

export type PdfNativeConfig = Partial<Pick<DocumentConfig,
  'maxInputBytes' | 'maxDocumentPages' | 'maxArtifactBytes' | 'maxViewBytes' | 'maxLineChars' | 'lineWidth'>>;

export function pdfProjectionPolicy({ maxLineChars = 1200, lineWidth = maxLineChars }: PdfNativeConfig) {
  if (![maxLineChars, lineWidth].every(width => Number.isSafeInteger(width) && width >= 64 && width <= 2000)) {
    throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'PDF projection widths must be integers from 64 to 2000.', { stage: 'pdf-text' });
  }
  return { version: 'pdf-native-projection-v3', lineWidth, maxLineChars,
    counting: 'utf16-code-units', continuationPrefix: '[continued] ' } as const;
}

export type PdfProjectionPolicy = ReturnType<typeof pdfProjectionPolicy>;
