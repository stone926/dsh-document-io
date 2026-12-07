import type { OfficeConversionExportFormat, OpenDocumentFormat } from './document-formats.js';
import { isOpenDocumentFormat } from './document-formats.js';
import type { ResourceAlert } from './resource-types.js';
import { safeExportStem } from './export/capabilities.js';

export { safeExportStem };

export interface OfficeConversionResult {
  bytes: Buffer;
  format: OfficeConversionExportFormat;
  pageCount?: number;
  missingFonts: string[];
  warnings: string[];
  recalculated: boolean;
}

export function missingFontsAlert(missingFonts: readonly string[]): ResourceAlert | undefined {
  if (!missingFonts.length) return undefined;
  const visible = missingFonts.slice(0, 16).join(', ');
  const suffix = missingFonts.length > 16 ? ` (+${missingFonts.length - 16} more)` : '';
  const fonts = `${visible}${suffix}`;
  return {
    code: 'OFFICE_MISSING_FONTS',
    severity: 'warning',
    message: `Fonts not installed and substituted: ${fonts}.`,
    params: { fonts },
  };
}

export function isBinaryOfficeFormat(format: string): boolean {
  return format === 'doc' || format === 'xls' || format === 'ppt';
}

export function isOdfOutput(format: OfficeConversionExportFormat): format is OpenDocumentFormat {
  return isOpenDocumentFormat(format);
}
