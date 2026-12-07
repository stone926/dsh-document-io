export type WordFormat = 'doc' | 'docx';
export type WorkbookFormat = 'xls' | 'xlsx';
export type PresentationFormat = 'ppt' | 'pptx';
export type OfficeFormat = WordFormat | WorkbookFormat | PresentationFormat;
export type EbookFormat = 'epub' | 'mobi' | 'azw3';
export type DocumentFormat = 'pdf' | OfficeFormat | EbookFormat;
export type OfficeConversionExportFormat = 'pdf' | 'docx' | 'odt' | 'xlsx' | 'ods' | 'pptx' | 'odp';
export type OpenDocumentFormat = 'odt' | 'ods' | 'odp';
export type RecalculationExportFormat = 'xlsx' | 'ods';

export const OFFICE_CONVERSION_EXPORT_FORMATS: readonly OfficeConversionExportFormat[] = Object.freeze([
  'pdf', 'docx', 'odt', 'xlsx', 'ods', 'pptx', 'odp',
]);

export const RECALCULATION_EXPORT_FORMATS: readonly RecalculationExportFormat[] = Object.freeze([
  'xlsx', 'ods',
]);

export const OFFICE_CONVERSION_TARGETS: Readonly<Record<OfficeFormat, readonly OfficeConversionExportFormat[]>> = Object.freeze({
  doc: Object.freeze(['pdf', 'docx', 'odt'] as const),
  docx: Object.freeze(['pdf', 'docx', 'odt'] as const),
  xls: Object.freeze(['pdf', 'xlsx', 'ods'] as const),
  xlsx: Object.freeze(['pdf', 'xlsx', 'ods'] as const),
  ppt: Object.freeze(['pdf', 'pptx', 'odp'] as const),
  pptx: Object.freeze(['pdf', 'pptx', 'odp'] as const),
});

export function isWord(format: string): format is WordFormat {
  return format === 'doc' || format === 'docx';
}

export function isWorkbook(format: string): format is WorkbookFormat {
  return format === 'xls' || format === 'xlsx';
}

export function isPresentation(format: string): format is PresentationFormat {
  return format === 'ppt' || format === 'pptx';
}

export function isOfficeFormat(format: string): format is OfficeFormat {
  return isWord(format) || isWorkbook(format) || isPresentation(format);
}

export function isEbook(format: string): format is EbookFormat {
  return format === 'epub' || format === 'mobi' || format === 'azw3';
}

export function isOfficeConversionFormat(format: string): format is OfficeConversionExportFormat {
  return (OFFICE_CONVERSION_EXPORT_FORMATS as readonly string[]).includes(format);
}

export function isOpenDocumentFormat(format: string): format is OpenDocumentFormat {
  return format === 'odt' || format === 'ods' || format === 'odp';
}

export function isRecalculationExportFormat(format: string): format is RecalculationExportFormat {
  return format === 'xlsx' || format === 'ods';
}

export function conversionTargetsFor(format: string): readonly OfficeConversionExportFormat[] {
  return isOfficeFormat(format) ? OFFICE_CONVERSION_TARGETS[format] : [];
}

export type TextSelector = 'pages' | 'sheet' | 'range';

export function narrowingSelectors(format: string): readonly TextSelector[] {
  if (format === 'pdf') {
    return ['pages'];
  }
  return isWorkbook(format) ? ['sheet', 'range'] : [];
}

export function isDocumentFormat(format: string): format is DocumentFormat {
  return format === 'pdf' || isOfficeFormat(format) || isEbook(format);
}
