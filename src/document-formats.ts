export type WordFormat = 'doc' | 'docx';
export type WorkbookFormat = 'xls' | 'xlsx';
export type PresentationFormat = 'ppt' | 'pptx';
export type EbookFormat = 'epub' | 'mobi' | 'azw3';
export type DocumentFormat = 'pdf' | WordFormat | WorkbookFormat | PresentationFormat | EbookFormat;

export function isWord(format: string): format is WordFormat {
  return format === 'doc' || format === 'docx';
}

export function isWorkbook(format: string): format is WorkbookFormat {
  return format === 'xls' || format === 'xlsx';
}

export function isPresentation(format: string): format is PresentationFormat {
  return format === 'ppt' || format === 'pptx';
}

export function isEbook(format: string): format is EbookFormat {
  return format === 'epub' || format === 'mobi' || format === 'azw3';
}

export type TextSelector = 'page' | 'sheet' | 'range';

export function narrowingSelectors(format: string): readonly TextSelector[] {
  if (format === 'pdf') {
    return ['page'];
  }
  return isWorkbook(format) ? ['sheet', 'range'] : [];
}

export function isDocumentFormat(format: string): format is DocumentFormat {
  return format === 'pdf' || isWord(format) || isWorkbook(format) || isPresentation(format) || isEbook(format);
}
