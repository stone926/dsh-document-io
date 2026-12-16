export interface PdfBookmark {
  title: string;
  depth: number;
  page?: number;
}

export interface PdfAnnotation {
  page?: number;
  type: string;
  id?: string;
  rect?: number[];
  author?: string;
  contents?: string;
  modified?: string;
  replyTo?: string;
  uri?: string;
  destination?: number;
  name?: string;
  fieldId?: string;
  value?: string;
  exportValue?: string;
  displayValue?: string;
  hidden?: true;
}

export interface PdfAttachment {
  name: string;
  page?: number;
}

export interface PdfStructure {
  attachments?: PdfAttachment[];
  bookmarks: PdfBookmark[];
  annotations: PdfAnnotation[];
  hiddenLayers?: string[];
  incomplete?: true;
}

export const PDF_COMMENTS = ['Text', 'FreeText', 'Highlight', 'Underline', 'StrikeOut', 'Squiggly', 'Caret', 'Stamp', 'Ink', 'Line', 'Polygon', 'PolyLine', 'Circle', 'Square', 'Redact'];

export function validPdfStructure(value: unknown, pageCount: number, maxBytes: number) {
  const data = value as PdfStructure;
  const page = (n?: number) => n === undefined || Number.isSafeInteger(n) && n > 0 && n <= pageCount;
  return data && Array.isArray(data.bookmarks) && Array.isArray(data.annotations)
    && (data.incomplete === undefined || data.incomplete === true)
    && (data.hiddenLayers === undefined || Array.isArray(data.hiddenLayers) && data.hiddenLayers.every(name => typeof name === 'string' && name.length > 0))
    && (Buffer.byteLength(JSON.stringify(data)) <= maxBytes ||
      data.incomplete && !data.bookmarks.length && !data.annotations.length && !data.attachments?.length && !data.hiddenLayers?.length
      && Object.keys(data).every(key => ['bookmarks', 'annotations', 'incomplete', 'attachments', 'hiddenLayers'].includes(key)))
    && (data.attachments === undefined || Array.isArray(data.attachments) && data.attachments.every(
      item => item && typeof item.name === 'string' && item.name && page(item.page)))
    && data.bookmarks.every(item => item && typeof item.title === 'string' && item.title
      && Number.isSafeInteger(item.depth) && item.depth >= 1 && page(item.page))
    && data.annotations.every(item => item && typeof item.type === 'string' && page(item.page) && page(item.destination)
      && (item.type === 'Link' ? !!item.uri || !!item.destination : item.type === 'Widget' ? !!item.name : PDF_COMMENTS.includes(item.type))
      && (item.rect === undefined || Array.isArray(item.rect) && item.rect.length === 4 && item.rect.every(Number.isFinite))
      && Object.entries(item).every(([key, field]) => ['page', 'destination', 'rect'].includes(key)
        || (key === 'hidden' && field === true)
        || typeof field === 'string'));
}
