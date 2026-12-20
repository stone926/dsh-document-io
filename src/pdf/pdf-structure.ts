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
  quadPoints?: number[];
  author?: string;
  contents?: string;
  modified?: string;
  replyTo?: string;
  uri?: string;
  destination?: number;
  name?: string;
  fieldId?: string;
  fieldType?: string;
  label?: string;
  value?: string;
  exportValue?: string;
  displayValue?: string;
  hidden?: true;
}

export const PDF_MAX_MARKUP_QUADS = 128;
export interface PdfVisualIndex {
  width: number;
  height: number;
  anchors?: { annotation: number; box: [number, number, number, number]; excerpt?: string }[];
}

export interface PdfPageVisual { page: number; visual?: PdfVisualIndex }

export function validPdfVisual(value: unknown, page: number, annotations: PdfAnnotation[] | undefined, redaction: boolean) {
  const visual = value as PdfVisualIndex;
  if (!visual || ![visual.width, visual.height].every(n => n > 0 && Number.isFinite(n))) return false;
  if (visual.anchors === undefined) return true;
  const seen = new Set<number>();
  return Array.isArray(visual.anchors) && visual.anchors.every(anchor => {
    if (!anchor || !Number.isSafeInteger(anchor.annotation) || seen.has(anchor.annotation)) return false;
    seen.add(anchor.annotation);
    const source = annotations?.[anchor.annotation], b = anchor.box;
    return source?.page === page && source?.rect && source.type !== 'Widget'
      && Array.isArray(b) && b.length === 4 && b.every(Number.isFinite)
      && b[0] >= -1 && b[1] >= -1 && b[0] < b[2] && b[1] < b[3] && b[2] <= visual.width + 1 && b[3] <= visual.height + 1
      && (anchor.excerpt === undefined || !redaction && !source.hidden && (source.type === 'Link' || source.quadPoints?.length)
        && typeof anchor.excerpt === 'string' && anchor.excerpt.length <= 320 && !/[\r\n]/u.test(anchor.excerpt));
  });
}

export function redactionPages(annotations: PdfAnnotation[] | undefined) {
  return new Set(annotations?.filter(item => item.type === 'Redact').map(item => item.page));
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
      && (item.quadPoints === undefined || Array.isArray(item.quadPoints) && item.quadPoints.length > 0
        && item.quadPoints.length % 8 === 0 && item.quadPoints.length <= PDF_MAX_MARKUP_QUADS * 8 && item.quadPoints.every(Number.isFinite))
      && Object.entries(item).every(([key, field]) => ['page', 'destination', 'rect', 'quadPoints'].includes(key)
        || (key === 'hidden' && field === true)
        || typeof field === 'string'));
}
