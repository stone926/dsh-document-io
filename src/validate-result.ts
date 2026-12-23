import { posix } from 'node:path';
import type { DocumentConfig } from './service-types.js';
import type { WorkerResult } from './worker-types.js';
import type { LineBlock } from './grid-types.js';
import { DocumentError } from './errors.js';
import { isEbook, isWorkbook, isPresentation } from './document-formats.js';
import { unpackEbook, EBOOK_SOURCES } from './ebook/ebook-packing.js';
import type { EbookDocument } from './ebook/ebook-parser.js';
import { keepDecodedStructure } from './decoded-structure.js';
import { EBOOK_READING_LINE_LIMIT } from './ebook/ebook-reading.js';
import { isLineMarker, validLineMarker } from './line-marker.js';
import { validatePdfText } from './pdf/validate-pdf-result.js';

const PNG_SIGNATURE = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);

export function isProtocolObject(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === 'object' && !Array.isArray(value);
}

function canonicalValue(value: unknown): unknown {
  return value && typeof value === 'object' ? Array.isArray(value) ? value.map(canonicalValue)
    : Object.fromEntries(Object.keys(value).sort().map(key => [key, canonicalValue((value as Record<string, unknown>)[key])])) : value;
}

export const canonicalJson = (value: unknown): string => JSON.stringify(canonicalValue(value));

export function requireProtocol(condition: unknown): asserts condition {
  if (!condition) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Worker produced an invalid or inconsistent document artifact.');
}

export function parseProtocolJson(bytes: Buffer | undefined): unknown {
  try { return JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes)); }
  catch { throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Worker produced malformed JSON.'); }
}

function assertPngArtifact(bytes: Buffer | undefined, expectedWidth: unknown, expectedHeight: unknown, config: DocumentConfig): number {
  requireProtocol(bytes);
  requireProtocol(bytes.length >= 24 && bytes.subarray(0, 8).equals(PNG_SIGNATURE) && bytes.subarray(12, 16).toString() === 'IHDR');
  const width = bytes.readUInt32BE(16), height = bytes.readUInt32BE(20);
  requireProtocol(width === expectedWidth && height === expectedHeight && width > 0 && height > 0 && width * height <= config.maxImagePixels);
  requireProtocol(bytes.length <= config.maxImageBytes);
  return bytes.length;
}

function validateEbookDocument(document: Record<string, unknown>, metadata: WorkerResult, artifacts: Record<string, Buffer>, config: DocumentConfig, format: string) {
  requireProtocol(Array.isArray(document.sections) && document.sections.length > 0);
  requireProtocol(metadata.locationKind === 'ebook-section');
  requireProtocol(metadata.sectionCount === document.sections.length && metadata.processing === 'complete');
  requireProtocol(document.sections.every((section, index) => isProtocolObject(section) && typeof section.href === 'string' && section.href.length > 0 && section.order === index + 1));
  const targets = new Map<string, Set<string>>();
  const target = (from: unknown, reference: unknown) => {
    if (typeof from !== 'string' || typeof reference !== 'string') return;
    let links = targets.get(from); if (!links) targets.set(from, links = new Set()); links.add(reference);
  };
  const targetPath = (from: string, reference: string) => {
    if (/^[a-z][a-z\d+.-]*:|^\/|^\\/i.test(reference) || reference.includes('\\')) return;
    try {
      const path = reference.split('#')[0]!.split('?')[0]!; if (!path) return from;
      const decoded = decodeURIComponent(path); if (!decoded || decoded.includes('\0') || decoded.includes('\\') || decoded.startsWith('/')) return;
      const href = posix.normalize(posix.join(posix.dirname(from), decoded)); return href === '..' || href.startsWith('../') ? undefined : href;
    } catch { return; }
  };
  if (format === 'epub' && Array.isArray(document.navigation)) {
    for (const entry of document.navigation) if (isProtocolObject(entry)) target(entry.sourceHref, entry.href);
  }
  let spineOrdinal = 0, linked = false;
  for (const section of document.sections) {
    requireProtocol(isProtocolObject(section));
    if (format === 'epub' && section.supplemental === true) {
      linked = true;
      requireProtocol(section.spineOrdinal === undefined && isProtocolObject(section.linkedFrom) && typeof section.linkedFrom.href === 'string' && typeof section.linkedFrom.reference === 'string' &&
        targets.get(section.linkedFrom.href)?.has(section.linkedFrom.reference) && targetPath(section.linkedFrom.href, section.linkedFrom.reference) === section.href);
    } else if (format === 'epub') {
      requireProtocol(!linked && section.supplemental === undefined && section.linkedFrom === undefined && section.spineOrdinal === ++spineOrdinal);
    } else requireProtocol(section.supplemental === undefined && section.linkedFrom === undefined && section.spineOrdinal === undefined);
    if (format === 'epub' && Array.isArray(section.links)) for (const link of section.links) if (isProtocolObject(link) && (!isProtocolObject(link.position) || link.position.kind !== 'omitted')) target(section.href, link.href);
  }
  if (format === 'epub') requireProtocol(spineOrdinal > 0);
  requireProtocol(Object.values(artifacts).reduce((total, bytes) => total + bytes.length, 0) <= config.maxArtifactBytes);
}

export function validateResult(op: string, metadata: WorkerResult, artifacts: Record<string, Buffer>, config: DocumentConfig,
  format: string, requestedPage?: number, requestedSlides?: readonly number[]): { document?: unknown; pictures?: number } {
  requireProtocol(isProtocolObject(metadata) && Array.isArray(metadata.warnings) && metadata.warnings.every(w => typeof w === 'string'));
  if (op === 'pdf_text_document' || op === 'pdf_text_page') {
    validatePdfText(op, metadata, artifacts, config, requestedPage);
    return {};
  }
  if (op === 'parse') {
    requireProtocol(metadata.format === format && typeof metadata.parserFingerprint === 'string');
    requireProtocol(typeof metadata.locationKind === 'string' && isProtocolObject(metadata.coverage));
    if (format === 'pdf' && requestedPage !== undefined) requireProtocol(metadata.page === requestedPage && metadata.processing === 'complete');
    requireProtocol(format === 'docx' || isWorkbook(format) || isEbook(format) ? metadata.pageCount === null : Number.isSafeInteger(metadata.pageCount) && typeof metadata.pageCount === 'number' && metadata.pageCount > 0);
    const document = parseProtocolJson(artifacts['document.json']);
    requireProtocol(isProtocolObject(document));
    const slides = isPresentation(format) ? requestedSlides ?? (requestedPage === undefined ? undefined : [requestedPage]) : undefined;
    const selected = slides && new Set(slides);
    if (slides) {
      requireProtocol(slides.length > 0 && (slides.length === 1 ? metadata.page === slides[0] && metadata.pageKind === 'slide' : metadata.page === null));
      const pages = document.pages;
      requireProtocol(isProtocolObject(pages) && Object.keys(pages).length === slides.length
        && slides.every(slide => slide >= 1 && slide <= (metadata.pageCount ?? 0) && Object.hasOwn(pages, String(slide))));
      if (requestedSlides) requireProtocol(Array.isArray(metadata.selectedSlides) && metadata.selectedSlides.length === slides.length
        && metadata.selectedSlides.every((slide, index) => slide === slides[index]));
    }
    const pictures = isPresentation(format) ? document.pictures : undefined;
    requireProtocol(pictures === undefined || Array.isArray(pictures));
    if (isEbook(format)) validateEbookDocument(document, metadata, artifacts, config, format);
    if (isWorkbook(format)) {
      requireProtocol(Array.isArray(document.sheets) && isProtocolObject(metadata.selection) && metadata.locationKind === 'worksheet-cell');
      return { document };
    }
    let text = '';
    try { text = new TextDecoder('utf-8', { fatal: true }).decode(artifacts['view.txt']); }
    catch { requireProtocol(false); }
    requireProtocol(!text.includes('\r'));
    const lines = text ? text.replace(/\n$/, '').split('\n') : [];
    const readingLineLimit = isEbook(format) ? EBOOK_READING_LINE_LIMIT : config.readMaxLineLength;
    requireProtocol(lines.every(line => line.length <= readingLineLimit));
    const index = parseProtocolJson(artifacts['line-index.json']) as { blocks: (LineBlock & { blockId: string; locations: import('./grid-types.js').GridLocation[] })[]; totalLines: number };
    requireProtocol(isProtocolObject(index) && Array.isArray(index.blocks) && index.totalLines === lines.length && metadata.totalLines === lines.length);
    if (isEbook(format) && (artifacts[EBOOK_SOURCES] || 'codec' in index)) {
      requireProtocol(artifacts[EBOOK_SOURCES]);
      unpackEbook(document as unknown as EbookDocument, index, lines, artifacts[EBOOK_SOURCES], config);
      keepDecodedStructure(artifacts['line-index.json']!, index);
      keepDecodedStructure(artifacts['view.txt']!, lines);
    }
    for (const entry of index.blocks) {
      requireProtocol(isProtocolObject(entry) && typeof entry.blockId === 'string' && Array.isArray(entry.locations));
      requireProtocol(Number.isSafeInteger(entry.startLine) && Number.isSafeInteger(entry.endLine) && entry.startLine >= 1 && entry.startLine <= entry.endLine && entry.endLine <= lines.length);
      requireProtocol(format !== 'docx' || entry.locations.length === 0);
      if (entry.marker !== undefined) {
        requireProtocol(entry.generated === true && isLineMarker(entry.marker)
          && validLineMarker(entry.marker, lines[entry.startLine - 1]!));
      }
      for (const location of entry.locations) {
        if (isEbook(format)) {
          requireProtocol(isProtocolObject(location) && Number.isSafeInteger(location.section) && typeof location.section === 'number' && location.section > 0 &&
            Array.isArray(document.sections) && location.section <= document.sections.length && typeof location.href === 'string' && location.href.length > 0 && location.page === undefined);
          const section: unknown = (document.sections as unknown[])[location.section - 1];
          requireProtocol(isProtocolObject(section) && section.href === location.href && location.coordinateSpace === (section.supplemental === true ? 'ebook-linked-resource' : 'ebook-spine'));
        }
        else requireProtocol(isProtocolObject(location) && Number.isSafeInteger(location.page) && typeof location.page === 'number' && location.page >= 1
          && location.page <= (metadata.pageCount ?? 0) && (!selected || selected.has(location.page))
          && (requestedPage === undefined || format !== 'pdf' || location.page === requestedPage));
      }
    }
    return { document, ...(Array.isArray(pictures) ? { pictures: pictures.length } : {}) };
  }
  if (op === 'render_pages') {
    requireProtocol(Number.isSafeInteger(metadata.pageCount) && typeof metadata.pageCount === 'number' && metadata.pageCount >= 1);
    requireProtocol(typeof metadata.renderer === 'string' && typeof metadata.renderFingerprint === 'string');
    const items = metadata.renderedPages;
    requireProtocol(Array.isArray(items) && items.length >= 1);
    let totalBytes = 0;
    const seen = new Set<number>();
    for (const item of items) {
      requireProtocol(isProtocolObject(item) && Number.isSafeInteger(item.page) && typeof item.page === 'number'
        && item.page >= 1 && item.page <= metadata.pageCount && !seen.has(item.page)
        && typeof item.artifact === 'string' && Array.isArray(item.warnings));
      seen.add(item.page);
      totalBytes += assertPngArtifact(artifacts[item.artifact], item.width, item.height, config);
    }
    if (requestedSlides) {
      requireProtocol(items.length === requestedSlides.length && items.every((item, index) => item.page === requestedSlides[index]));
    }
    requireProtocol(totalBytes <= config.maxArtifactBytes);
    return {};
  }
  requireProtocol(Number.isSafeInteger(metadata.pageCount) && typeof metadata.pageCount === 'number' && metadata.pageCount >= 1);
  requireProtocol(Number.isSafeInteger(metadata.page) && typeof metadata.page === 'number' && metadata.page >= 1 && metadata.page <= metadata.pageCount && (requestedPage === undefined ? metadata.pageCount === 1 : metadata.page === requestedPage));
  requireProtocol(typeof metadata.renderer === 'string' && typeof metadata.renderFingerprint === 'string');
  assertPngArtifact(artifacts['page.png'], metadata.width, metadata.height, config);
  return {};
}
