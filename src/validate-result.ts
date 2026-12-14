import type { DocumentConfig } from './service-types.js';
import type { WorkerResult } from './worker-types.js';
import type { LineBlock } from './grid-types.js';
import { DocumentError } from './errors.js';
import { createHash } from 'node:crypto';
import { isEbook } from './document-formats.js';
import { unpackEbook, EBOOK_SOURCES } from './ebook-packing.js';
import type { EbookDocument } from './ebook-parser.js';
import { keepDecodedStructure } from './decoded-structure.js';
import { EBOOK_READING_LINE_LIMIT } from './ebook-reading.js';
import { posix } from 'node:path';
import { PDFIUM_WRAP_HYPHEN, pdfLineDeclarationEvidence, pdfSourceLines, pdfWhitespaceOnly, sourceScalars,
  type PdfLineDeclarationEvidence } from './pdf-native-source.js';
import { hasUnescapedPdfControls, PDF_PUA_CONFLICT_CODE, pdfPuaConflictAlert, type PdfDiagnosticAlert } from './pdf-native-diagnostics.js';
import { validPdfStructure } from './pdf-structure.js';
import { pdfProjectionPolicy } from './pdf-native-policy.js';
import { renderPdfInlineStyles, validPdfInlineStyles } from './pdf-native-inline-styles.js';
import { projectPdfLineText } from './pdf-native-line-text.js';
import { pdfSourceLineOffsets } from './pdf-native-projected-glyphs.js';
import { PDF_NUMBER_JOIN_RULE, printedNumber } from './pdf-native-line-numbers.js';
import { PDF_SCRIPT_JOIN_RULE } from './pdf-native-split-script.js';
import { pdfSoftHyphenGlyph } from './pdf-native-projection.js';
import { PdfFigureValidation } from './pdf-native-figure-validation.js';
import { PDF_FIGURE_LABELS } from './pdf-native-figure-labels.js';
import { PdfPanelValidation } from './pdf-native-panel-validation.js';
import { pdfRasterRegionNote } from './pdf-native-raster-regions.js';
import { MAX_PDF_VECTOR_REGIONS, pdfFigureStart, pdfSparseTextNote, PDF_VECTOR_NOTE_REASON, PDF_VISUAL_GRAPHICS_CODE, PDF_VISUAL_ONLY_MARKER, pdfVectorDiagramAlert, pdfVectorDiagramNote, pdfVisualGraphicsNote } from './pdf-native-visual-coverage.js';
import { pdfTableCellCovers, pdfTableCellProjector, renderPdfTableRow, tableCoversSource, type PdfTableCells, type PdfTableCellSpans } from './pdf-native-ruled-table.js';
import { validCffGlyphEvidence, validPdfCffRecovery, validPdfFontRecovery, validPdfGlyphSource, validatePdfDeclarationCoverage, validatePdfDeclarations } from './pdf-declaration-validation.js';
import { decodeSymbol, isPuaCode, symbolFontTable, symbolMarker } from './symbol-maps.js';
import { isFontPuaTarget, glyphNameToUnicode } from './font-pua.js';
import { isFontPuaConflict } from './font-pua-policy.js';
import { decodePdfPuaFragment, PDF_PUA_MARKER_REASONS, pdfPuaPolicy, pdfReadingReplacements } from './pdf-native-pua.js';
import type { PdfPuaAudit, PuaMapping } from './pdf-native-pua.js';
import { compactPdfGlyphRuns, type PdfGlyphReading } from './pdf-native-glyph-readings.js';
import type { RecoveryMode } from './recovery-policy.js';
import { pdfiumFontNamesMatch, withoutPdfFontSubset } from './pdfium-engine-font.js';
import { simplePdfGlyphName } from './pdf-native-simple-font.js';
import { type1GlyphText } from './pdf-native-type1-encoding.js';
import { emphasisEvidence, fontCodeRepairs, type PdfLogicalDeclaration } from './pdf-native-declaration-reading.js';

const object = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value);
function canonicalValue(value: unknown): unknown {
  return value && typeof value === 'object' ? Array.isArray(value) ? value.map(canonicalValue)
    : Object.fromEntries(Object.keys(value).sort().map(key => [key, canonicalValue((value as Record<string, unknown>)[key])])) : value;
}
const canonicalJson = (value: unknown): string => JSON.stringify(canonicalValue(value));
function requireProtocol(condition: unknown): asserts condition {
  if (!condition) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Worker produced an invalid or inconsistent document artifact.');
}
function parseJson(bytes: Buffer | undefined): unknown {
  try { return JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes)); }
  catch { throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Worker produced malformed JSON.'); }
}
export function validateResult(op: string, metadata: WorkerResult, artifacts: Record<string, Buffer>, config: DocumentConfig,
  format: string, requestedPage?: number, requestedSlides?: readonly number[]): { document?: unknown; pictures?: number } {
  requireProtocol(object(metadata) && Array.isArray(metadata.warnings) && metadata.warnings.every(w => typeof w === 'string'));
  if (op === 'pdf_text_document' || op === 'pdf_text_page') {
    validatePdfText(op, metadata, artifacts, config, requestedPage);
    return {};
  }
  if (op === 'parse') {
    requireProtocol(metadata.format === format && typeof metadata.parserFingerprint === 'string' && typeof metadata.serializerVersion === 'string');
    requireProtocol(typeof metadata.locationKind === 'string' && object(metadata.coverage));
    if (format === 'pdf' && requestedPage !== undefined) requireProtocol(metadata.page === requestedPage && metadata.processing === 'complete');
    requireProtocol(['docx', 'xlsx'].includes(format) || isEbook(format) ? metadata.pageCount === null : Number.isSafeInteger(metadata.pageCount) && typeof metadata.pageCount === 'number' && metadata.pageCount > 0);
    const document = parseJson(artifacts['document.json']);
    requireProtocol(object(document));
    const slides = format === 'pptx' ? requestedSlides ?? (requestedPage === undefined ? undefined : [requestedPage]) : undefined;
    const selected = slides && new Set(slides);
    if (slides) {
      requireProtocol(slides.length > 0 && (slides.length === 1 ? metadata.page === slides[0] && metadata.pageKind === 'slide' : metadata.page === null));
      const pages = document.pages;
      requireProtocol(object(pages) && Object.keys(pages).length === slides.length
        && slides.every(slide => slide >= 1 && slide <= (metadata.pageCount ?? 0) && Object.hasOwn(pages, String(slide))));
      if (requestedSlides) requireProtocol(Array.isArray(metadata.selectedSlides) && metadata.selectedSlides.length === slides.length
        && metadata.selectedSlides.every((slide, index) => slide === slides[index]));
    }
    const pictures = format === 'pptx' ? document.pictures : undefined;
    requireProtocol(pictures === undefined || Array.isArray(pictures));
    if (isEbook(format)) {
      requireProtocol(document.schema === 'ebook-document-v1' && Array.isArray(document.sections) && document.sections.length > 0);
      requireProtocol(metadata.locationKind === 'ebook-section');
      requireProtocol(metadata.sectionCount === document.sections.length && metadata.processing === 'complete');
      requireProtocol(document.sections.every((section, index) => object(section) && typeof section.href === 'string' && section.href.length > 0 && section.order === index + 1));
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
      if (format === 'epub') {
        if (Array.isArray(document.navigation)) for (const entry of document.navigation) if (object(entry)) target(entry.sourceHref, entry.href);
      }
      let spineOrdinal = 0, linked = false;
      for (const section of document.sections) {
        requireProtocol(object(section));
        if (format === 'epub' && section.supplemental === true) {
          linked = true;
          requireProtocol(section.spineOrdinal === undefined && object(section.linkedFrom) && typeof section.linkedFrom.href === 'string' && typeof section.linkedFrom.reference === 'string' &&
            targets.get(section.linkedFrom.href)?.has(section.linkedFrom.reference) && targetPath(section.linkedFrom.href, section.linkedFrom.reference) === section.href);
        } else if (format === 'epub') {
          requireProtocol(!linked && section.supplemental === undefined && section.linkedFrom === undefined && section.spineOrdinal === ++spineOrdinal);
        } else requireProtocol(section.supplemental === undefined && section.linkedFrom === undefined && section.spineOrdinal === undefined);
        if (format === 'epub' && Array.isArray(section.links)) for (const link of section.links) if (object(link) && (!object(link.position) || link.position.kind !== 'omitted')) target(section.href, link.href);
      }
      if (format === 'epub') requireProtocol(spineOrdinal > 0);
      requireProtocol(Object.values(artifacts).reduce((total, bytes) => total + bytes.length, 0) <= config.maxArtifactBytes);
    }
    if (format === 'xlsx') {
      requireProtocol(Array.isArray(document.sheets) && object(metadata.selection) && metadata.locationKind === 'worksheet-cell');
      return { document };
    }
    let text = '';
    try { text = new TextDecoder('utf-8', { fatal: true }).decode(artifacts['view.txt']); }
    catch { requireProtocol(false); }
    requireProtocol(!text.includes('\r'));
    const lines = text ? text.replace(/\n$/, '').split('\n') : [];
    const readingLineLimit = isEbook(format) ? EBOOK_READING_LINE_LIMIT : config.readMaxLineLength;
    requireProtocol(lines.every(line => line.length <= readingLineLimit));
    const index = parseJson(artifacts['line-index.json']) as { blocks: (LineBlock & { blockId: string; locations: import('./grid-types.js').GridLocation[] })[]; totalLines: number };
    requireProtocol(object(index) && Array.isArray(index.blocks) && index.totalLines === lines.length && metadata.totalLines === lines.length);
    if (isEbook(format) && (artifacts[EBOOK_SOURCES] || 'codec' in index)) {
      requireProtocol(artifacts[EBOOK_SOURCES]);
      unpackEbook(document as unknown as EbookDocument, index, lines, artifacts[EBOOK_SOURCES], config);
      keepDecodedStructure(artifacts['line-index.json']!, index);
      keepDecodedStructure(artifacts['view.txt']!, lines);
    }
    for (const entry of index.blocks) {
      requireProtocol(object(entry) && typeof entry.blockId === 'string' && Array.isArray(entry.locations));
      requireProtocol(Number.isSafeInteger(entry.startLine) && Number.isSafeInteger(entry.endLine) && entry.startLine >= 1 && entry.startLine <= entry.endLine && entry.endLine <= lines.length);
      requireProtocol(format !== 'docx' || entry.locations.length === 0);
      for (const location of entry.locations) {
        if (isEbook(format)) {
          requireProtocol(object(location) && Number.isSafeInteger(location.section) && typeof location.section === 'number' && location.section > 0 &&
            Array.isArray(document.sections) && location.section <= document.sections.length && typeof location.href === 'string' && location.href.length > 0 && location.page === undefined);
          const section: unknown = (document.sections as unknown[])[location.section - 1];
          requireProtocol(object(section) && section.href === location.href && location.coordinateSpace === (section.supplemental === true ? 'ebook-linked-resource' : 'ebook-spine'));
        }
        else requireProtocol(object(location) && Number.isSafeInteger(location.page) && typeof location.page === 'number' && location.page >= 1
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
      requireProtocol(object(item) && Number.isSafeInteger(item.page) && typeof item.page === 'number'
        && item.page >= 1 && item.page <= metadata.pageCount && !seen.has(item.page)
        && typeof item.artifact === 'string' && Array.isArray(item.warnings));
      seen.add(item.page);
      const png = artifacts[item.artifact];
      requireProtocol(png);
      requireProtocol(png.length >= 24 && png.subarray(0, 8).equals(Buffer.from([137, 80, 78, 71, 13, 10, 26, 10])) && png.subarray(12, 16).toString() === 'IHDR');
      const width = png.readUInt32BE(16), height = png.readUInt32BE(20);
      requireProtocol(width === item.width && height === item.height && width > 0 && height > 0 && width * height <= config.maxImagePixels);
      requireProtocol(!config.maxImageDimension || Math.max(width, height) <= config.maxImageDimension);
      requireProtocol(png.length <= config.maxImageBytes);
      totalBytes += png.length;
    }
    if (requestedSlides) {
      requireProtocol(items.length === requestedSlides.length && items.every((item, index) => item.page === requestedSlides[index]));
    }
    requireProtocol(totalBytes <= Math.max(config.maxReadImageBytes, config.maxArtifactBytes));
    return {};
  }
  requireProtocol(Number.isSafeInteger(metadata.pageCount) && typeof metadata.pageCount === 'number' && metadata.pageCount >= 1);
  requireProtocol(Number.isSafeInteger(metadata.page) && typeof metadata.page === 'number' && metadata.page >= 1 && metadata.page <= metadata.pageCount && (requestedPage === undefined ? metadata.pageCount === 1 : metadata.page === requestedPage));
  requireProtocol(typeof metadata.renderer === 'string' && typeof metadata.renderFingerprint === 'string');
  const bytes = artifacts['page.png'];
  requireProtocol(bytes);
  requireProtocol(bytes.length >= 24 && bytes.subarray(0, 8).equals(Buffer.from([137, 80, 78, 71, 13, 10, 26, 10])) && bytes.subarray(12, 16).toString() === 'IHDR');
  const width = bytes.readUInt32BE(16), height = bytes.readUInt32BE(20);
  requireProtocol(width === metadata.width && height === metadata.height && width > 0 && height > 0 && width * height <= config.maxImagePixels);
  requireProtocol(!config.maxImageDimension || Math.max(width, height) <= config.maxImageDimension);
  requireProtocol(bytes.length <= config.maxImageBytes);
  return {};
}

function validatePdfText(op: string, metadata: WorkerResult, artifacts: Record<string, Buffer>, config: DocumentConfig, requestedPage?: number) {
  const sha256 = (bytes: Buffer) => createHash('sha256').update(bytes).digest('hex');
  const pageCount = metadata.pageCount;
  requireProtocol(metadata.format === 'pdf' && metadata.representation === 'pdf-document-text-v1' && metadata.sealed === true && metadata.processing === 'complete');
  requireProtocol(typeof pageCount === 'number' && Number.isSafeInteger(pageCount) && pageCount > 0);
  requireProtocol(op === 'pdf_text_page' ? requestedPage !== undefined && metadata.page === requestedPage && requestedPage <= pageCount : requestedPage === undefined && pageCount <= config.maxDocumentPages);
  requireProtocol(typeof metadata.parserFingerprint === 'string' && metadata.parserFingerprint.length > 0 && typeof metadata.serializerVersion === 'string');
  requireProtocol(typeof metadata.sourceSha256 === 'string' && /^[a-f0-9]{64}$/.test(metadata.sourceSha256));
  const selection = metadata.selection;
  requireProtocol(object(selection));
  const selected = requestedPage === undefined ? Array.from({ length: pageCount }, (_, index) => index + 1) : [requestedPage];
  const validSelection = (value: unknown) => object(value) && (requestedPage === undefined ? value.kind === 'all' && value.pages === undefined
    : value.kind === 'pages' && Array.isArray(value.pages) && value.pages.length === 1 && value.pages[0] === requestedPage);
  requireProtocol(validSelection(selection));
  requireProtocol(object(metadata.coverage) && metadata.coverage.processing === 'complete' && metadata.coverage.processedUnits === selected.length && metadata.coverage.totalUnits === selected.length && ['not-verified', 'known-loss'].includes(String(metadata.coverage.semanticQuality)));
  const policy = metadata.projectionPolicy;
  const expectedPolicy = pdfProjectionPolicy(config);
  requireProtocol(object(policy) && Object.entries(expectedPolicy).every(([key, value]) => policy[key] === value));
  let text: string;
  try { text = new TextDecoder('utf-8', { fatal: true }).decode(artifacts['reading.txt']); } catch { requireProtocol(false); }
  requireProtocol(text!.length > 0 && text!.endsWith('\n') && !text!.includes('\r'));
  requireProtocol(!hasUnescapedPdfControls(text!));
  const lines = text!.slice(0, -1).split('\n');
  requireProtocol(lines.every(line => line.length <= Math.min(expectedPolicy.lineWidth, expectedPolicy.maxLineChars)) && metadata.totalLines === lines.length);
  requireProtocol(artifacts['reading.txt']!.length <= config.maxViewBytes);
  requireProtocol(Object.values(artifacts).reduce((sum, bytes) => sum + bytes.length, 0) <= config.maxArtifactBytes);
  const manifest = parseJson(artifacts['manifest.json']);
  requireProtocol(object(manifest) && manifest.schema === 'pdf-native-manifest-v1' && manifest.representation === metadata.representation && manifest.sealed === true && manifest.processing === 'complete');
  requireProtocol(manifest.pageCount === pageCount && manifest.totalLines === lines.length && manifest.parserFingerprint === metadata.parserFingerprint && manifest.sourceSha256 === metadata.sourceSha256 && validSelection(manifest.selection));
  requireProtocol(object(manifest.projectionPolicy));
  const manifestPolicy = manifest.projectionPolicy;
  requireProtocol(Object.entries(policy).every(([key, value]) => manifestPolicy[key] === value));
  requireProtocol(object(manifest.coverage));
  const manifestCoverage = manifest.coverage;
  requireProtocol(Object.entries(metadata.coverage).every(([key, value]) => manifestCoverage[key] === value));
  requireProtocol(canonicalJson(manifest.textPolicy ?? null) === canonicalJson(metadata.textPolicy ?? null));
  requireProtocol(object(manifest.artifacts));
  const roles: Record<string, string> = { view: 'reading.txt', raw: 'raw.json', pageIndex: 'page-index.json', sourceMap: 'source-map.json', diagnostics: 'diagnostics.json' };
  requireProtocol(Object.keys(manifest.artifacts).length === Object.keys(roles).length);
  for (const [role, name] of Object.entries(roles)) {
    const entry = manifest.artifacts[role];
    requireProtocol(object(entry) && entry.path === name && entry.bytes === artifacts[name]!.length && entry.sha256 === sha256(artifacts[name]!));
  }
  const index = parseJson(artifacts['page-index.json']);
  const raw = parseJson(artifacts['raw.json']);
  const sourceMap = parseJson(artifacts['source-map.json']);
  const diagnostics = parseJson(artifacts['diagnostics.json']);
  requireProtocol(object(index) && index.schema === 'pdf-page-index-v1' && index.pageCount === pageCount && index.totalLines === lines.length && Array.isArray(index.pages) && index.pages.length === selected.length);
  requireProtocol(index.structure === undefined || validPdfStructure(index.structure, pageCount, config.maxPdfStructureBytes));
  requireProtocol(object(raw) && raw.schema === 'pdf-native-text-v1' && raw.pageCount === pageCount && validSelection(raw.selection) && Array.isArray(raw.pages) && raw.pages.length === selected.length);
  requireProtocol(object(sourceMap) && sourceMap.schema === 'pdf-source-map-v1' && sourceMap.totalLines === lines.length && Array.isArray(sourceMap.lines) && sourceMap.lines.length === lines.length);
  requireProtocol(object(diagnostics) && diagnostics.schema === 'pdf-text-diagnostics-v1' && diagnostics.semanticQuality === metadata.coverage.semanticQuality && Array.isArray(diagnostics.pages) && diagnostics.pages.length === selected.length && Array.isArray(diagnostics.alerts));
  const conflictAlerts: (PdfDiagnosticAlert & { page: number })[] = [];
  const vectorAlerts: (PdfDiagnosticAlert & { page: number })[] = [];
  const vectorAlert = (alert: unknown) => object(alert) && object(alert.params) && alert.params.vectorRegions !== undefined;
  let next = 1;
  for (let position = 0; position < selected.length; position++) {
    const page = selected[position]!, entry = index.pages[position], source = raw.pages[position], pageDiagnostics = diagnostics.pages[position];
    requireProtocol(object(entry) && entry.page === page && entry.startLine === next && entry.markerLine === next && Number.isSafeInteger(entry.endLine) && typeof entry.endLine === 'number' && entry.endLine >= next && entry.endLine <= lines.length);
    requireProtocol(object(entry.readingRange) && entry.readingRange.startLine === next && entry.readingRange.endLine === entry.endLine && entry.mapping === 'physical-page-only' && entry.sourceTextArtifact === 'raw.json' && entry.sourceTextPointer === `/pages/${position}/text`);
    if (entry.images !== undefined) {
      requireProtocol(Array.isArray(entry.images) && entry.images.length <= config.maxPdfPageImages
        && entry.images.every(item => object(item) && Array.isArray(item.bbox) && item.bbox.length === 4 && item.bbox.every(Number.isFinite)
          && [item.pixelWidth, item.pixelHeight].every(n => typeof n === 'number' && Number.isSafeInteger(n) && n >= 0)));
    }
    requireProtocol(lines[next - 1] === `[page ${page}]`);
    requireProtocol(object(source) && source.page === page && typeof source.text === 'string' && object(source.diagnostics));
    const declarations: PdfLogicalDeclaration[] = Array.isArray(source.declarations) ? source.declarations : [];
    const declarationLines = validatePdfDeclarations(source.text, source.nativeText, source.declarations, source.wrapHyphenOffsets, config.recoveryMode);
    let rasterNote: string | undefined;
    if (source.rasterRegions !== undefined) {
      const regions = source.rasterRegions, sourceLines = pdfSourceLines(source.text).length;
      requireProtocol(page !== undefined && Array.isArray(regions) && regions.length > 0 && regions.length <= 64 && entry.endLine > next);
      let above = 0;
      for (const region of regions) {
        requireProtocol(object(region) && Array.isArray(region.bbox) && region.bbox.length === 4
          && region.bbox.every(value => typeof value === 'number' && Number.isFinite(value) && value >= 0)
          && region.bbox[0] < region.bbox[2] && region.bbox[1] < region.bbox[3]
          && Array.isArray(region.maskPixels) && region.maskPixels.length === 2
          && region.maskPixels.every(value => Number.isInteger(value) && value > 0 && value <= 32768)
          && Array.isArray(region.objectPath) && region.objectPath.length > 0 && region.objectPath.length <= 33
          && region.objectPath.every(value => Number.isSafeInteger(value) && value > 0)
          && typeof region.objectId === 'string' && /^\d+ \d+ R$/.test(region.objectId)
          && typeof region.streamId === 'string' && region.streamId.length > 0 && region.streamId.length <= 4096
          && typeof region.offset === 'number' && Number.isSafeInteger(region.offset) && region.offset >= 0);
        if (region.placement === 'above-text') {
          requireProtocol(region.sourceLine === undefined);
          above++;
        } else requireProtocol(region.placement === 'next-to-text' && typeof region.sourceLine === 'number'
          && Number.isSafeInteger(region.sourceLine) && region.sourceLine > 0 && region.sourceLine <= sourceLines);
      }
      rasterNote = pdfRasterRegionNote(page, above, regions.length - above);
    }
    const headerNotes: { reason: string; text: string }[] = [];
    if (rasterNote !== undefined) headerNotes.push({ reason: 'masked-raster-regions', text: rasterNote });
    if (source.visualCoverage !== undefined) {
      requireProtocol(object(source.visualCoverage) && page !== undefined);
      const { sparseOverImagePercent, embeddedVisualCount } = source.visualCoverage;
      if (sparseOverImagePercent !== undefined) {
        requireProtocol(typeof sparseOverImagePercent === 'number' && Number.isSafeInteger(sparseOverImagePercent)
          && sparseOverImagePercent >= 1 && sparseOverImagePercent <= 100);
        headerNotes.push({ reason: 'sparse-text-over-image', text: pdfSparseTextNote(page, sparseOverImagePercent) });
      } else if (embeddedVisualCount !== undefined) {
        requireProtocol(rasterNote === undefined && typeof embeddedVisualCount === 'number'
          && Number.isSafeInteger(embeddedVisualCount) && embeddedVisualCount >= 1 && embeddedVisualCount <= 256);
        headerNotes.push({ reason: 'visual-graphics-note', text: pdfVisualGraphicsNote(page, embeddedVisualCount) });
      } else {
        requireProtocol(false);
      }
    }
    const vectors = source.vectorDiagramClusters;
    let pageVectorAlert: PdfDiagnosticAlert | undefined;
    if (vectors !== undefined) {
      requireProtocol(page !== undefined && Array.isArray(vectors) && vectors.length >= 1 && vectors.length <= MAX_PDF_VECTOR_REGIONS
        && vectors.every(box => Array.isArray(box) && box.length === 4
          && box.every(coord => typeof coord === 'number' && Number.isFinite(coord) && coord >= 0)
          && box[0] < box[2] && box[1] < box[3]));
      headerNotes.push({ reason: PDF_VECTOR_NOTE_REASON, text: pdfVectorDiagramNote(page, vectors.length) });
      pageVectorAlert = pdfVectorDiagramAlert(vectors.length);
      vectorAlerts.push({ page, ...pageVectorAlert });
    }
    const declaredEmpty = declarationLines !== undefined && pdfWhitespaceOnly(source.text)
      && Array.isArray(source.declarations) && source.declarations.some((item: unknown) => object(item) && item.kind === 'ActualText');
    const seenDeclarationLines = new Set<number>();
    const ordinarySourceLines = new Set<number>();
    requireProtocol(object(pageDiagnostics) && pageDiagnostics.page === page && ['known-loss', 'not-verified'].includes(String(pageDiagnostics.semanticQuality)) && Array.isArray(pageDiagnostics.alerts));
    const expectedVectorAlerts = canonicalJson(pageVectorAlert ? [pageVectorAlert] : []);
    requireProtocol(Array.isArray(source.diagnostics.alerts)
      && canonicalJson(source.diagnostics.alerts.filter(vectorAlert)) === expectedVectorAlerts
      && canonicalJson(pageDiagnostics.alerts.filter(vectorAlert)) === expectedVectorAlerts);
    if (pageVectorAlert) requireProtocol(pageDiagnostics.alerts.filter(alert => object(alert) && alert.code === PDF_VISUAL_GRAPHICS_CODE).length === 1);
    const dots = emphasisEvidence(declarations);
    const dotAlerts = pageDiagnostics.alerts.filter(item => object(item) && item.code === 'PDF_EMPHASIS_ALTERNATE');
    requireProtocol(canonicalJson(pageDiagnostics.underDots) === canonicalJson(dots)
      && canonicalJson(source.diagnostics.underDots) === canonicalJson(dots)
      && (dots?.alternates?.length ? dotAlerts.length === 1 && dotAlerts[0].count === dots.alternates.length
        && pageDiagnostics.semanticQuality === 'known-loss' : dotAlerts.length === 0));
    const repairs = canonicalJson(fontCodeRepairs(declarations));
    requireProtocol(canonicalJson(pageDiagnostics.fontCodeRepairs) === repairs && canonicalJson(source.diagnostics.fontCodeRepairs) === repairs);
    validatePdfDeclarationCoverage(pageDiagnostics.declarationIssues, pageDiagnostics.alerts);
    requireProtocol(canonicalJson(pageDiagnostics.declarationIssues) === canonicalJson(source.diagnostics.declarationIssues));
    const puaPolicy = object(metadata.textPolicy) ? metadata.textPolicy.puaPolicy : undefined;
    const pageMappings = sourceMap.lines.slice(next - 1, entry.endLine);
    const glyphReadings = validateGlyphReadings(source.text, declarations, source.diagnostics, pageDiagnostics, pageMappings,
      source.wrapHyphenOffsets as number[] | undefined);
    let replacements = new Map<number, string>();
    if (puaPolicy !== undefined) {
      const conflict = validatePuaEvidence(puaPolicy, source.text, source.diagnostics, pageDiagnostics,
        pageMappings, declarations, config.recoveryMode);
      if (conflict && page !== undefined) conflictAlerts.push({ ...conflict, page });
      replacements = pdfReadingReplacements(source.text, pageDiagnostics.pua as PdfPuaAudit, glyphReadings);
    }
    const panelCount = object(pageDiagnostics.layout) ? pageDiagnostics.layout.panelCount : undefined;
    requireProtocol(panelCount === (object(source.diagnostics.layout) ? source.diagnostics.layout.panelCount : undefined));
    requireProtocol(panelCount === undefined || typeof panelCount === 'number');
    let panelValidation: PdfPanelValidation | undefined;
    if (panelCount !== undefined) {
      requireProtocol(puaPolicy !== undefined && object(pageDiagnostics.pua) && Array.isArray(pageDiagnostics.pua.mappings));
      panelValidation = new PdfPanelValidation(source.text, panelCount, expectedPolicy, replacements);
    }
    let rawLines: string[] | undefined, rawLineOffsets: number[] | undefined;
    const mergedSourceLines = new Set<number>();
    let mergedContinuationThrough = 0;
    let mergedRule: string | undefined;
    let mergedDeclarationEvidence: PdfLineDeclarationEvidence | undefined;
    let reorderedContinuationThrough = 0;
    const frames = source.figureFrames;
    requireProtocol(frames === undefined || Array.isArray(frames) && frames.length >= 1 && frames.length <= 128
      && frames.every(bbox => Array.isArray(bbox) && bbox.length === 4
        && bbox.every(coord => typeof coord === 'number' && Number.isFinite(coord) && coord >= 0)
        && bbox[0] < bbox[2] && bbox[1] < bbox[3]));
    let nextFigure = 0, openFigure: number[] | undefined, figureLines = 0;
    let figureValidation: PdfFigureValidation | undefined, labelContinuationThrough = 0;
    let tableRows = 0;
    let tableStart = Infinity, tableEnd = 0;
    const tableCells: PdfTableCells = [];
    let previousTableRow: { line: number; remaining: number[]; bbox: number[] } | undefined;
    for (let line = next; line <= entry.endLine; line++) {
      const mapping = sourceMap.lines[line - 1];
      requireProtocol(object(mapping) && mapping.line === line && mapping.page === page);
      const sourceLine = mapping.origin === 'source' && typeof mapping.sourceLine === 'number' ? mapping.sourceLine : undefined;
      let expectedDeclarations = line <= mergedContinuationThrough ? mergedDeclarationEvidence
        : sourceLine === undefined ? undefined : pdfLineDeclarationEvidence(declarationLines, [sourceLine]);
      requireProtocol(sourceLine === undefined || !mergedSourceLines.has(sourceLine));
      const merged = mapping.mergedSourceLines !== undefined;
      const scriptJoin = Array.isArray(mapping.rules) && mapping.rules.includes(PDF_SCRIPT_JOIN_RULE);
      const printedJoin = Array.isArray(mapping.rules) && mapping.rules.includes(PDF_NUMBER_JOIN_RULE);
      const rule = printedJoin ? PDF_NUMBER_JOIN_RULE : scriptJoin ? PDF_SCRIPT_JOIN_RULE : undefined;
      requireProtocol(!(scriptJoin && printedJoin) && merged === (mapping.mergedJoiners !== undefined)
        && (merged ? sourceLine !== undefined && line > mergedContinuationThrough && rule !== undefined
          : rule === (line <= mergedContinuationThrough ? mergedRule : undefined)));
      if (merged) mergedRule = rule;
      const label = Array.isArray(mapping.rules) && mapping.rules.includes(PDF_FIGURE_LABELS);
      requireProtocol(label || mapping.figureLabels === undefined && line > labelContinuationThrough);
      if (sourceLine !== undefined && !label) ordinarySourceLines.add(sourceLine);
      if (sourceLine !== undefined && declarationLines?.has(sourceLine)) seenDeclarationLines.add(sourceLine);
      if (line === next) requireProtocol(mapping.origin === 'generated' && mapping.reason === 'page-marker' && mapping.bbox === undefined && mapping.sourceStart === undefined && mapping.sourceEnd === undefined);
      else if (line > next && line <= next + headerNotes.length) {
        const expectedNote = headerNotes[line - next - 1]!;
        requireProtocol(mapping.origin === 'generated' && mapping.reason === expectedNote.reason
          && lines[line - 1] === expectedNote.text && mapping.bbox === undefined && mapping.sourceStart === undefined && mapping.sourceEnd === undefined);
      }
      else if (mapping.origin === 'generated' && mapping.reason === 'panel-marker') {
        requireProtocol(panelValidation);
        panelValidation.marker(mapping, lines[line - 1]!);
      }
      else if (mapping.origin === 'generated' && mapping.reason === 'figure-text-start') {
        requireProtocol(!openFigure && !panelValidation && frames?.[nextFigure] && mapping.figure === nextFigure + 1
          && canonicalJson(mapping.bbox) === canonicalJson(frames[nextFigure]) && mapping.coordinateOrigin === 'TOPLEFT'
          && mapping.unit === 'pdf-point' && (mapping.composite === undefined || mapping.composite === true)
          && lines[line - 1] === pdfFigureStart(page, nextFigure + 1, mapping.composite === true));
        if (mapping.labelSourceRange !== undefined) {
          requireProtocol(mapping.composite === true);
          rawLines ??= pdfSourceLines(source.text);
          figureValidation = new PdfFigureValidation(rawLines, mapping.labelSourceRange);
        }
        openFigure = frames[nextFigure++];
        figureLines = 0;
      }
      else if (mapping.origin === 'generated' && mapping.reason === 'figure-text-end') {
        requireProtocol(openFigure && figureLines >= 2 && mapping.figure === nextFigure && lines[line - 1] === '[end figure text]');
        if (figureValidation) {
          for (const n of figureValidation.finish()) {
            requireProtocol(!ordinarySourceLines.has(n) && !mergedSourceLines.has(n));
            mergedSourceLines.add(n);
          }
          figureValidation = undefined;
        }
        openFigure = undefined;
      }
      else if (mapping.origin === 'generated') requireProtocol((mapping.reason === 'layout-region-marker' && ['page-note', 'page-margin', 'page-metadata'].includes(String(mapping.contentLayer))
        || mapping.reason === 'visual-only-page' && lines[line - 1] === PDF_VISUAL_ONLY_MARKER
        || mapping.reason === 'declared-empty-page' && declaredEmpty && lines[line - 1] === '[no reading text; page contains a blank text alternative]')
        && mapping.sourceStart === undefined && mapping.sourceEnd === undefined);
      else {
        const bounds = mapping.bbox;
        requireProtocol(mapping.origin === 'source' && mapping.mapping === 'physical-page-only' && (bounds === null || Array.isArray(bounds) && bounds.length === 4 && bounds.every(value => typeof value === 'number' && Number.isFinite(value)) && bounds[0] <= bounds[2] && bounds[1] <= bounds[3] && mapping.coordinateOrigin === 'TOPLEFT' && mapping.unit === 'pdf-point') && Array.isArray(mapping.rules) && mapping.rules.every(rule => typeof rule === 'string'));
        if (openFigure) {
          requireProtocol(Array.isArray(bounds) && mapping.contentLayer === 'body'
            && bounds[0] >= openFigure[0]! && bounds[1] >= openFigure[1]! && bounds[2] <= openFigure[2]! && bounds[3] <= openFigure[3]!);
          if (!mapping.rules.includes('generated-continuation-prefix')) figureLines++;
        }
        if (mapping.rules.includes('ruled-table-row')) {
          requireProtocol(sourceLine === undefined && Array.isArray(bounds) && bounds[0] < bounds[2] && bounds[1] < bounds[3]
            && mapping.bboxScope === 'source-table-row' && mapping.contentLayer === 'body');
          rawLines ??= pdfSourceLines(source.text);
          rawLineOffsets ??= pdfSourceLineOffsets(source.text);
          const projectCell = pdfTableCellProjector(rawLineOffsets, replacements);
          const { first, end, cells, remaining } = verifyTableRow(rawLines, lines[line - 1]!, mapping, projectCell, previousTableRow?.remaining);
          requireProtocol(mapping.openTop === undefined || mapping.openTop === true && !previousTableRow);
          if (previousTableRow) {
            requireProtocol(previousTableRow.line + 1 === line && previousTableRow.remaining.length === cells.length
              && previousTableRow.bbox[0] === bounds[0] && previousTableRow.bbox[2] === bounds[2]);
            const gap = bounds[1] - previousTableRow.bbox[3]!;
            const empty = mapping.emptyRowsBefore;
            requireProtocol(empty === undefined ? gap === 0 : typeof empty === 'number' && Number.isSafeInteger(empty)
              && empty >= 1 && empty <= 254 && gap >= 4 * empty && previousTableRow.remaining.every(count => count === 0));
          } else requireProtocol(mapping.emptyRowsBefore === undefined);
          tableStart = Math.min(tableStart, first);
          tableEnd = Math.max(tableEnd, end);
          for (const cell of cells) tableCells.push(cell);
          previousTableRow = { line, remaining, bbox: bounds };
          tableRows++;
        } else requireProtocol(mapping.cells === undefined && mapping.sourceLineRange === undefined && mapping.cellSpans === undefined
          && mapping.cellLineContinuations === undefined && mapping.emptyRowsBefore === undefined && mapping.openTop === undefined);
        const continued = mapping.rules.includes('generated-continuation-prefix');
        let figureText: string | undefined;
        if (label) {
          requireProtocol(openFigure && figureValidation && !merged && sourceLine !== undefined
            && continued === (line <= labelContinuationThrough) && !mapping.rules.includes('symbol-control-byte-decode'));
          const row = figureValidation.row(mapping, continued);
          if (!continued) figureText = row.text;
          expectedDeclarations = pdfLineDeclarationEvidence(declarationLines, row.sources);
          for (const n of row.sources) if (declarationLines?.has(n)) seenDeclarationLines.add(n);
        } else requireProtocol(!figureValidation);
        const reordered = mapping.rules.includes('horizontal-glyph-order');
        const inlineOrder = mapping.inlineSourceRangesUtf16;
        requireProtocol((inlineOrder !== undefined) === (reordered && !continued));
        if (continued && !panelValidation) requireProtocol(reordered === (line <= reorderedContinuationThrough));
        if (inlineOrder !== undefined) {
          requireProtocol(sourceLine !== undefined && Number.isSafeInteger(sourceLine) && sourceLine > 0
            && mapping.transformationScope === 'source-line-before-wrap');
          rawLines ??= pdfSourceLines(source.text);
          verifyInlineOrder(rawLines[sourceLine - 1], inlineOrder);
        }
        const annotated = mapping.rules.includes('inline-style-annotation');
        requireProtocol((mapping.inlineStyles !== undefined) === (annotated && !continued));
        const hasReadings = mapping.glyphReadings !== undefined || mapping.puaMappings !== undefined || mapping.unmappedPuaMarkers !== undefined;
        if (figureText !== undefined || mapping.inlineStyles !== undefined || merged || inlineOrder !== undefined
          || hasReadings && !mapping.rules.includes('ruled-table-row') && !mapping.rules.includes('symbol-control-byte-decode')) {
          requireProtocol(sourceLine !== undefined && Number.isSafeInteger(sourceLine)
            && mapping.transformationScope === 'source-line-before-wrap'
            && !mapping.rules.includes('symbol-control-byte-decode'));
          if (merged) {
            const sourceNumbers = mapping.mergedSourceLines;
            const joiners = mapping.mergedJoiners;
            rawLines ??= pdfSourceLines(source.text);
            requireProtocol(!continued && !panelValidation && !openFigure && !mapping.rules.includes('ruled-table-row')
              && mapping.contentLayer === 'body' && Array.isArray(bounds) && mapping.bboxScope === 'source-native-line-union'
              && mapping.inlineSourceRangesUtf16 === undefined && mapping.puaMappings === undefined && mapping.unmappedPuaMarkers === undefined
              && Array.isArray(sourceNumbers) && sourceNumbers[0] === sourceLine && sourceNumbers.length >= 2
              && sourceLine >= 1 && sourceLine <= rawLines.length
              && Array.isArray(joiners) && joiners.length === sourceNumbers.length - 1);
            if (printedJoin) {
              const content = sourceNumbers[1];
              requireProtocol(mapping.layoutEvidence === 'printed-line-number-column' && printedNumber.test(rawLines[sourceLine - 1]!)
                && sourceNumbers.length === 2 && Number.isSafeInteger(content) && content > 0 && content <= rawLines.length
                && rawLines[content - 1]!.trim() && typeof joiners[0] === 'string' && /^ {1,48}$/u.test(joiners[0]));
            } else {
              requireProtocol(sourceLine + sourceNumbers.length - 1 <= rawLines.length
                && sourceNumbers.every((value, index) => value === sourceLine + index)
                && joiners.every(value => value === '' || value === ' '));
            }
            expectedDeclarations = mergedDeclarationEvidence = pdfLineDeclarationEvidence(declarationLines, sourceNumbers);
            for (const successor of sourceNumbers.slice(1)) {
              requireProtocol(!ordinarySourceLines.has(successor) && !mergedSourceLines.has(successor));
              ordinarySourceLines.add(successor);
              mergedSourceLines.add(successor);
              if (declarationLines?.has(successor)) seenDeclarationLines.add(successor);
            }
          }
          if (!panelValidation) {
            rawLines ??= pdfSourceLines(source.text);
            rawLineOffsets ??= pdfSourceLineOffsets(source.text);
            const rawLine = rawLines[sourceLine - 1];
            requireProtocol(rawLine !== undefined);
            const decode = (from: number, to: number) => decodePdfPuaFragment(rawLine.slice(from, to),
              rawLineOffsets![sourceLine - 1]! + from, replacements);
            const input = figureText !== undefined ? figureText : merged
              ? (mapping.mergedSourceLines as number[]).map((number, index) =>
                ((mapping.mergedJoiners as string[])[index - 1] ?? '') + rawLines![number - 1]).join('')
              : inlineOrder?.map(([start, end]) => decode(start, end)).join('') ?? decode(0, rawLine.length);
            const styles = mapping.inlineStyles;
            requireProtocol(styles === undefined || validPdfInlineStyles(styles, input));
            const styled = renderPdfInlineStyles(input, styles ?? []);
            const grouped = reordered || mapping.rules.includes('symbol-control-byte-decode') ? styled.text
              : compactPdfGlyphRuns(styled.text, mapping.glyphReadings as PdfGlyphReading[] | undefined, expectedPolicy.pdfGlyphRunMin);
            requireProtocol(mapping.rules.includes('group-unresolved-font-codes') === (grouped !== styled.text));
            for (const [i, part] of Array.from(projectPdfLineText(grouped, expectedPolicy, false)).entries()) {
              const nextMapping = sourceMap.lines[line + i - 1];
              requireProtocol(line + i <= entry.endLine && lines[line + i - 1] === part.value
                && nextMapping?.origin === 'source' && nextMapping.sourceLine === sourceLine && Array.isArray(nextMapping.rules)
                && nextMapping.rules.includes('horizontal-glyph-order') === reordered
                && nextMapping.rules.includes('generated-continuation-prefix') === part.continued);
              if (figureText !== undefined) labelContinuationThrough = line + i;
              if (merged) mergedContinuationThrough = line + i;
              if (reordered) reorderedContinuationThrough = line + i;
            }
          }
        }
        if (mapping.softHyphens !== undefined) {
          const projectedLine = lines[line - 1]!;
          requireProtocol(sourceLine !== undefined && !continued && Array.isArray(mapping.softHyphens)
            && mapping.softHyphens.length > 0 && mapping.softHyphens.every((offset, i, offsets) =>
              Number.isSafeInteger(offset) && offset >= 0 && (i === 0 || offset > offsets[i - 1])
              && pdfSoftHyphenGlyph.test(projectedLine[offset] ?? '')));
        }
        if (panelValidation) {
          requireProtocol(mapping.rules.includes('framed-panel-fragment'));
          panelValidation.fragment(mapping, sourceLine, continued, lines[line - 1]!);
        } else requireProtocol(mapping.sourceRangeUtf16 === undefined && mapping.panel === undefined);
      }
      const expectedRange = expectedDeclarations?.declarationRange;
      const expectedPerLine = expectedDeclarations?.sourceLineDeclarationRanges;
      requireProtocol((mapping.declarationRange === expectedRange
          || canonicalJson(mapping.declarationRange) === canonicalJson(expectedRange))
        && (mapping.sourceLineDeclarationRanges === expectedPerLine
          || canonicalJson(mapping.sourceLineDeclarationRanges) === canonicalJson(expectedPerLine))
        && Boolean(expectedDeclarations) === (Array.isArray(mapping.rules) && mapping.rules.includes('source-declared-text'))
        && (!expectedDeclarations || mapping.transformationScope === 'source-line-before-wrap'));
      if (line !== next) requireProtocol(!/^\s*\[page [1-9]\d*\]\s*$/.test(lines[line - 1]!));
    }
    if (previousTableRow) {
      requireProtocol(previousTableRow.remaining.every(count => count === 0) && tableCoversSource(tableCells, [tableStart, tableEnd], rawLines!));
      for (let native = tableStart; native < tableEnd; native++) {
        requireProtocol(!ordinarySourceLines.has(native));
        if (declarationLines?.has(native)) seenDeclarationLines.add(native);
      }
    }
    requireProtocol(!openFigure && nextFigure === (frames?.length ?? 0));
    requireProtocol(tableRows === (object(pageDiagnostics.layout) ? pageDiagnostics.layout.tableRows ?? 0 : 0));
    requireProtocol(tableRows === (object(source.diagnostics.layout) ? source.diagnostics.layout.tableRows ?? 0 : 0));
    panelValidation?.finish();
    requireProtocol(declaredEmpty || seenDeclarationLines.size === (declarationLines?.size ?? 0));
    next = entry.endLine + 1;
  }
  requireProtocol(next === lines.length + 1);
  requireProtocol(canonicalJson(diagnostics.alerts.filter(vectorAlert)) === canonicalJson(vectorAlerts));
  requireProtocol(diagnostics.semanticQuality === (diagnostics.pages.some(page => object(page) && page.semanticQuality === 'known-loss') ? 'known-loss' : 'not-verified'));
  if (object(metadata.textPolicy) && metadata.textPolicy.puaPolicy !== undefined) {
    requireProtocol(canonicalJson(diagnostics.alerts.filter(alert => object(alert) && alert.code === PDF_PUA_CONFLICT_CODE)) === canonicalJson(conflictAlerts));
    requireProtocol(object(diagnostics.counts));
    for (const key of ['privateUseCharacters', 'decodedPrivateUseCharacters', 'unresolvedPrivateUseCharacters']) {
      requireProtocol(diagnostics.counts[key] === diagnostics.pages.reduce((sum: number, page: unknown) => {
        requireProtocol(object(page) && object(page.counts) && typeof page.counts[key] === 'number');
        return sum + page.counts[key];
      }, 0));
    }
  }
}

function verifyTableRow(raw: readonly string[], reading: string, mapping: Record<string, unknown>,
  projectCell: ReturnType<typeof pdfTableCellProjector>, occupied?: readonly number[]) {
  const { sourceLineRange, cells, cellSpans, cellLineContinuations } = mapping;
  requireProtocol(Array.isArray(sourceLineRange) && sourceLineRange.length === 2);
  const [first, end] = sourceLineRange;
  requireProtocol(Number.isSafeInteger(first) && Number.isSafeInteger(end) && first >= 1 && first < end && end <= raw.length + 1);
  requireProtocol(Array.isArray(cells) && cells.length >= 2 && cells.length <= 48 && cells.some(cell => Array.isArray(cell) && cell.length));
  requireProtocol(cells.every(cell => Array.isArray(cell) && cell.every(span =>
    Array.isArray(span) && span.length === 3 && span.every(Number.isSafeInteger))));
  const spans: PdfTableCells = cells;
  const remaining = verifyTableCellSpans(spans, cellSpans, occupied);
  requireProtocol(cellLineContinuations === undefined || Array.isArray(cellLineContinuations) && cellLineContinuations.length === spans.length
    && cellLineContinuations.every((indices, column) => Array.isArray(indices) && indices.every((index, i) =>
      Number.isSafeInteger(index) && index > (indices[i - 1] ?? 0) && index < spans[column]!.length)));
  let hasFirst = false, hasLast = false;
  for (const cell of spans) for (const [line, start, stop] of cell) {
    requireProtocol(line >= first && line < end && start >= 0 && start < stop && stop <= raw[line - 1]!.length);
    hasFirst ||= line === first;
    hasLast ||= line === end - 1;
  }
  requireProtocol(hasFirst && hasLast && renderPdfTableRow({ cells: spans, cellSpans: cellSpans as PdfTableCellSpans | undefined,
    cellLineContinuations }, raw, projectCell) === reading);
  return { first, end, cells: spans, remaining };
}

function verifyTableCellSpans(cells: PdfTableCells, spans: unknown, occupied?: readonly number[]): number[] {
  requireProtocol(spans === undefined || Array.isArray(spans) && spans.length === cells.length);
  const remaining = Array<number>(cells.length).fill(0);
  for (let column = 0; column < cells.length;) {
    const span = spans?.[column];
    const fromPrior = occupied?.[column] ?? 0;
    if (fromPrior) {
      requireProtocol(span === null && !cells[column]!.length);
      remaining[column++] = fromPrior - 1;
      continue;
    }
    requireProtocol(spans === undefined || Array.isArray(span) && span.length === 2 && span.every(Number.isSafeInteger));
    const [rows, columns] = span ?? [1, 1];
    requireProtocol(rows >= 1 && rows <= 256 && columns >= 1 && column + columns <= cells.length);
    remaining[column] = rows - 1;
    for (let next = column + 1; next < column + columns; next++) {
      requireProtocol(!occupied?.[next] && spans?.[next] === null && !cells[next]!.length);
      remaining[next] = rows - 1;
    }
    column += columns;
  }
  return remaining;
}

function verifyInlineOrder(raw: string | undefined, ranges: unknown): asserts ranges is [number, number][] {
  requireProtocol(typeof raw === 'string' && Array.isArray(ranges) && ranges.length > 0 && ranges.length <= raw.length);
  const ordered: [number, number][] = [];
  for (const range of ranges) {
    requireProtocol(Array.isArray(range) && range.length === 2);
    const [start, end] = range;
    requireProtocol(Number.isSafeInteger(start) && Number.isSafeInteger(end) && start >= 0 && start < end && end <= raw.length);
    requireProtocol(!/[\udc00-\udfff]/u.test(raw[start]!) && !/[\ud800-\udbff]/u.test(raw[end - 1]!));
    ordered.push([start, end]);
  }
  let offset = 0;
  for (const [start, end] of ordered.sort((a, b) => a[0] - b[0])) {
    requireProtocol(start >= offset && /^ *$/.test(raw.slice(offset, start)));
    offset = end;
  }
  requireProtocol(/^ *$/.test(raw.slice(offset)));
}

const hexDigest = (value: unknown) => typeof value === 'string' && /^[a-f0-9]{64}$/.test(value);
const nonnegativeInteger = (value: unknown): value is number => typeof value === 'number' && Number.isSafeInteger(value) && value >= 0;
const sourceObjectReference = (value: unknown): value is string => typeof value === 'string' && /^\d+ \d+ R$/.test(value);

function validatePuaLockedFont(mapping: Record<string, unknown>) {
  requireProtocol(typeof mapping.sourceFont === 'string' && typeof mapping.baseFont === 'string');
  const name = withoutPdfFontSubset(mapping.sourceFont), table = symbolFontTable(name);
  requireProtocol(table && !/ regular$/i.test(name) && name === withoutPdfFontSubset(mapping.baseFont));
  requireProtocol(mapping.embedded ? hexDigest(mapping.embeddedFontSha256) && typeof mapping.embeddedFontName === 'string'
    && symbolFontTable(withoutPdfFontSubset(mapping.embeddedFontName)) === table
    : mapping.embeddedFontSha256 === undefined && mapping.embeddedFontName === undefined);
  return table;
}

function validatePuaTableMapping(mapping: Record<string, unknown>, code: number) {
  const table = validatePuaLockedFont(mapping);
  const [decoded, proof] = decodeSymbol(table.name, code.toString(16));
  requireProtocol(decoded && mapping.decoded === decoded && mapping.mappedByte === proof.mappedByte
    && mapping.canonicalFont === table.name && mapping.mapVersion === table.evidence.mapVersion
    && mapping.mapSha256 === table.evidence.mapSha256 && mapping.basis === table.evidence.source
    && mapping.encodingReduction === proof.encodingReduction && mapping.glyphName === proof.glyphName && mapping.component === proof.component);
}

function validatePuaCid(mapping: Record<string, unknown>, source: Record<string, unknown> & { sourceCode: string }) {
  requireProtocol(mapping.embedded === true && hexDigest(mapping.embeddedFontSha256) && sourceObjectReference(mapping.fontProgramId)
    && (mapping.encoding === 'Identity-H' || mapping.encoding === 'Identity-V')
    && /^[0-9A-F]{4}$/.test(source.sourceCode) && Number.parseInt(source.sourceCode, 16) === mapping.cid
    && nonnegativeInteger(mapping.glyphId) && mapping.glyphId > 0 && mapping.glyphId <= 65535
    && (mapping.cidToGidMap === 'Identity' ? mapping.cid === mapping.glyphId : sourceObjectReference(mapping.cidToGidMap)
      || mapping.cidToGidMap === `${source.fontId}/DescendantFonts/0/CIDToGIDMap`));
}

function validatePuaMapping(mapping: Record<string, unknown>, point: number, declaration: PdfLogicalDeclaration | undefined) {
  requireProtocol(declaration?.kind !== 'ActualText' && typeof mapping.sourceFont === 'string' && mapping.sourceFont.length > 0
    && typeof mapping.baseFont === 'string' && mapping.baseFont.length > 0 && pdfiumFontNamesMatch(mapping.baseFont, mapping.sourceFont));
  const { rule, source, glyphId, glyphName, mappedByte, programOffset } = mapping;
  const cff = mapping.cffGlyphId !== undefined || mapping.cffEncoding !== undefined;
  requireProtocol(!cff || rule === 'source-glyph-name');
  const noCid = glyphId === undefined && mapping.cid === undefined && mapping.encoding === undefined && mapping.cidToGidMap === undefined;
  const noProgram = mapping.fontProgramId === undefined && programOffset === undefined;
  if (rule === 'declared-font-map') {
    requireProtocol(source === undefined && noCid && noProgram && mapping.embedded === false);
    validatePuaTableMapping(mapping, point);
    return;
  }
  requireProtocol(isFontPuaTarget(mapping.decoded) && validPdfGlyphSource(source) && source.codeCount === 1);
  if (declaration?.kind === 'ToUnicode') {
    const { cmapId, ...anchor } = declaration.source;
    requireProtocol(declaration.text === String.fromCodePoint(point) && canonicalJson(source) === canonicalJson(anchor));
  }
  if (rule === 'source-symbol-byte') {
    requireProtocol(nonnegativeInteger(mappedByte) && mappedByte <= 255 && programOffset === undefined);
    validatePuaTableMapping(mapping, mappedByte);
    if (source.sourceCode.length === 2) {
      const name = withoutPdfFontSubset(mapping.sourceFont);
      requireProtocol((name === 'Symbol' || name === 'ZapfDingbats') && mapping.embedded === false && noCid && noProgram
        && /^[0-9A-F]{2}$/.test(source.sourceCode) && Number.parseInt(source.sourceCode, 16) === mappedByte);
    } else validatePuaCid(mapping, source);
    return;
  }
  requireProtocol(mappedByte === undefined && mapping.canonicalFont === undefined && mapping.mapVersion === undefined
    && mapping.mapSha256 === undefined && mapping.encodingReduction === undefined && mapping.component === undefined);
  if (rule === 'source-glyph-name') {
    requireProtocol(/^[0-9A-F]{2}$/.test(source.sourceCode) && mapping.basis === 'glyph-name' && noCid);
    if (cff) {
      requireProtocol(programOffset === undefined && mapping.embedded === true && validCffGlyphEvidence(mapping, mapping.decoded));
    } else if (programOffset !== undefined) {
      requireProtocol(mapping.embedded === true && hexDigest(mapping.embeddedFontSha256) && sourceObjectReference(mapping.fontProgramId)
        && nonnegativeInteger(programOffset) && programOffset < 64 * 1024 && type1GlyphText(glyphName) === mapping.decoded);
    } else requireProtocol(noProgram && simplePdfGlyphName(validatePuaLockedFont(mapping), glyphName) === mapping.decoded);
    return;
  }
  validatePuaCid(mapping, source);
  requireProtocol(programOffset === undefined && (rule === 'reverse-cmap' || rule === 'reverse-cmap-alias' || rule === 'glyph-name')
    && mapping.basis === rule && (glyphName === undefined ? rule !== 'glyph-name' : glyphNameToUnicode(glyphName) === mapping.decoded));
}

function validatePuaConflict(mapping: Record<string, unknown>, point: number) {
  const { rule, decoded: text, glyphId, glyphName, mappedByte, conflict } = mapping;
  requireProtocol(isFontPuaConflict(conflict) && canonicalJson(conflict.selected) === canonicalJson({ rule, text, glyphId, glyphName, mappedByte }));
  requireProtocol(typeof mapping.baseFont === 'string');
  const name = withoutPdfFontSubset(mapping.baseFont);
  const table = / regular$/i.test(name) ? undefined : symbolFontTable(name);
  for (const alternative of conflict.alternatives) {
    const { text, rule, glyphId: id, glyphName: name, mappedByte: byte } = alternative;
    if (rule === 'declared-font-map' || rule === 'source-symbol-byte') {
      requireProtocol(table && byte !== undefined && id === (rule === 'declared-font-map' ? undefined : glyphId));
      const [expected, evidence] = decodeSymbol(table.name, (rule === 'declared-font-map' ? point : byte).toString(16));
      requireProtocol(expected === text && evidence.mappedByte === byte && evidence.glyphName === name);
    } else {
      requireProtocol(glyphId !== undefined && id === glyphId && byte === undefined && rule !== 'source-glyph-name'
        && (name === undefined ? rule !== 'glyph-name' : glyphNameToUnicode(name) === text));
    }
  }
  return conflict;
}

function validatePuaEvidence(policy: unknown, rawText: string, rawDiagnostics: Record<string, unknown>, diagnostics: Record<string, unknown>,
  lines: unknown[], declarations: readonly PdfLogicalDeclaration[], mode: RecoveryMode) {
  const expected = pdfPuaPolicy(mode);
  requireProtocol(canonicalJson(policy) === canonicalJson(expected));
  requireProtocol(object(diagnostics.counts) && object(diagnostics.pua) && object(rawDiagnostics.pua));
  requireProtocol(rawDiagnostics.page === diagnostics.page && rawDiagnostics.semanticQuality === diagnostics.semanticQuality && canonicalJson(rawDiagnostics.counts) === canonicalJson(diagnostics.counts) && canonicalJson(rawDiagnostics.alerts) === canonicalJson(diagnostics.alerts));
  const counts = diagnostics.counts, audit = diagnostics.pua;
  requireProtocol(audit.policy === expected.version && audit.mappingScope === expected.mappingScope && Array.isArray(audit.mappings) && audit.mappings.length <= expected.maxAuditCharacters);
  const rawAudit = rawDiagnostics.pua;
  for (const key of ['policy', 'mappingScope', 'rawPrivateUseCharacters', 'decodedPrivateUseCharacters', 'unresolvedPrivateUseCharacters', 'reason']) requireProtocol(rawAudit[key] === audit[key]);
  requireProtocol(Array.isArray(rawAudit.mappings) && rawAudit.mappings.length === audit.mappings.length);
  let total = 0, declarationIndex = 0;
  const protectedOffsets: number[] = [];
  const positions = new Map<number, { point: number; line: number }>();
  for (const { character, offset, line } of sourceScalars(rawText)) {
    const point = character.codePointAt(0)!;
    if (!isPuaCode(point)) continue;
    total++;
    while (declarationIndex < declarations.length && declarations[declarationIndex]!.logicalRange[1] <= offset) declarationIndex++;
    const declaration = declarations[declarationIndex];
    if (declaration?.kind === 'ActualText' && declaration.logicalRange[0] <= offset) protectedOffsets.push(offset);
    else if (total <= expected.maxAuditCharacters) positions.set(offset, { point, line });
  }
  requireProtocol(canonicalJson(audit.protectedOffsets) === canonicalJson(protectedOffsets.length ? protectedOffsets : undefined)
    && canonicalJson(audit.protectedOffsets) === canonicalJson(rawAudit.protectedOffsets));
  requireProtocol(counts.privateUseCharacters === total && audit.rawPrivateUseCharacters === total && nonnegativeInteger(counts.decodedPrivateUseCharacters) && nonnegativeInteger(counts.unresolvedPrivateUseCharacters));
  requireProtocol(counts.decodedPrivateUseCharacters === audit.mappings.length && counts.unresolvedPrivateUseCharacters === total - audit.mappings.length - protectedOffsets.length && audit.decodedPrivateUseCharacters === counts.decodedPrivateUseCharacters && audit.unresolvedPrivateUseCharacters === counts.unresolvedPrivateUseCharacters);
  const budgetExceeded = total > expected.maxAuditCharacters;
  requireProtocol(budgetExceeded ? audit.reason === 'pua-audit-budget' && audit.mappings.length === 0
    : audit.reason === undefined || audit.reason === 'character-text-does-not-exactly-match-native-text' && audit.mappings.length === 0);
  const evidence = new Map<number, string>();
  const conflicts: Pick<PuaMapping, 'conflict' | 'sourceCodepoint'>[] = [];
  let previous = -1, at = 0;
  for (const [ordinal, mapping] of audit.mappings.entries()) {
    requireProtocol(canonicalJson(rawAudit.mappings[ordinal]) === canonicalJson(mapping));
    requireProtocol(object(mapping) && nonnegativeInteger(mapping.sourceOffsetUtf16) && mapping.sourceOffsetUtf16 > previous);
    previous = mapping.sourceOffsetUtf16;
    const original = positions.get(mapping.sourceOffsetUtf16);
    requireProtocol(original && mapping.sourceCodepoint === `U+${original.point.toString(16).toUpperCase().padStart(4, '0')}` && mapping.sourceLine === original.line);
    requireProtocol(typeof mapping.decoded === 'string' && mapping.decoded.length > 0 && mapping.decoded.length <= 64 && !/[\p{Cc}\p{Cf}\p{Cs}\ufffe\uffff]/u.test(mapping.decoded) && [...mapping.decoded].every(character => !isPuaCode(character.codePointAt(0)!)));
    requireProtocol(typeof mapping.pageTextObjectId === 'number' && Number.isSafeInteger(mapping.pageTextObjectId) && mapping.pageTextObjectId > 0 && typeof mapping.embedded === 'boolean');
    requireProtocol(mapping.mappingScope === expected.mappingScope);
    requireProtocol(validPdfFontRecovery(mapping.recovery, mode));
    if (mapping.cffGlyphId !== undefined) requireProtocol(validPdfCffRecovery(mapping.recovery, mapping, mode));
    while (at < declarations.length && declarations[at]!.logicalRange[1] <= previous) at++;
    const declaration = declarations[at];
    validatePuaMapping(mapping, original.point, declaration && declaration.logicalRange[0] <= previous ? declaration : undefined);
    if (mapping.conflict !== undefined) {
      const conflict = validatePuaConflict(mapping, original.point);
      if (object(mapping.recovery) && mapping.recovery.derivation !== 'heuristic') conflicts.push({ conflict, sourceCodepoint: mapping.sourceCodepoint });
    }
    evidence.set(mapping.sourceOffsetUtf16, canonicalJson(mapping));
  }
  const alert = pdfPuaConflictAlert(conflicts);
  requireProtocol(Array.isArray(diagnostics.alerts) && canonicalJson(diagnostics.alerts.filter(value => object(value) && value.code === PDF_PUA_CONFLICT_CODE))
    === canonicalJson(alert ? [alert] : []));
  requireProtocol(Array.isArray(audit.unmappedMarkers) && audit.unmappedMarkers.length === (budgetExceeded ? 0 : audit.unresolvedPrivateUseCharacters)
    && canonicalJson(audit.unmapped) === canonicalJson(audit.unmappedMarkers)
    && canonicalJson(audit.unmapped) === canonicalJson(rawAudit.unmapped) && canonicalJson(audit.unmappedMarkers) === canonicalJson(rawAudit.unmappedMarkers));
  const markers = new Map<number, string>();
  previous = -1;
  for (const marker of audit.unmappedMarkers) {
    requireProtocol(object(marker) && nonnegativeInteger(marker.sourceOffsetUtf16) && marker.sourceOffsetUtf16 > previous
      && !evidence.has(marker.sourceOffsetUtf16) && PDF_PUA_MARKER_REASONS.some(reason => reason === marker.reason));
    previous = marker.sourceOffsetUtf16;
    const original = positions.get(previous);
    requireProtocol(original && marker.sourceLine === original.line && marker.marker === symbolMarker(original.point)
      && marker.sourceCodepoint === marker.marker.slice(1, -1) && (audit.reason === undefined || marker.reason === audit.reason));
    requireProtocol(marker.source === undefined || validPdfGlyphSource(marker.source));
    requireProtocol(marker.glyphNames === undefined || Array.isArray(marker.glyphNames) && marker.glyphNames.length <= 8
      && marker.glyphNames.every(name => typeof name === 'string' && name.length <= 127));
    markers.set(previous, canonicalJson(marker));
  }
  const seen = new Set<number>(), seenMarkers = new Set<number>();
  let lineOffsets: number[] | undefined;
  for (const line of lines) {
    requireProtocol(object(line));
    for (const [items, index, found, rule] of [[line.puaMappings, evidence, seen, 'font-pua-decode'],
      [line.unmappedPuaMarkers, markers, seenMarkers, 'font-pua-marker']] as const) {
      if (items === undefined) continue;
      requireProtocol(line.origin === 'source' && Array.isArray(line.rules) && line.rules.includes(rule)
        && Array.isArray(items) && items.length > 0);
      for (const item of items) {
        requireProtocol(object(item) && nonnegativeInteger(item.sourceOffsetUtf16) && !found.has(item.sourceOffsetUtf16)
          && index.get(item.sourceOffsetUtf16) === canonicalJson(item));
        if (line.transformationScope === 'source-table-cells') lineOffsets ??= pdfSourceLineOffsets(rawText);
        const width = rawText.codePointAt(item.sourceOffsetUtf16)! > 0xffff ? 2 : 1;
        validatePdfFontEvidencePlacement(line, item, width, lineOffsets);
        found.add(item.sourceOffsetUtf16);
      }
    }
  }
  requireProtocol(seen.size === evidence.size && seenMarkers.size === markers.size);
  return alert;
}

function validatePdfFontEvidencePlacement(mapping: Record<string, unknown>, evidence: Record<string, unknown>,
  width: number, offsets?: readonly number[]) {
  if (mapping.transformationScope === 'source-line-before-wrap') {
    requireProtocol(mapping.sourceLine === evidence.sourceLine);
    return;
  }
  requireProtocol(mapping.transformationScope === 'source-table-cells' && Array.isArray(mapping.rules) && mapping.rules.includes('ruled-table-row')
    && Array.isArray(mapping.cells) && mapping.cells.every(cell => Array.isArray(cell) && cell.every(span => Array.isArray(span)
      && span.length === 3 && span.every(Number.isSafeInteger)))
    && nonnegativeInteger(evidence.sourceLine) && evidence.sourceLine > 0 && nonnegativeInteger(evidence.sourceOffsetUtf16)
    && offsets && evidence.sourceLine <= offsets.length && pdfTableCellCovers(mapping.cells, evidence.sourceLine,
      evidence.sourceOffsetUtf16 - offsets[evidence.sourceLine - 1]!, width));
}

function validateGlyphReadings(text: string, declarations: readonly PdfLogicalDeclaration[], raw: Record<string, unknown>,
  diagnostics: Record<string, unknown>, lines: unknown[], wrapHyphenOffsets: number[] | undefined): PdfGlyphReading[] {
  const readings = diagnostics.glyphReadings;
  requireProtocol(canonicalJson(raw.glyphReadings) === canonicalJson(readings)
    && (readings === undefined || Array.isArray(readings) && readings.length > 0));
  const entries = new Map<number, { line: number; proof: string }>();
  let declarationIndex = 0, prior = -1;
  const offsets = readings === undefined ? [] : pdfSourceLineOffsets(text);
  // validatePdfDeclarations already checked these logical offsets against
  // the native text. A finding preserves the original PDFium character.
  const wrapHyphens = wrapHyphenOffsets && new Set(wrapHyphenOffsets);
  for (const value of readings ?? []) {
    requireProtocol(object(value) && nonnegativeInteger(value.sourceOffsetUtf16) && value.sourceOffsetUtf16 > prior
      && value.sourceOffsetUtf16 < text.length && nonnegativeInteger(value.sourceLine) && value.sourceLine > 0
      && value.sourceLine <= offsets.length && validPdfGlyphSource(value.source) && value.source.codeCount === 1);
    const offset = prior = value.sourceOffsetUtf16;
    requireProtocol(offset >= offsets[value.sourceLine - 1]! && offset < (offsets[value.sourceLine] ?? text.length));
    while (declarationIndex < declarations.length && declarations[declarationIndex]!.logicalRange[1] <= offset) declarationIndex++;
    const declaration = declarations[declarationIndex];
    if (value.reason === 'unresolved-font-code') {
      const point = text.codePointAt(offset)!;
      requireProtocol((!declaration || declaration.logicalRange[0] > offset) && !isPuaCode(point)
        && value.backendText === (wrapHyphens?.has(offset) ? PDFIUM_WRAP_HYPHEN : String.fromCodePoint(point)));
    } else {
      requireProtocol(declaration?.kind === 'ToUnicode' && declaration.logicalRange[0] === offset && declaration.text === value.declaredText);
      const { cmapId, ...operand } = declaration.source;
      requireProtocol(canonicalJson(operand) === canonicalJson(value.source));
      if (value.reason === 'tounicode-encoding-disagreement') {
        requireProtocol(isFontPuaTarget(value.encodingText) && value.encodingText !== value.declaredText && typeof value.glyphName === 'string');
      } else if (value.reason === 'tounicode-unverified-glyph') {
        requireProtocol(typeof value.glyphName === 'string' && glyphNameToUnicode(value.glyphName) === value.declaredText);
      } else requireProtocol(value.reason === 'tounicode-invalid-target' && typeof value.declaredText === 'string'
        && /[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\ufffd\p{Cs}]/u.test(value.declaredText));
    }
    entries.set(offset, { line: value.sourceLine, proof: canonicalJson(value) });
  }
  const alerts = Array.isArray(diagnostics.alerts)
    ? diagnostics.alerts.filter(alert => object(alert) && alert.code === 'PDF_FONT_ENCODING_UNVERIFIED') : [];
  requireProtocol(alerts.length === Number(entries.size > 0) && (!entries.size || alerts[0].count === entries.size));
  for (const line of lines) {
    requireProtocol(object(line));
    if (line.glyphReadings === undefined) continue;
    requireProtocol(line.origin === 'source' && Array.isArray(line.rules) && line.rules.includes('font-glyph-evidence')
      && Array.isArray(line.glyphReadings) && line.glyphReadings.length > 0);
    for (const reading of line.glyphReadings) {
      requireProtocol(object(reading) && nonnegativeInteger(reading.sourceOffsetUtf16));
      const entry = entries.get(reading.sourceOffsetUtf16);
      requireProtocol(entry && entry.line === reading.sourceLine && entry.proof === canonicalJson(reading));
      const value = reading.reason === 'unresolved-font-code' ? reading.backendText : reading.declaredText;
      requireProtocol(typeof value === 'string');
      validatePdfFontEvidencePlacement(line, reading, value.length, offsets);
      entries.delete(reading.sourceOffsetUtf16);
    }
  }
  requireProtocol(!entries.size);
  return (readings ?? []) as PdfGlyphReading[];
}
