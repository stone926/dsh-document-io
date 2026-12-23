import { PuaIssueSamples } from '../font/font-pua-diagnostics.js';
import type { PuaMarker } from './pdf-native-pua.js';
import { buildIssuesLedger } from '../resource-issues.js';
import { resourceReport } from '../resource-report.js';
import type { PdfStructure } from './pdf-structure.js';
import { pdfStructureRoute, structureReading, structureRoutes } from './pdf-structure-reading.js';
import { ensureDocumentAnnotations, publishedPdfPages } from './pdf-annotation-resources.js';
import { pdfJob } from './pdf-job.js';
import { ensurePdfFigure, figureIndex, pdfFigurePage } from './pdf-figure-resources.js';
import { escapeHtml, linesByteLength, safeLines, split } from '../resource-projection-utils.js';
import { ensurePdfAttachments, pdfAttachmentRoute } from './pdf-attachment-resources.js';
import type { DocumentResources } from '../document-resources.js';
import type { BoundResource, ResourceState, TextResource, PdfTextSelection, PdfPageIndexEntry, ResourceAlert, ResourceReference, PreparedExport, ExportFile } from '../resource-types.js';
import type { ExtractExportFormat } from '../export/types.js';
import { ExportAssetCollector, joinAssetLink } from '../export/assets.js';
import { defaultMainFileName, safeExportStem } from '../export/capabilities.js';
import { checkedExportBytes } from '../export-options.js';
import { isOpenPages, parsePageSelection, resolvePages, type PageSelection } from '../view/pages.js';
import type { DerivedArtifact } from '../service-types.js';
import type { WindowCandidate } from '../read-window-types.js';
import type { FrozenReading, ReadingProjection } from '../reading-navigation.js';
import { DocumentError, aborted, isSourceFailure } from '../errors.js';
import { jsonBytes, hash } from '../resource-registry.js';
import { extractionAccounting, withCodeImpact } from '../reading-semantics.js';
import { distinctLeafAlerts, lineRange, numberedLineBytes } from '../reading-facts.js';
import type { LineBlock } from '../grid-types.js';
import { pdfPortableText } from './pdf-portable-text.js';
import { jsonLines } from '../resource-payloads.js';
import { loadPdfReading, pdfReadingChunks, pdfReadingDigest, splitPdfReading } from './pdf-reading-artifact.js';
import type { PdfReadingWindow } from './pdf-reading-artifact.js';
import { IMAGE_RESOURCE_LEAF, resourceUri, splitRouteBases, storedImageRoute, type ContentMode } from '../resource-uri.js';
import { buildPdfContentLines, buildPdfTextView, pdfHiddenLinesInRange, pdfHiddenSummary } from './pdf-content-views.js';
import { buildPdfIndex, compactSourceMapLines, type CompactSourceMapEntry } from '../resource-index.js';
import { blockLineMarkers } from '../line-marker.js';
import { PDF_VECTOR_NOTE_REASON } from './pdf-native-visual-coverage.js';

const representation = 'pdf-document-text';
const PDF_DOCUMENT_SIDECARS: ReadonlyMap<string, string> = new Map([
  ['meta/source-map.json', 'source-map.json'],
  ['meta/ir.json', 'raw.json'],
  ['meta/report.json', 'diagnostics.json'],
]);
const PDF_PAGE_SIDECARS: readonly string[] = ['ir.json', 'source-map.json', 'report.json'];
function pdfPageTextLeaf(route: string): { page: number; name: string } | undefined {
  const match = /^(?:meta\/)?pages\/([1-9]\d*)\/([^/]+)$/.exec(route);
  if (!match || (match[2] !== 'reading.txt' && !PDF_PAGE_SIDECARS.includes(match[2]!))) return undefined;
  return { page: Number(match[1]), name: match[2]! };
}
function isPdfDocumentLeaf(route: string): boolean {
  return route === 'reading.txt'
    || route === 'index.txt'
    || route === 'issues.txt'
    || PDF_DOCUMENT_SIDECARS.has(route);
}
const NO_PAGE_IMAGE_CODES = ['DOCUMENT_PAGE_OUT_OF_RANGE', 'DOCUMENT_INVALID_ARGUMENT', 'DOCUMENT_TYPE_MISMATCH'];
const bytes = (lines: string[]) => Buffer.from(lines.join('\n') + (lines.length ? '\n' : ''));
const fail = (code: string, message: string): never => { throw new DocumentError(`DOCUMENT_${code}`, message, { stage: 'pdf-text' }); };
interface PdfTextAlert { code: string; message: string; severity?: string; count?: number; params?: Record<string, string | number> }
export interface PdfTextDiagnostics { semanticQuality: 'known-loss' | 'not-verified'; alerts: (PdfTextAlert & { page?: number })[]; pages: { page: number; semanticQuality: 'known-loss' | 'not-verified'; alerts: PdfTextAlert[] }[] }
interface Raw { pageCount: number; selection: unknown; pages: { page: number; text: string; diagnostics: unknown }[] }
interface PageIndex { structure?: PdfStructure; pageCount: number; totalLines: number; pages: PdfPageIndexEntry[] }
interface SourceMapLine {
  unmappedPuaMarkers?: PuaMarker[];
  line: number;
  page: number;
  origin?: string;
  reason?: string;
  panel?: number;
  figure?: number;
  rules?: string[];
  softHyphens?: number[];
  [key: string]: unknown;
}
interface SourceMap { lines: SourceMapLine[] }

function compactPdfEntry(entry: SourceMapLine): CompactSourceMapEntry {
  return { ...entry, lines: [entry.line, entry.line], unit: entry.page,
    ...(entry.unit === 'pdf-point' && { bboxUnit: entry.unit }) };
}

function extractPdfLineMetadata(map: SourceMap): { blocks?: LineBlock[]; softHyphens?: Record<number, number[]> } {
  const blocks: LineBlock[] = [];
  const softHyphens: Record<number, number[]> = {};
  let hasHyphens = false;
  let openPanel: { startLine: number; endLine: number; page: number; panel: number } | undefined;
  let openTable: { startLine: number; endLine: number; page: number } | undefined;
  let openFigure: { startLine: number; figure: number; label: string } | undefined;
  const closePanel = () => {
    if (openPanel) {
      blocks.push({ startLine: openPanel.startLine, endLine: openPanel.endLine, mapping: 'pdf-panel', label: `panel ${openPanel.panel}` });
      openPanel = undefined;
    }
  };
  const closeTable = () => {
    if (openTable) {
      blocks.push({ startLine: openTable.startLine, endLine: openTable.endLine, mapping: 'source-table-pipe', label: 'ruled-table' });
      openTable = undefined;
    }
  };
  for (const entry of map.lines) {
    if (entry.origin === 'generated') {
      const marker = entry.reason === 'page-marker' ? 'page' as const
        : entry.reason === 'visual-only-page' ? 'visual-only-page' as const
        : undefined;
      blocks.push({ startLine: entry.line, endLine: entry.line, generated: true, ...(marker && { marker }) });
    }
    if (entry.reason === 'figure-text-start' && entry.figure !== undefined) {
      openFigure = { startLine: entry.line, figure: entry.figure, label: 'figure labels' };
    } else if (entry.reason === 'figure-text-end' && openFigure && entry.figure === openFigure.figure) {
      blocks.push({ startLine: openFigure.startLine, endLine: entry.line - 1, mapping: 'pdf-figure', label: openFigure.label });
      openFigure = undefined;
    }
    if (entry.softHyphens?.length) {
      softHyphens[entry.line] = entry.softHyphens;
      hasHyphens = true;
    }
    if (entry.reason === 'panel-marker' && entry.panel !== undefined) {
      closeTable();
      closePanel();
      openPanel = { startLine: entry.line, endLine: entry.line, page: entry.page, panel: entry.panel };
      continue;
    }
    if (openPanel && entry.page === openPanel.page && entry.panel === openPanel.panel) {
      openPanel.endLine = entry.line;
    } else if (openPanel) {
      closePanel();
    }
    const isTableRow = Boolean(entry.rules?.includes('ruled-table-row'));
    if (isTableRow) {
      if (openTable && openTable.page === entry.page && openTable.endLine === entry.line - 1) {
        openTable.endLine = entry.line;
      } else {
        closeTable();
        openTable = { startLine: entry.line, endLine: entry.line, page: entry.page };
      }
    } else if (openTable) {
      closeTable();
    }
  }
  closePanel();
  closeTable();
  return {
    ...(blocks.length ? { blocks } : {}),
    ...(hasHyphens ? { softHyphens } : {}),
  };
}

function pdfContextNumbers(blocks: readonly LineBlock[] | undefined, offset: number): number[] {
  if (!blocks?.length || offset <= 1) return [];
  for (const block of blocks) {
    if (block.startLine >= offset || block.endLine < offset) continue;
    if (block.mapping === 'pdf-panel') {
      return block.startLine + 1 < offset ? [block.startLine, block.startLine + 1] : [block.startLine];
    }
    if (block.mapping === 'source-table-pipe' || block.mapping === 'pdf-figure') {
      return [block.startLine];
    }
  }
  return [];
}

const pdfExportImageName = (page: number) => `page-${String(page).padStart(4, '0')}.png`;

const PDF_IMAGE_NOTE_REASONS = new Set(['masked-raster-regions', 'sparse-text-over-image', 'visual-graphics-note', 'figure-text-start', PDF_VECTOR_NOTE_REASON]);

export function bindPdfImageNote(line: string, source: SourceMapLine, address: string): string {
  if (source.origin !== 'generated' || !source.reason || !PDF_IMAGE_NOTE_REASONS.has(source.reason)) return line;
  return line.replace(new RegExp(`(?:[Ss]ee )?pages/${source.page}(?=\\])`), () => address);
}

function exportedPdfLine(line: string, source: SourceMapLine, includeAssets: boolean, assetLinkPrefix: string): string {
  const target = includeAssets ? 'See ' + joinAssetLink(assetLinkPrefix, pdfExportImageName(source.page)) : 'page image omitted';
  if (source.origin === 'generated' && [PDF_VECTOR_NOTE_REASON, 'sparse-text-over-image', 'visual-graphics-note'].includes(source.reason ?? '')) {
    return line + ' ' + target;
  }
  return bindPdfImageNote(line, source, target);
}

function sidecarText(resource: TextResource, raw: unknown, window?: PdfReadingWindow): TextResource {
  if (!window) return { ...resource, lines: Array.from(jsonLines(raw)), raw };
  const lines: string[] = [];
  let total = 0, used = 0;
  for (const text of jsonLines(raw)) {
    total++;
    if (total < window.offset || lines.length >= window.limit || used >= window.maxBytes) continue;
    used += numberedLineBytes({ number: total, text });
    if (!lines.length || used <= window.maxBytes) lines.push(text);
  }
  return { ...resource, lines, lineWindow: { start: window.offset, total } };
}

function pageIndexWithLinks(bound: BoundResource, index: PageIndex, version: number | undefined) {
  return { ...index, pages: index.pages.map(item => {
    const imageUri = resourceUri(bound.state.alias ?? bound.state.mount, `pages/${item.page}/${IMAGE_RESOURCE_LEAF}`, version);
    return { ...item, imageUri, imageRead: { file_path: imageUri } };
  }) };
}

function publishedPageIndex(bytes: Buffer) {
  return { path: 'page-index.json', bytes: bytes.length, sha256: hash(bytes) };
}

export const pdfPageAlerts = (values: PdfTextDiagnostics['alerts'], page?: number): ResourceAlert[] => values.map(value => {
  const index = value.page ?? page;
  return withCodeImpact({ code: value.code, message: `${value.page ? `Physical page ${value.page}: ` : ''}${value.message}`, severity: value.severity ?? 'warning',
    ...(index ? { unit: { kind: 'page' as const, index } } : {}),
    ...(Number.isSafeInteger(value.count) && value.count! > 0 ? { count: value.count } : {}),
    ...(value.params ? { params: value.params } : {}) });
});

function parsePdfPages(value: string | PageSelection, maximum: number): PageSelection {
  if (Array.isArray(value)) {
    const unique = [...new Set(value)].sort((a, b) => a - b);
    if (!unique.length || unique.some(page => !Number.isSafeInteger(page) || page < 1)) {
      fail('INVALID_ARGUMENT', 'pages requires positive physical page numbers.');
    }
    if (unique.length > maximum) fail('TOO_LARGE', 'The PDF page selection exceeds its page budget.');
    return unique;
  }
  return typeof value === 'string' ? parsePageSelection(value, maximum) : value;
}

export class PdfResources {
  constructor(readonly owner: DocumentResources) {}
  get registry() { return this.owner.registry; }
  async checkSource(bound: BoundResource) {
    aborted(bound.args.signal);
    const current = await bound.source.stat(bound.args.signal);
    if (!current || current.version !== bound.source.version) fail('SOURCE_CHANGED', 'The PDF source changed during this read; read its native path again.');
  }
  async pageCount(bound: BoundResource) {
    if (bound.state.sourcePageCount) return bound.state.sourcePageCount;
    return pdfJob(this.owner.service, bound, 'inspect', { pageLimit: false }, this.owner.config.totalTimeoutMs,
      async result => result.pageCount!);
  }
  async ensure(bound: BoundResource, page?: number): Promise<ResourceState> {
    const key = page ?? 'all';
    const published = (state: ResourceState) => Boolean(page ? state.resources[`pages/${page}/reading.txt`] : state.journal.sealed);
    if (published(bound.state)) {
      await this.checkSource(bound);
      return bound.state;
    }
    const flight = hash(jsonBytes({ mount: bound.state.mount, selection: key, sourceVersion: bound.source.version }));
    const state = await this.owner.flights.run(`pdf:${flight}`, async signal => {
      let current = await this.registry.load(bound.state.mount);
      if (published(current)) return current;
      const previousFailure = current.failures[key];
      if (bound.args.resourceUri && previousFailure && isSourceFailure(previousFailure.code)) {
        throw new DocumentError(previousFailure.code, previousFailure.message, { ...previousFailure, retryClass: 'changed-request' });
      }
      if (current.recipe.lineWidth !== this.owner.config.readMaxLineLength) fail('RESOURCE_RECIPE_CHANGED', 'The PDF projection policy changed; read its native path again.');
      let parsed: DerivedArtifact;
      try {
        parsed = await this.owner.service.derivePdfDocumentText({ ...bound.args, page, signal, parserFingerprint: current.recipe.backend ?? undefined });
      } catch (caught) {
        const error: Partial<DocumentError> = caught && typeof caught === 'object' ? caught as DocumentError : {};
        const code = typeof error.code === 'string' ? error.code : undefined;
        if (!signal.aborted && !(code && ['FS_ABORTED', 'DOCUMENT_BUSY', 'DOCUMENT_SOURCE_CHANGED'].includes(code))) {
          const failedPage = typeof error.details?.failedPage === 'number' ? error.details.failedPage : page;
          const noPageImage = !!code && NO_PAGE_IMAGE_CODES.includes(code);
          const recovery = noPageImage ? null : failedPage ? { tool: 'read_image', file_path: current.source.sourcePath, pages: String(failedPage) } : { file_path: current.source.sourcePath };
          if (error === caught) error.details = { ...error.details, recovery, committedUnits: 0, retryClass: 'changed-request' };
          if (!code || isSourceFailure(code, error.reason)) await this.registry.locked(current.mount, state => {
            state.failures[key] = { unit: key, code: code ?? 'DOCUMENT_PARSE_FAILED', message: code && typeof error.message === 'string' ? error.message : 'Document parsing failed unexpectedly.', stage: error.stage ?? 'pdf-text', committedUnits: 0, recovery,
              budget: { maxDocumentPages: this.owner.config.maxDocumentPages, maxArtifactBytes: this.owner.config.maxArtifactBytes, totalTimeoutMs: this.owner.config.totalTimeoutMs }, backend: state.recipe.backend ?? undefined };
          });
        }
        throw caught;
      }
      const artifact = (name: string) => {
        const value = parsed.artifacts[name];
        if (!value) fail('WORKER_PROTOCOL', `Missing PDF text artifact ${name}.`);
        return value!;
      };
      const { structure, ...index } = JSON.parse(artifact('page-index.json').toString()) as PageIndex;
      const structureFile = structure && (current.pdf?.structure ?? await this.registry.putBytes(current, Buffer.from(JSON.stringify(structure)), 'json'));

      const diagnostic = JSON.parse(artifact('diagnostics.json').toString()) as PdfTextDiagnostics;
      const byPage = new Map(diagnostic.pages.map(detail => [detail.page, detail]));
      const reading = artifact('reading.txt'), readingChunks = pdfReadingChunks(reading, index.totalLines);
      const stored: Record<string, string> = {};
      for (const name of ['reading.txt', 'raw.json', 'source-map.json', 'diagnostics.json']) {
        stored[name] = await this.registry.putBytes(current, artifact(name), name === 'reading.txt' ? 'txt' : 'json');
      }
      if (page === undefined) {
        const navigationBytes = jsonBytes(pageIndexWithLinks(bound, index, bound.version));
        stored['page-index.json'] = await this.registry.putBytes(current, navigationBytes, 'json');
        const publicManifest = JSON.parse(artifact('manifest.json').toString());
        publicManifest.artifacts.pageIndex = publishedPageIndex(navigationBytes);
        stored['manifest.json'] = await this.registry.putBytes(current, jsonBytes(publicManifest), 'json');
      }
      const parsedMap = JSON.parse(artifact('source-map.json').toString('utf8')) as SourceMap;
      const lineMetadata = extractPdfLineMetadata(parsedMap);
      const hiddenLines = parsedMap.lines.filter(item => item.contentLayer === 'hidden').map(item => item.line);
      const selection: PdfTextSelection = {
        ...index, artifacts: stored, semanticQuality: diagnostic.semanticQuality, readingChunks, ...lineMetadata,
        ...(hiddenLines.length ? { hiddenLines } : {}),
      };
      current = await this.registry.locked(current.mount, state => {
        if (published(state)) return state;
        state.pdf ??= { selections: {} };
        if (structureFile) state.pdf.structure = structureFile;
        state.pdf.selections[key] = selection;
        state.sourcePageCount = index.pageCount;
        const rootUri = this.registry.uri(state.mount, '');
        const uri = (route: string) => route && /^[a-z0-9/_.-]+$/i.test(route) && !route.startsWith('/') && !route.includes('//')
          ? `${rootUri}/${route}`
          : this.registry.uri(state.mount, route);
        const fieldRoutes = structureRoutes(structure);
        const fieldRefs = (page?: number) => fieldRoutes(page).map(({ route, label, itemCount }) => ({
          ...reference(route, label, 'text'), itemCount, role: 'navigation' as const,
        }));
        const landmarks = new Map<number, string[]>();
        for (const { title, page: target, depth } of structure?.bookmarks ?? []) {
          if (!target) continue;
          const labels = landmarks.get(target) ?? [];
          labels.push((depth > 1 ? '› '.repeat(Math.min(depth - 1, 12)) : '') + title);
          landmarks.set(target, labels);
        }
        const reference = (route: string, label: string, kind = 'data'): ResourceReference => ({ label, kind, status: 'available', uri: uri(route), reason: null, inline: false, scope: 'document' });
        const pageImage = (page: number, length: number): ResourceReference => ({ label: `Physical page ${page} image`, kind: 'image', status: 'available', uri: uri(`pages/${page}/${IMAGE_RESOURCE_LEAF}`), reason: null, inline: true, lines: [lineRange(1, Math.max(1, length))] });
        const sidecar = (route: string, filename: string, title: string) => this.registry.publish(state, route, {
          type: 'text', lines: [], artifactText: stored[filename], representation: 'pdf-native-sidecar', selection: title,
          references: [], alerts: [], processedUnits: 1, totalUnits: 1, sealed: true,
        });
        for (const item of index.pages) {
          const prefix = `pages/${item.page}/`;
          if (state.resources[`${prefix}reading.txt`]) continue;
          if (item.images?.length) this.registry.publish(state, prefix + 'figures/index.txt', figureIndex(item, uri));
          const detail = byPage.get(item.page)!;
          const length = item.endLine - item.startLine + 1;
          const references = [
            pageImage(item.page, length), ...fieldRefs(item.page),
            ...(item.images?.length ? [reference(prefix + 'figures/index.txt', 'PDF embedded images', 'text')] : []),
            ...(item.page === 1 && structure?.bookmarks.length ? [reference('bookmarks.txt', 'PDF bookmarks', 'text')] : []),
            reference(`meta/${prefix}ir.json`, 'Original native page text'),
            reference(`meta/${prefix}source-map.json`, 'Page source map'),
            reference(`meta/${prefix}report.json`, 'Page text diagnostics'),
          ];
          const pageHidden = pdfHiddenSummary(pdfHiddenLinesInRange(selection, item.startLine, item.endLine).length, structure, item.page);
          const pageAccounting = extractionAccounting(pdfPageAlerts(detail.alerts, item.page), detail.alerts.some(item => item.code === 'PDF_NO_NATIVE_TEXT') ? 1 : 0,
            `physical PDF page ${item.page}`, uri('issues.txt'), uri(`meta/${prefix}report.json`));
          if (pageHidden.count > 0) {
            pageAccounting.hiddenCount = pageHidden.count;
            pageAccounting.hiddenSummary = pageHidden.summary;
          }
          this.registry.publish(state, `${prefix}reading.txt`, {
            type: 'text', lines: [], pdfSlice: { artifact: stored['reading.txt']!, startLine: item.startLine, endLine: item.endLine },
            ...(landmarks.has(item.page) && { outlineLandmarks: landmarks.get(item.page)!.map(label => ({ line: 1, label })) }),
            pageSpans: [{ page: item.page, startLine: 1, endLine: length }], representation, selection: `physical PDF page ${item.page}`,
            references, alerts: pdfPageAlerts(detail.alerts, item.page), processedUnits: 1, totalUnits: 1, sealed: true, semanticQuality: detail.semanticQuality,
            sourceAccounting: pageAccounting,
          });
          const imageRoute = `${prefix}${IMAGE_RESOURCE_LEAF}`;
          const image = state.resources[storedImageRoute(state.resources, imageRoute)];
          if (!image) this.registry.publish(state, imageRoute, { type: 'image', page: item.page, expectedPageCount: index.pageCount, selection: `physical PDF page ${item.page}`, evidenceKind: 'rendered-page' });
          else if (image.type !== 'image' || (image.expectedPageCount ?? image.metadata?.pageCount) !== index.pageCount || image.page !== item.page) {
            fail('PAGE_MAPPING_UNAVAILABLE', 'PDFium page numbering does not match the frozen native-text page index.');
          }
          for (const route of PDF_PAGE_SIDECARS) this.registry.publish(state, `meta/${prefix}${route}`, {
            type: 'text', lines: [], selection: `physical PDF page ${item.page} ${route}`, representation: 'pdf-native-sidecar', references: [], alerts: [], processedUnits: 1, totalUnits: 1,
          });
          state.pages[item.page] = `${prefix}reading.txt`;
        }
        if (page === undefined) {
          const allReadingLines = splitPdfReading(reading);
          const allAlerts = pdfPageAlerts(diagnostic.alerts);
          const references = [
            { ...reference('index.txt', 'PDF page index', 'text'), role: 'navigation' as const },
            { ...reference('issues.txt', 'PDF issue ledger', 'text'), role: 'navigation' as const },
            ...fieldRefs(),
            ...(index.pageCount === 1 && index.pages[0]?.images?.length
              ? [reference('pages/1/figures/index.txt', 'PDF embedded images', 'text')] : []),
            reference('meta/source-map.json', 'Reading source map'),
            reference('meta/ir.json', 'Original native text'),
            reference('meta/report.json', 'Whole PDF text diagnostics'),
          ];
          state.journal = { lines: [], representation, selection: 'all physical PDF pages', references, alerts: allAlerts,
            digest: pdfReadingDigest(reading, readingChunks), pdfSlice: { artifact: stored['reading.txt']!, startLine: 1, endLine: index.totalLines },
            ...(landmarks.size && { outlineLandmarks: index.pages.flatMap(item =>
              (landmarks.get(item.page) ?? []).map(label => ({ line: item.startLine, label }))) }),
            pageSpans: index.pages.map(({ page, startLine, endLine }) => ({ page, startLine, endLine })),
            processedUnits: index.pageCount, totalUnits: index.pageCount, sealed: true, semanticQuality: diagnostic.semanticQuality };
          const docAccounting = extractionAccounting(allAlerts, diagnostic.pages.filter(item => item.alerts.some(value => value.code === 'PDF_NO_NATIVE_TEXT')).length,
            'all physical PDF pages', uri('issues.txt'), uri('meta/report.json'));
          const docHidden = pdfHiddenSummary(hiddenLines.length, structure);
          if (docHidden.count > 0) {
            docAccounting.hiddenCount = docHidden.count;
            docAccounting.hiddenSummary = docHidden.summary;
          }
          state.journal.sourceAccounting = docAccounting;
          for (const [route, file] of PDF_DOCUMENT_SIDECARS) sidecar(route, file, route);
          this.registry.publish(state, 'index.txt', buildPdfIndex(index, allReadingLines, diagnostic, uri, structure, docHidden, blockLineMarkers(lineMetadata.blocks)));
          const samples = new PuaIssueSamples();
          for (const line of parsedMap.lines) {
            for (const marker of line.unmappedPuaMarkers ?? []) {
              if (marker.candidates) samples.add('page ' + line.page + ', line ' + line.line,
                marker.candidates, marker.omittedCandidates);
            }
          }
          const issues = buildIssuesLedger(allAlerts, '', [], samples.lines());
          this.registry.publish(state, 'issues.txt', {
            type: 'text', lines: issues.lines, selection: 'PDF issue ledger', representation: 'issues',
            references: [], alerts: [], processedUnits: 1, totalUnits: 1, sealed: true,
          });
        }
        delete state.failures[key];
        return state;
      }, signal);
      return current;
    }, bound.args.signal);
    await this.checkSource(bound);
    bound.state = state;
    return state;
  }
  selection(state: ResourceState, page?: number): PdfTextSelection {
    const selected = page === undefined ? state.pdf?.selections.all : state.pdf?.selections[page] ?? state.pdf?.selections.all;
    if (!selected) fail('RESOURCE_NOT_FOUND', 'The requested PDF text selection has not been published.');
    return selected!;
  }
  async json(state: ResourceState, selection: PdfTextSelection, name: string) { return JSON.parse((await this.registry.bytes(state, selection.artifacts[name]!)).toString('utf8')); }
  async resource(bound: BoundResource, route: string, window?: PdfReadingWindow): Promise<TextResource> {
    const { state, args: { signal } } = bound;
    const { contentBasis, rest } = splitRouteBases(route);
    if (contentBasis) {
      const leaf = pdfPageTextLeaf(rest);
      const baseRoute = leaf ? `pages/${leaf.page}/reading.txt` : 'reading.txt';
      const baseResource = baseRoute === 'reading.txt' ? state.journal : state.resources[baseRoute];
      if (!baseResource || baseResource.type === 'image') fail('RESOURCE_NOT_FOUND', 'PDF content view base reading is unavailable.');
      const selected = this.selection(state, leaf?.page);
      const fullLines = splitPdfReading(await this.registry.bytes(state, selected.artifacts['reading.txt']!));
      const structure = state.pdf?.structure
        ? JSON.parse((await this.registry.bytes(state, state.pdf.structure)).toString('utf8')) as PdfStructure
        : undefined;
      const hiddenSet = new Set(selected.hiddenLines ?? []);
      const built = buildPdfContentLines(fullLines, selected.pages, hiddenSet, structure, contentBasis, leaf?.page, selected.blocks);
      const view = buildPdfTextView(baseResource as TextResource, built.lines, built.pageSpans, contentBasis, built.blocks);
      if (window) {
        const sliced = view.lines.slice(window.offset - 1, window.offset - 1 + window.limit);
        return { ...view, lines: sliced, lineWindow: { start: window.offset, total: view.lines.length } };
      }
      return view;
    }
    if (pdfStructureRoute(route) && !state.resources[route]) {
      const structure = state.pdf?.structure
        ? JSON.parse((await this.registry.bytes(state, state.pdf.structure)).toString('utf8')) as PdfStructure : undefined;
      return structureReading(route, structure, this.owner.config, publishedPdfPages(state));
    }
    const resource = route === 'reading.txt' ? state.journal : state.resources[route];
    if (!resource || route !== 'reading.txt' && resource.type !== 'text') fail('RESOURCE_TYPE_MISMATCH', 'This PDF resource is not text.');
    const value = resource as TextResource;
    if (route !== 'reading.txt') this.registry.verify(value);
    const leaf = pdfPageTextLeaf(route);
    if (value.pdfSlice) {
      const { artifact, startLine, endLine } = value.pdfSlice;
      const selected = this.selection(state, leaf?.page);
      const sliceHidden = pdfHiddenLinesInRange(selected, startLine, endLine);
      if (sliceHidden.length > 0) {
        const fullLines = splitPdfReading(await this.registry.bytes(state, artifact));
        const hiddenSet = new Set(sliceHidden);
        const built = buildPdfContentLines(fullLines, selected.pages, hiddenSet, undefined, 'visible', leaf?.page, selected.blocks);
        const visibleView = {
          ...value,
          lines: built.lines,
          pdfSlice: undefined,
          ...(built.blocks.length ? { blocks: built.blocks } : {}),
          ...(built.pageSpans.length ? { pageSpans: built.pageSpans } : {}),
        };
        if (window) {
          const sliced = visibleView.lines.slice(window.offset - 1, window.offset - 1 + window.limit);
          return { ...visibleView, lines: sliced, lineWindow: { start: window.offset, total: visibleView.lines.length } };
        }
        return visibleView;
      }
      const lines = await loadPdfReading(this.registry, state, artifact, startLine, endLine, selected.readingChunks, window, signal);
      const shift = 1 - startLine;
      const blocks = selected.blocks?.filter(block => block.startLine >= startLine && block.endLine <= endLine)
        .map(block => shift ? { ...block, startLine: block.startLine + shift, endLine: block.endLine + shift } : block);
      let softHyphens: Record<number, number[]> | undefined;
      if (selected.softHyphens) {
        for (const [key, offsets] of Object.entries(selected.softHyphens)) {
          const lineNo = Number(key);
          if (lineNo >= startLine && lineNo <= endLine) {
            softHyphens ??= {};
            softHyphens[lineNo + shift] = offsets;
          }
        }
      }
      let context: { number: number; text: string }[] | undefined;
      if (window) {
        const numbers = pdfContextNumbers(blocks, window.offset);
        if (numbers.length) {
          const first = numbers[0]!;
          const count = numbers.at(-1)! - first + 1;
          const loaded = await loadPdfReading(this.registry, state, artifact, startLine, endLine, selected.readingChunks,
            { offset: first, limit: count, maxBytes: 4096 }, signal);
          context = numbers.flatMap(number => {
            const text = loaded[number - first];
            return text === undefined ? [] : [{ number, text }];
          });
          if (context.length === 2 && blocks?.some(block => block.mapping === 'pdf-panel' && block.startLine === first)) {
            const second = context[1]!.text.trim();
            if (!second || second.length > 100 || second.startsWith('[')) {
              context = [context[0]!];
            }
          }
        }
      }
      return {
        ...value,
        lines,
        ...(blocks?.length ? { blocks } : {}),
        ...(softHyphens ? { softHyphens } : {}),
        ...(window && { lineWindow: { start: window.offset, total: endLine - startLine + 1, ...(context?.length ? { context } : {}) } }),
      };
    }
    if (value.artifactText && value.representation === 'pdf-attachment-text') {
      const text = (await this.registry.bytes(state, value.artifactText)).toString('utf8');
      const { lines } = safeLines(split(text), state.recipe.lineWidth);
      if (linesByteLength(lines) > this.owner.config.maxArtifactBytes) fail('TOO_LARGE', 'PDF attachment exceeds the reading budget.');
      return { ...value, lines };
    }
    if (value.artifactText) {
      const data = JSON.parse((await this.registry.bytes(state, value.artifactText)).toString('utf8'));
      if (route === 'meta/report.json') {
        const inventory = state.resources['embedded/index.txt'];
        return sidecarText(value, resourceReport(state, state.journal, {
          diagnostics: data, embedded: inventory?.type === 'text' ? inventory.raw : undefined,
          coverage: { pages: data.pages.length, semanticQuality: data.semanticQuality },
        }), window);
      }
      if (route === 'meta/ir.json' && state.pdf?.structure) {
        data.structure = JSON.parse((await this.registry.bytes(state, state.pdf.structure)).toString('utf8'));
      }
      if (route === 'meta/source-map.json') {
        const map = data as SourceMap & { totalLines?: number };
        const entries = map.lines.map(compactPdfEntry);
        const allLines = compactSourceMapLines(
          { totalLines: map.totalLines ?? map.lines.length },
          entries,
        );
        if (!window) return { ...value, lines: allLines, raw: { ...map, entries } };
        const slice: string[] = [];
        let used = 0;
        for (let i = window.offset; i <= allLines.length && slice.length < window.limit; i++) {
          const text = allLines[i - 1]!;
          used += numberedLineBytes({ number: i, text });
          if (slice.length && used > window.maxBytes) break;
          slice.push(text);
        }
        return { ...value, lines: slice, lineWindow: { start: window.offset, total: allLines.length } };
      }
      return sidecarText(value, data, window);
    }
    if (leaf && leaf.name !== 'reading.txt') {
      const page = leaf.page, selection = this.selection(state, page);
      let data;
      if (leaf.name === 'ir.json') {
        const raw = await this.json(state, selection, 'raw.json') as Raw;
        data = { ...raw, selection: { kind: 'pages', pages: [page] }, pages: raw.pages.filter(item => item.page === page) };
      } else if (leaf.name === 'report.json') {
        const diagnostics = await this.json(state, selection, 'diagnostics.json') as PdfTextDiagnostics;
        const detail = diagnostics.pages.find(item => item.page === page)!;
        data = resourceReport(state, { alerts: pdfPageAlerts(detail.alerts, page) },
          { diagnostics: detail, coverage: { page, semanticQuality: detail.semanticQuality } });
      } else {
        const map = await this.json(state, selection, 'source-map.json') as SourceMap;
        const entry = selection.pages.find(item => item.page === page)!;
        const pageLines = map.lines.slice(entry.startLine - 1, entry.endLine).map(line => ({ ...line, line: line.line - entry.startLine + 1 }));
        const entries = pageLines.map(compactPdfEntry);
        const allLines = compactSourceMapLines(
          { page, totalLines: entry.endLine - entry.startLine + 1 },
          entries,
        );
        if (!window) return { ...value, lines: allLines, raw: { ...map, totalLines: entry.endLine - entry.startLine + 1, lines: pageLines, entries } };
        const slice: string[] = [];
        let used = 0;
        for (let i = window.offset; i <= allLines.length && slice.length < window.limit; i++) {
          const text = allLines[i - 1]!;
          used += numberedLineBytes({ number: i, text });
          if (slice.length && used > window.maxBytes) break;
          slice.push(text);
        }
        return { ...value, lines: slice, lineWindow: { start: window.offset, total: allLines.length } };
      }
      return sidecarText(value, data, window);
    }
    return value;
  }
  private async ensureLeaf(bound: BoundResource, route: string) {
    const { contentBasis, rest } = splitRouteBases(route);
    const targetRoute = contentBasis ? rest : route;
    const leaf = pdfPageTextLeaf(targetRoute);
    const fields = pdfStructureRoute(targetRoute);
    if (pdfFigurePage(targetRoute)) {
      bound.state = await ensurePdfFigure(this, bound, targetRoute);
    } else if (pdfAttachmentRoute(targetRoute)) {
      if (!bound.state.pdf || !Object.keys(bound.state.pdf.selections).length) await this.ensure(bound, 1);
      bound.state = await ensurePdfAttachments(this.owner, bound);
      if (!bound.state.resources[targetRoute]) fail('RESOURCE_NOT_FOUND', 'This attachment has no text view. Read embedded/index.txt.');
    } else if (fields) {
      if (!bound.state.pdf || !Object.keys(bound.state.pdf.selections).length) await this.ensure(bound, Number(fields[1] ?? 1));
      if (fields[1] && Number(fields[1]) > (bound.state.sourcePageCount ?? 0)) fail('PAGE_OUT_OF_RANGE', 'Page exceeds the PDF page count.');
      if (fields[1] && fields[2] !== 'forms' && !bound.state.resources['pages/' + fields[1] + '/reading.txt']) {
        await this.ensure(bound, Number(fields[1]));
      } else if (!fields[1] && (fields[2] === 'comments' || fields[2] === 'links') && !bound.state.resources[targetRoute]) {
        bound.state = await ensureDocumentAnnotations(this.owner, bound, fields[2]);
      }
    } else if (isPdfDocumentLeaf(targetRoute)) {
      await this.ensure(bound);
      if (targetRoute === 'meta/report.json' && bound.state.pdf?.structure) {
        const structure = JSON.parse((await this.registry.bytes(bound.state, bound.state.pdf.structure)).toString('utf8')) as PdfStructure;
        if (structure.attachments?.length) bound.state = await ensurePdfAttachments(this.owner, bound);
      }
    }
    else if (leaf && !bound.state.resources[targetRoute]) await this.ensure(bound, leaf.page);
    else if (!bound.state.resources[targetRoute]) fail('RESOURCE_NOT_FOUND', 'The resource has not been registered.');
  }
  async read<Value extends FrozenReading | WindowCandidate>(
    bound: BoundResource, route: string, project: ReadingProjection<Value>, window?: PdfReadingWindow,
  ): Promise<Value> {
    await this.ensureLeaf(bound, route);
    const resource = await this.resource(bound, route, window);
    await this.checkSource(bound);
    return project(bound.state, route, resource);
  }
  async exportContent(
    bound: BoundResource,
    route: string,
    options: { format: ExtractExportFormat; includeAssets: boolean; includeEvidence: boolean; assetLinkPrefix: string },
  ): Promise<PreparedExport> {
    const { format, includeAssets, includeEvidence, assetLinkPrefix } = options;
    const args = bound.args;
    if (!['text', 'markdown', 'html', 'json'].includes(format)) {
      fail('INVALID_ARGUMENT', 'PDF native text exports support text, markdown, html, and json.');
    }
    const main = defaultMainFileName(format, bound.source.path, bound.state.format);
    const { contentBasis, rest: cleanRoute } = splitRouteBases(route);
    const contentMode: ContentMode = args.content ?? contentBasis ?? 'visible';
    if (contentMode !== 'visible' && (cleanRoute === 'reading.txt' || /^pages\/\d+\/reading\.txt$/.test(cleanRoute))) {
      await this.ensureLeaf(bound, route);
      const resource = await this.resource(bound, route);
      const plain = resource.lines.join('\n');
      const data = format === 'json'
        ? jsonBytes({ format: 'pdf', content: contentMode, lines: resource.lines })
        : format === 'html'
          ? Buffer.from(`<!doctype html><html><head><meta charset="utf-8"><title>${escapeHtml(bound.source.path)}</title></head><body><pre>${escapeHtml(plain)}</pre></body></html>\n`)
          : Buffer.from(`${plain}\n`);
      checkedExportBytes(data.length, this.owner.config.maxArtifactBytes);
      return {
        format,
        category: 'extract',
        source: this.owner.sourceDto(bound.state, bound.version),
        representation: resource.representation ?? representation,
        selection: resource.selection ?? `PDF (${contentMode})`,
        defaultFileName: main,
        main,
        mainFiles: [{ name: main, data, encoding: 'utf8' }],
        assetFiles: [],
        assetRecords: [],
        evidenceFiles: [],
        alerts: resource.alerts,
        coverage: { selectedProcessingComplete: true, projectionComplete: true, assets: 'not-applicable', semanticQuality: resource.semanticQuality ?? 'not-verified' },
      };
    }
    const pageRoute = /^pages\/(\d+)\/reading\.txt$/.exec(cleanRoute);
    let selected: number[] | undefined;
    if (pageRoute) selected = [Number(pageRoute[1])];
    else if (route !== 'reading.txt') {
      await this.ensureLeaf(bound, route);
      const resource = await this.resource(bound, route);
      if (!['text', 'json'].includes(format)) fail('RESOURCE_TYPE_MISMATCH', 'PDF sidecars export as text or JSON.');
      if (format === 'json' && !route.endsWith('.json')) {
        fail('RESOURCE_TYPE_MISMATCH', 'Export PDF text indexes as text or use meta/ir.json for structured records.');
      }
      const data = bytes(resource.lines);
      if (format === 'json') JSON.parse(data.toString());
      checkedExportBytes(data.length, this.owner.config.maxArtifactBytes);
      return {
        format,
        category: 'extract',
        source: this.owner.sourceDto(bound.state, bound.version),
        representation: resource.representation!,
        selection: resource.selection!,
        defaultFileName: main,
        main,
        mainFiles: [{ name: main, data, encoding: 'utf8' }],
        assetFiles: [],
        assetRecords: [],
        evidenceFiles: [],
        alerts: [],
        coverage: { selectedProcessingComplete: true, projectionComplete: true, assets: 'not-applicable', semanticQuality: 'not-verified' },
      };
    } else if (args.pages !== undefined) {
      const maximum = this.owner.config.maxDocumentPages;
      const request = parsePdfPages(args.pages, maximum);
      if (!isOpenPages(request)) selected = [...request];
      else if (request.from !== 1) {
        const state = bound.state.sourcePageCount ? bound.state : await this.ensure(bound, request.from);
        selected = resolvePages(request, state.sourcePageCount ?? undefined, maximum);
      }
    }
    if (!selected) {
      await this.ensure(bound);
      selected = this.selection(bound.state).pages.map(page => page.page);
    } else {
      for (const page of selected) await this.ensure(bound, page);
    }
    const state = bound.state;
    const rawPages: Raw['pages'] = [];
    const lines: string[] = [];
    const mapLines: SourceMapLine[] = [];
    const indexPages: PdfPageIndexEntry[] = [];
    const allAlerts: ResourceAlert[] = [];
    const loaded = new Map<PdfTextSelection, { raw: Raw; map: SourceMap; view: string[] }>();
    let quality: 'known-loss' | 'not-verified' = 'not-verified';
    for (const page of selected) {
      const selection = this.selection(state, page);
      const entry = selection.pages.find(item => item.page === page)!;
      const resource = state.resources[`pages/${page}/reading.txt`] as TextResource;
      this.registry.verify(resource);
      let content = loaded.get(selection);
      if (!content) {
        content = {
          raw: await this.json(state, selection, 'raw.json') as Raw,
          map: await this.json(state, selection, 'source-map.json'),
          view: splitPdfReading(await this.registry.bytes(state, selection.artifacts['reading.txt']!)),
        };
        loaded.set(selection, content);
      }
      rawPages.push(content.raw.pages.find(item => item.page === page)!);
      const base = lines.length;
      for (let index = entry.startLine - 1; index < entry.endLine; index++) {
        const line = content.map.lines[index]!;
        if (line.contentLayer === 'hidden' && format !== 'json') continue;
        const target = lines.length + 1;
        mapLines.push(line.line === target ? line : { ...line, line: target });
        lines.push(exportedPdfLine(content.view[index]!, line, includeAssets, assetLinkPrefix));
      }
      indexPages.push({
        ...entry,
        startLine: base + 1,
        markerLine: base + 1,
        endLine: lines.length,
        readingRange: { startLine: base + 1, endLine: lines.length },
        sourceTextArtifact: format === 'json' ? main : 'raw.json',
        sourceTextPointer: `/pages/${rawPages.length - 1}/text`,
      });
      allAlerts.push(...resource.alerts);
      if (resource.semanticQuality === 'known-loss') quality = 'known-loss';
    }
    const selection = { kind: args.pages === undefined && !pageRoute ? 'all' : 'pages', pages: selected };
    const raw = { pageCount: state.sourcePageCount, selection, pages: rawPages };
    const reading = bytes(lines);
    let mainData: Buffer;
    if (format === 'text') {
      mainData = reading;
    } else if (format === 'json') {
      mainData = jsonBytes(raw);
    } else if (format === 'html') {
      const html = pdfPortableText('html', safeExportStem(bound.source.path), lines, mapLines, rawPages);
      const links = includeAssets
        ? selected.map(page => `<li><a href="${joinAssetLink(assetLinkPrefix, pdfExportImageName(page))}">Page ${page}</a></li>`).join('\n')
        : '';
      mainData = Buffer.from(links ? html.replace('\n</body>', `\n<section><h2>Page images</h2><ul>\n${links}\n</ul></section>\n</body>`) : html, 'utf8');
    } else {
      const escapedBody = pdfPortableText('markdown', '', lines, mapLines, rawPages);
      const links = includeAssets
        ? selected.map(page => `- [Page ${page}](${joinAssetLink(assetLinkPrefix, pdfExportImageName(page))})`).join('\n')
        : '';
      mainData = Buffer.from(escapedBody + (escapedBody.endsWith('\n') ? '' : '\n') + (links ? `\n## Page images\n\n${links}\n` : ''), 'utf8');
    }

    const collector = new ExportAssetCollector(this.owner.config.maxArtifactBytes, assetLinkPrefix);
    if (includeAssets) {
      const batch = await this.owner.renderBatch({
        ...args,
        resourceUri: undefined,
        expectedResourceMount: state.mount,
        page: undefined,
        pages: selected,
        selection: undefined,
        include_assets: undefined,
        imageLimits: undefined,
        imageOutput: 'png',
        maxImages: this.owner.config.maxDocumentPages,
        maxTotalImageBytes: this.owner.config.maxArtifactBytes,
      });
      for (const item of batch.items) {
        const page = item.page ?? item.label.index ?? 1;
        collector.addBinary(item.image, 'image/png', {
          preferredName: pdfExportImageName(page),
          sourceUri: item.resourceUri,
          sourceRoute: `pages/${page}/${IMAGE_RESOURCE_LEAF}`,
          label: `Page ${page}`,
          evidenceKind: 'page-image',
        });
      }
    }

    const evidenceFiles: ExportFile[] = [];
    if (includeEvidence) {
      evidenceFiles.push(
        { name: 'source-map.json', data: jsonBytes({ totalLines: lines.length, lines: mapLines }), encoding: 'utf8' },
        { name: 'page-index.json', data: jsonBytes({ pageCount: state.sourcePageCount, totalLines: lines.length, pages: indexPages }), encoding: 'utf8' },
        { name: 'diagnostics.json', data: jsonBytes({ semanticQuality: quality, pages: rawPages.map(item => ({ page: item.page, diagnostics: item.diagnostics })) }), encoding: 'utf8' },
      );
      if (format !== 'json') evidenceFiles.push({ name: 'raw.json', data: jsonBytes(raw), encoding: 'utf8' });
      if (format !== 'text') evidenceFiles.push({ name: 'reading.txt', data: reading, encoding: 'utf8' });
    }

    const assetFiles = collector.getFiles();
    const assetRecords = collector.getRecords();
    const totalBytes = mainData.length
      + assetFiles.reduce((sum, file) => sum + file.data.length, 0)
      + evidenceFiles.reduce((sum, file) => sum + file.data.length, 0);
    checkedExportBytes(totalBytes, this.owner.config.maxArtifactBytes);
    await this.checkSource(bound);
    return {
      format,
      category: 'extract',
      source: this.owner.sourceDto(state, bound.version),
      representation,
      selection: selection.kind === 'all' ? 'all physical PDF pages' : `physical PDF pages ${selected.join(',')}`,
      defaultFileName: main,
      main,
      pageCount: selected.length,
      mainFiles: [{ name: main, data: mainData, encoding: 'utf8' }],
      assetFiles,
      assetRecords,
      evidenceFiles,
      alerts: distinctLeafAlerts(allAlerts),
      coverage: {
        selectedProcessingComplete: true,
        projectionComplete: true,
        assets: includeAssets ? 'complete' : 'not-requested',
        semanticQuality: quality,
      },
    };
  }
}
