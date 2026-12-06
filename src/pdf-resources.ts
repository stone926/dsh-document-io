import type { DocumentResources } from './document-resources.js';
import type { BoundResource, ResourceState, TextResource, PdfTextSelection, PdfPageIndexEntry, ResourceAlert, ResourceReference, PreparedBundleExport, ExportFile } from './resource-types.js';
import type { DerivedArtifact } from './service-types.js';
import type { WindowCandidate } from './read-window-types.js';
import type { FrozenReading, ReadingProjection } from './reading-navigation.js';
import { DocumentError, aborted, isSourceFailure } from './errors.js';
import { jsonBytes, hash } from './resource-registry.js';
import { extractionAccounting, withCodeImpact } from './reading-semantics.js';
import { distinctLeafAlerts, lineRange, numberedLineBytes } from './reading-facts.js';
import type { LineBlock } from './grid-types.js';
import { isPdfDocumentLeaf, PDF_DOCUMENT_SIDECARS, PDF_PAGE_SIDECARS, pdfPageTextLeaf } from './pdf-routes.js';
import { renderFencedTextMarkdown, renderPlainHtmlDocument } from './portable-text.js';
import { jsonLines } from './resource-payloads.js';
import { loadPdfReading, pdfReadingChunks, pdfReadingDigest, splitPdfReading } from './pdf-reading-artifact.js';
import type { PdfReadingWindow } from './pdf-reading-artifact.js';
import { IMAGE_RESOURCE_LEAF, IMAGE_RESOURCE_LEAF_PATTERN, resourceUri, storedImageRoute } from './resource-uri.js';

const representation = 'pdf-document-text-v1';
const NO_PAGE_IMAGE_CODES = ['DOCUMENT_PAGE_OUT_OF_RANGE', 'DOCUMENT_INVALID_ARGUMENT', 'DOCUMENT_TYPE_MISMATCH'];
const bytes = (lines: string[]) => Buffer.from(lines.join('\n') + (lines.length ? '\n' : ''));
const fail = (code: string, message: string): never => { throw new DocumentError(`DOCUMENT_${code}`, message, { stage: 'pdf-text' }); };
interface PdfTextAlert { code: string; message: string; severity?: string; count?: number; params?: Record<string, string | number> }
export interface PdfTextDiagnostics { semanticQuality: 'known-loss' | 'not-verified'; alerts: (PdfTextAlert & { page?: number })[]; pages: { page: number; semanticQuality: 'known-loss' | 'not-verified'; alerts: PdfTextAlert[] }[] }
interface Raw { schema: string; pageCount: number; selection: unknown; pages: { page: number; text: string; diagnostics: unknown }[] }
interface PageIndex { pageCount: number; totalLines: number; pages: PdfPageIndexEntry[] }
interface SourceMapLine {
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

function extractPdfLineMetadata(map: SourceMap): { blocks?: LineBlock[]; softHyphens?: Record<number, number[]> } {
  const blocks: LineBlock[] = [];
  const softHyphens: Record<number, number[]> = {};
  let hasHyphens = false;
  let openPanel: { startLine: number; endLine: number; page: number; panel: number } | undefined;
  let openTable: { startLine: number; endLine: number; page: number } | undefined;
  let openFigure: { startLine: number; figure: number } | undefined;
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
      blocks.push({ startLine: entry.line, endLine: entry.line, generated: true });
    }
    if (entry.reason === 'figure-text-start' && entry.figure !== undefined) {
      openFigure = { startLine: entry.line, figure: entry.figure };
    } else if (entry.reason === 'figure-text-end' && openFigure && entry.figure === openFigure.figure) {
      blocks.push({ startLine: openFigure.startLine, endLine: entry.line - 1, mapping: 'pdf-figure', label: `figure ${openFigure.figure}` });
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

const pdfExportImagePath = (page: number) => `assets/page-${String(page).padStart(4, '0')}.png`;

const PDF_IMAGE_NOTE_REASONS = new Set(['masked-raster-regions', 'sparse-text-over-image', 'visual-graphics-note']);

function exportedPdfLine(line: string, source: SourceMapLine, includeAssets: boolean): string {
  if (source.origin !== 'generated' || !source.reason || !PDF_IMAGE_NOTE_REASONS.has(source.reason)) return line;
  return line.replace(new RegExp(`See pages/${source.page}/${IMAGE_RESOURCE_LEAF_PATTERN}`), includeAssets
    ? `See ${pdfExportImagePath(source.page)}` : `Source page ${source.page} image omitted from this bundle`);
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
    return { ...item, imageUri, imageRead: { file_path: imageUri, view: 'image' } };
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
function selectedPages(value: string | number[], maximum: number) {
  const ranges = Array.isArray(value) ? value.map(page => [page, page]) : value.length <= 4096 ? value.split(',').map(part => {
    const match = /^\s*([1-9]\d*)(?:\s*-\s*([1-9]\d*))?\s*$/.exec(part);
    if (!match) fail('INVALID_ARGUMENT', 'pages requires physical page numbers or closed ranges.');
    return [Number(match![1]), Number(match![2] ?? match![1])];
  }) : [];
  const result = new Set<number>();
  for (const [start, end] of ranges) {
    if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start! < 1 || end! < start! || end! - start! + 1 > maximum) fail('INVALID_ARGUMENT', 'The PDF page selection exceeds its page budget.');
    for (let page = start!; page <= end!; page++) result.add(page);
    if (result.size > maximum) fail('TOO_LARGE', 'The PDF page selection exceeds its page budget.');
  }
  if (!result.size) fail('INVALID_ARGUMENT', 'pages requires at least one physical page.');
  return [...result].sort((a, b) => a - b);
}

export class PdfResources {
  constructor(readonly owner: DocumentResources) {}
  get registry() { return this.owner.registry; }
  async checkSource(bound: BoundResource) {
    aborted(bound.args.signal);
    const current = await bound.source.stat(bound.args.signal);
    if (!current || current.version !== bound.source.version) fail('SOURCE_CHANGED', 'The PDF source changed during this read; read its native path again.');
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
      if (current.recipe.lineWidth !== (this.owner.config.lineWidth ?? this.owner.config.maxLineChars)) fail('RESOURCE_RECIPE_CHANGED', 'The PDF projection policy changed; read its native path again.');
      let parsed: DerivedArtifact;
      try {
        parsed = await this.owner.service.derivePdfDocumentText({ ...bound.args, page, signal, parserFingerprint: current.recipe.backend ?? undefined });
      } catch (caught) {
        const error: Partial<DocumentError> = caught && typeof caught === 'object' ? caught as DocumentError : {};
        const code = typeof error.code === 'string' ? error.code : undefined;
        if (!signal.aborted && !(code && ['FS_ABORTED', 'DOCUMENT_BUSY', 'DOCUMENT_SOURCE_CHANGED'].includes(code))) {
          const failedPage = typeof error.details?.failedPage === 'number' ? error.details.failedPage : page;
          const noPageImage = !!code && NO_PAGE_IMAGE_CODES.includes(code);
          const recovery = noPageImage ? null : failedPage ? { file_path: current.source.sourcePath, view: 'image', page: failedPage } : { file_path: current.source.sourcePath };
          if (error === caught) error.details = { ...error.details, recovery, committedUnits: 0, retryClass: 'changed-request' };
          if (!code || isSourceFailure(code, error.reason)) await this.registry.locked(current.mount, state => {
            state.failures[key] = { unit: key, code: code ?? 'DOCUMENT_PARSE_FAILED', message: code && typeof error.message === 'string' ? error.message : 'Document parsing failed unexpectedly.', stage: error.stage ?? 'pdf-text', committedUnits: 0, recovery,
              budget: { maxDocumentPages: this.owner.config.maxDocumentPages, maxViewBytes: this.owner.config.maxViewBytes, maxArtifactBytes: this.owner.config.maxArtifactBytes, pdfTextTimeoutMs: this.owner.config.pdfTextTimeoutMs }, backend: state.recipe.backend ?? undefined };
          });
        }
        throw caught;
      }
      const artifact = (name: string) => {
        const value = parsed.artifacts[name];
        if (!value) fail('WORKER_PROTOCOL', `Missing PDF text artifact ${name}.`);
        return value!;
      };
      const index = JSON.parse(artifact('page-index.json').toString()) as PageIndex;
      const diagnostic = JSON.parse(artifact('diagnostics.json').toString()) as PdfTextDiagnostics;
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
        publicManifest.navigationPolicy = 'versioned-page-image-read-v1';
        stored['manifest.json'] = await this.registry.putBytes(current, jsonBytes(publicManifest), 'json');
      }
      const parsedMap = JSON.parse(artifact('source-map.json').toString('utf8')) as SourceMap;
      const lineMetadata = extractPdfLineMetadata(parsedMap);
      const selection: PdfTextSelection = { ...index, artifacts: stored, semanticQuality: diagnostic.semanticQuality, readingChunks, ...lineMetadata };
      current = await this.registry.locked(current.mount, state => {
        if (published(state)) return state;
        state.pdf ??= { selections: {} };
        state.pdf.selections[key] = selection;
        state.sourcePageCount = index.pageCount;
        const uri = (route: string) => this.registry.uri(state.mount, route);
        const reference = (route: string, label: string, kind = 'data'): ResourceReference => ({ label, kind, status: 'available', uri: uri(route), reason: null, inline: false, scope: 'document' });
        const pageImage = (page: number, length: number): ResourceReference => ({ label: `Physical page ${page} image`, kind: 'image', status: 'available', uri: uri(`pages/${page}/${IMAGE_RESOURCE_LEAF}`), reason: null, inline: true, lines: [lineRange(1, Math.max(1, length))] });
        const sidecar = (route: string, filename: string, title: string) => this.registry.publish(state, route, {
          type: 'text', lines: [], artifactText: stored[filename], representation: 'pdf-native-sidecar-v1', selection: title,
          references: [], alerts: [], processedUnits: 1, totalUnits: 1, sealed: true,
        });
        for (const item of index.pages) {
          const prefix = `pages/${item.page}/`;
          if (state.resources[`${prefix}reading.txt`]) continue;
          const detail = diagnostic.pages.find(value => value.page === item.page)!;
          const length = item.endLine - item.startLine + 1;
          const references = [pageImage(item.page, length), reference(`${prefix}data.json`, 'Original native page text'), reference(`${prefix}source-map.json`, 'Page source map'), reference(`${prefix}diagnostics.txt`, 'Page text diagnostics', 'text')];
          this.registry.publish(state, `${prefix}reading.txt`, {
            type: 'text', lines: [], pdfSlice: { artifact: stored['reading.txt']!, startLine: item.startLine, endLine: item.endLine },
            pageSpans: [{ page: item.page, startLine: 1, endLine: length }], representation, selection: `physical PDF page ${item.page}`,
            references, alerts: pdfPageAlerts(detail.alerts, item.page), processedUnits: 1, totalUnits: 1, sealed: true, semanticQuality: detail.semanticQuality,
            sourceAccounting: extractionAccounting(pdfPageAlerts(detail.alerts, item.page), detail.alerts.some(item => item.code === 'PDF_NO_NATIVE_TEXT') ? 1 : 0,
              `physical PDF page ${item.page}`, uri(`${prefix}diagnostics.txt`), uri(`${prefix}data.json`)),
          });
          const imageRoute = `${prefix}${IMAGE_RESOURCE_LEAF}`;
          const image = state.resources[storedImageRoute(state.resources, imageRoute)];
          if (!image) this.registry.publish(state, imageRoute, { type: 'image', page: item.page, expectedPageCount: index.pageCount, selection: `physical PDF page ${item.page}`, evidenceKind: 'rendered-page' });
          else if (image.type !== 'image' || (image.expectedPageCount ?? image.metadata?.pageCount) !== index.pageCount || image.page !== item.page) {
            fail('PAGE_MAPPING_UNAVAILABLE', 'PDFium page numbering does not match the frozen native-text page index.');
          }
          for (const route of PDF_PAGE_SIDECARS) this.registry.publish(state, `${prefix}${route}`, {
            type: 'text', lines: [], selection: `physical PDF page ${item.page} ${route}`, representation: 'pdf-native-sidecar-v1', references: [], alerts: [], processedUnits: 1, totalUnits: 1,
          });
          state.pages[item.page] = `${prefix}reading.txt`;
        }
        if (page === undefined) {
          const references = [reference('page-index.json', 'Physical page index'), reference('source-map.json', 'Reading source map'), reference('data.json', 'Original native text'), reference('diagnostics.txt', 'Whole PDF text diagnostics', 'text')];
          state.journal = { lines: [], representation, selection: 'all physical PDF pages', references, alerts: pdfPageAlerts(diagnostic.alerts),
            digest: pdfReadingDigest(reading, readingChunks), pdfSlice: { artifact: stored['reading.txt']!, startLine: 1, endLine: index.totalLines },
            pageSpans: index.pages.map(({ page, startLine, endLine }) => ({ page, startLine, endLine })),
            processedUnits: index.pageCount, totalUnits: index.pageCount, sealed: true, semanticQuality: diagnostic.semanticQuality };
          state.journal.sourceAccounting = extractionAccounting(pdfPageAlerts(diagnostic.alerts), diagnostic.pages.filter(item => item.alerts.some(value => value.code === 'PDF_NO_NATIVE_TEXT')).length,
            'all physical PDF pages', uri('diagnostics.txt'), uri('data.json'));
          for (const [route, file] of PDF_DOCUMENT_SIDECARS) sidecar(route, file, route);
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
    const resource = route === 'reading.txt' ? state.journal : state.resources[route];
    if (!resource || route !== 'reading.txt' && resource.type !== 'text') fail('RESOURCE_TYPE_MISMATCH', 'This PDF resource is not text.');
    const value = resource as TextResource;
    if (route !== 'reading.txt') this.registry.verify(value);
    const leaf = pdfPageTextLeaf(route);
    if (value.pdfSlice) {
      const { artifact, startLine, endLine } = value.pdfSlice;
      const selected = this.selection(state, leaf?.page);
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
    if (value.artifactText) {
      const data = JSON.parse((await this.registry.bytes(state, value.artifactText)).toString('utf8'));
      const version = bound.useStableAlias ? undefined : bound.version;
      if (route === 'page-index.json') return sidecarText(value, pageIndexWithLinks(bound, data, version), window);
      if (route === 'manifest.json') {
        const index = await this.json(state, this.selection(state), 'page-index.json') as PageIndex;
        data.artifacts.pageIndex = publishedPageIndex(jsonBytes(pageIndexWithLinks(bound, index, version)));
        data.navigationPolicy = bound.useStableAlias ? 'document-alias-page-image-read-v1' : 'versioned-page-image-read-v1';
      }
      return sidecarText(value, data, window);
    }
    if (leaf && leaf.name !== 'reading.txt') {
      const page = leaf.page, selection = this.selection(state, page);
      let data;
      if (leaf.name === 'data.json') {
        const raw = await this.json(state, selection, 'raw.json') as Raw;
        data = { ...raw, selection: { kind: 'pages', pages: [page] }, pages: raw.pages.filter(item => item.page === page) };
      } else if (leaf.name === 'diagnostics.txt') {
        const diagnostics = await this.json(state, selection, 'diagnostics.json') as PdfTextDiagnostics;
        data = diagnostics.pages.find(item => item.page === page);
      } else {
        const map = await this.json(state, selection, 'source-map.json') as SourceMap;
        const entry = selection.pages.find(item => item.page === page)!;
        data = { ...map, totalLines: entry.endLine - entry.startLine + 1,
          lines: map.lines.slice(entry.startLine - 1, entry.endLine).map(line => ({ ...line, line: line.line - entry.startLine + 1 })) };
      }
      return sidecarText(value, data, window);
    }
    return value;
  }
  private async ensureLeaf(bound: BoundResource, route: string) {
    const leaf = pdfPageTextLeaf(route);
    if (isPdfDocumentLeaf(route)) await this.ensure(bound);
    else if (leaf && !bound.state.resources[route]) await this.ensure(bound, leaf.page);
    else if (!bound.state.resources[route]) fail('RESOURCE_NOT_FOUND', 'The resource has not been registered.');
  }
  async read<Value extends FrozenReading | WindowCandidate>(
    bound: BoundResource, route: string, project: ReadingProjection<Value>, window?: PdfReadingWindow,
  ): Promise<Value> {
    await this.ensureLeaf(bound, route);
    const resource = await this.resource(bound, route, window);
    await this.checkSource(bound);
    return project(bound.state, route, resource);
  }
  async export(bound: BoundResource, route: string): Promise<PreparedBundleExport> {
    const args = bound.args, format = args.exportFormat!;
    if (!['text', 'markdown', 'html', 'json'].includes(format)) fail('INVALID_ARGUMENT', 'PDF native text exports support text, markdown, html and json; PNG requires explicit pages.');
    const pageRoute = /^pages\/(\d+)\/reading\.txt$/.exec(route);
    let selected: number[] | undefined;
    if (pageRoute) selected = [Number(pageRoute[1])];
    else if (route !== 'reading.txt') {
      await this.ensureLeaf(bound, route);
      const resource = await this.resource(bound, route);
      const main = format === 'json' ? 'data.json' : 'reading.txt';
      if (!['text','json'].includes(format)) fail('RESOURCE_TYPE_MISMATCH', 'PDF sidecars export as text or JSON.');
      const data = bytes(resource.lines);
      if (format === 'json') JSON.parse(data.toString());
      return { format, main, files: [{ name: main, data }], source: this.owner.sourceDto(bound.state, bound.version), representation: resource.representation!, selection: resource.selection!, alerts: [], coverage: { selectedProcessingComplete: true, projectionComplete: true, assets: 'not-applicable', semanticQuality: 'not-verified' } };
    } else if (args.pages !== undefined && args.pages !== 'all') selected = selectedPages(args.pages, this.owner.config.maxDocumentPages);
    if (!selected) { await this.ensure(bound); selected = this.selection(bound.state).pages.map(page => page.page); }
    else for (const page of selected) await this.ensure(bound, page);
    const state = bound.state, rawPages: Raw['pages'] = [], lines: string[] = [], mapLines: SourceMapLine[] = [], indexPages: PdfPageIndexEntry[] = [], allAlerts: ResourceAlert[] = [];
    const loaded = new Map<PdfTextSelection, { raw: Raw; map: SourceMap; view: string[] }>();
    let quality: 'known-loss' | 'not-verified' = 'not-verified';
    for (const page of selected) {
      const selection = this.selection(state, page), entry = selection.pages.find(item => item.page === page)!;
      const resource = state.resources[`pages/${page}/reading.txt`] as TextResource;
      this.registry.verify(resource);
      let content = loaded.get(selection);
      if (!content) { content = { raw: await this.json(state, selection, 'raw.json') as Raw, map: await this.json(state, selection, 'source-map.json'), view: splitPdfReading(await this.registry.bytes(state, selection.artifacts['reading.txt']!)) }; loaded.set(selection, content); }
      const raw = content.raw;
      rawPages.push(raw.pages.find(item => item.page === page)!);
      const map = content.map;
      const base = lines.length;
      const shift = base + 1 - entry.startLine;
      for (let index = entry.startLine - 1; index < entry.endLine; index++) {
        const line = map.lines[index]!;
        mapLines.push(shift ? { ...line, line: line.line + shift } : line);
        lines.push(exportedPdfLine(content.view[index]!, line, Boolean(args.include_assets)));
      }
      indexPages.push({ ...entry, startLine: base + 1, markerLine: base + 1, endLine: lines.length, readingRange: { startLine: base + 1, endLine: lines.length }, sourceTextArtifact: format === 'json' ? 'data.json' : 'raw.json', sourceTextPointer: `/pages/${rawPages.length - 1}/text` });
      allAlerts.push(...resource.alerts);
      if (resource.semanticQuality === 'known-loss') quality = 'known-loss';
    }
    const selection = { kind: args.pages === undefined && !pageRoute ? 'all' : 'pages', pages: selected };
    const raw = { schema: 'pdf-native-text-v1', pageCount: state.sourcePageCount, selection, pages: rawPages };
    const reading = bytes(lines), files: ExportFile[] = [];
    const main = ({ text: 'reading.txt', markdown: 'document.md', html: 'document.html', json: 'data.json' } as Record<string, string>)[format]!;
    if (format === 'text') files.push({ name: main, data: reading });
    else if (format === 'json') files.push({ name: main, data: jsonBytes(raw) }, { name: 'reading.txt', data: reading });
    else if (format === 'html') {
      const html = renderPlainHtmlDocument(reading.toString(), 'PDF native text');
      const links = args.include_assets ? selected.map(page => `<li><a href="${pdfExportImagePath(page)}">Page ${page}</a></li>`).join('\n') : '';
      files.push({ name: main, data: Buffer.from(links ? html.replace('\n</body>', `\n<section><h2>Page images</h2><ul>\n${links}\n</ul></section>\n</body>`) : html) });
    } else {
      const links = args.include_assets ? selected.map(page => `- [Page ${page}](${pdfExportImagePath(page)})`).join('\n') : '';
      files.push({ name: main, data: Buffer.from(renderFencedTextMarkdown(reading.toString()) + (links ? `\n## Page images\n\n${links}\n` : '')) });
    }
    files.push({ name: 'source-map.json', data: jsonBytes({ schema: 'pdf-source-map-v1', totalLines: lines.length, lines: mapLines }) }, { name: 'page-index.json', data: jsonBytes({ schema: 'pdf-page-index-v1', pageCount: state.sourcePageCount, totalLines: lines.length, pages: indexPages }) }, { name: 'text-manifest.json', data: jsonBytes({ schema: 'pdf-native-export-v1', representation, sourceSha256: state.source.sourceHash, selection, sealed: true, semanticQuality: quality, markers: { origin: 'generated', meaning: '1-based physical PDF page' } }) });
    const assets = args.include_assets ? 'complete' : 'not-requested';
    if (format !== 'json') files.push({ name: 'raw.json', data: jsonBytes(raw) });
    if (format === 'markdown' || format === 'html') files.push({ name: 'reading.txt', data: reading });
    files.push({ name: 'diagnostics.json', data: jsonBytes({ semanticQuality: quality, pages: rawPages.map(item => ({ page: item.page, diagnostics: item.diagnostics })) }) });
    const assetMappings = [];
    if (args.include_assets) for (const page of selected) {
      const rendered = await this.owner.render({ ...args, resourceUri: resourceUri(this.registry.addressName(state.mount), `pages/${page}/${IMAGE_RESOURCE_LEAF}`, bound.version),
        expectedResourceMount: state.mount, page: undefined, pages: undefined, selection: undefined, include_assets: undefined });
      files.push({ name: pdfExportImagePath(page), data: rendered.image, page, width: rendered.width, height: rendered.height });
      assetMappings.push({ page, relativePath: files.at(-1)!.name, evidenceKind: 'page-image', sourceSha256: state.source.sourceHash });
      if (files.reduce((total, item) => total + item.data.length, 0) > this.owner.config.maxArtifactBytes) fail('TOO_LARGE', 'PDF export exceeds its artifact budget.');
    }
    if (args.include_assets) files.push({ name: 'assets.json', data: jsonBytes({ resources: assetMappings }) });
    if (files.reduce((total, item) => total + item.data.length, 0) > this.owner.config.maxArtifactBytes) fail('TOO_LARGE', 'PDF export exceeds its artifact budget.');
    await this.checkSource(bound);
    return { format, main, files, source: this.owner.sourceDto(state, bound.version), representation, selection: selection.kind === 'all' ? 'all physical PDF pages' : `physical PDF pages ${selected.join(',')}`, alerts: distinctLeafAlerts(allAlerts), coverage: { selectedProcessingComplete: true, projectionComplete: true, assets, semanticQuality: quality } };
  }
}
