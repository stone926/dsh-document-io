import { cropSlide } from './pptx/pptx-region.js';
import { presentationCoverage } from './office/object-coverage.js';
import { buildIssuesLedger } from './resource-issues.js';
import { resourceReport } from './resource-report.js';
import { DEFAULT_HOST_MAX_READ_IMAGES } from './config.js';
import { jsonLines, resourceDigest } from './resource-payloads.js';
import type { DocumentService } from './document-service.js';
import { withRecoveryMode } from './recovery-policy.js';
import type { DocumentConfig, ServiceArgs, DerivedArtifact, Source } from './service-types.js';
import type {
  ResourceState, TextResource, ImageResource, BoundResource, PreparedPicture,
  ResourceRenderResult, ResourceRenderBatchResult, PreparedExport, ImageLabel, ImageMetadata, ResourceAlert,
} from './resource-types.js';
import type { WindowCandidate } from './read-window-types.js';
import { renderWorksheetView, resolveWorkbookSelections } from './xlsx/workbook-view.js';
import type { DocumentAccess } from './view/resources.js';
import { blockLineMarkers } from './line-marker.js';
import { createCellResolver } from './structured-cells.js';
import { headingStarts, type FrozenReading, type ReadingProjection } from './reading-navigation.js';
import { rm } from 'node:fs/promises';
import { ResourceRegistry, parseResourceUri, hash, jsonBytes } from './resource-registry.js';
import { SingleFlight } from './cache.js';
import { DocumentError, aborted, isSourceFailure } from './errors.js';
import { presentationPictures, readRegisteredImage, storePresentationPictures } from './pptx/presentation-picture-storage.js';
import { documentField, fieldReading } from './document-fields.js';
import { suggestCall } from './diagnostic-text.js';
import { WordResources } from './word/word-resources.js';
import { ensurePdfFigure, pdfFigurePage } from './pdf/pdf-figure-resources.js';
import { PdfResources } from './pdf/pdf-resources.js';
import { isEbook, isPresentation, isWord, isWorkbook } from './document-formats.js';
import type { EbookImageManifest } from './ebook/ebook-images.js';
import { prepareEbookPictures } from './ebook/ebook-assets.js';
import { readEbookImageInputs } from './ebook/ebook-image-source.js';
import { inspectOriginalImage, mayNeedBackground } from './image/original-image.js';
import { attachmentMediaType } from './image/image-delivery.js';
import { freezeEbookBody } from './ebook/ebook-body-storage.js';
import { freezeEbookEvidence } from './ebook/ebook-evidence.js';
import { alert, asText, EXPORT_ORIGINAL, fail, label, positive } from './resource-projection-utils.js';
import {
  backendIdentity, bindResource, resolveResource,
  pageImageIndex, slideReadingIndex, sourceDto, worksheetImageSelection,
} from './resource-binding.js';
import {
  ensureWorkbookDetail, ensureWorkbookInventory, ensureWorkbookSelection, freezeWorkbook, publishWorkbookMediaImages, recalculateResourceWorkbook, workbookContentResource, workbookDetail,
} from './xlsx/workbook-resources.js';
import { RECALCULATED_WORKBOOK, parseWorksheetRoute, workbookAuditRoute, workbookRoute } from './xlsx/workbook-routes.js';
import {
  buildCompactSourceMap,
  withBusinessResources,
  buildPresentationIndex,
  buildProvenancePayload,
  buildWorkbookIndex,
} from './resource-index.js';
import { materializeReadingText, projectReading, projectSlideReading } from './resource-projection.js';
import { readingContext, readingSummary, windowCandidate } from './resource-window.js';
import { portableResource, type PortableImageAsset } from './portable-export.js';
import { prepareDocumentExport } from './export/index.js';
import { prepareEmbeddedOfficeReferences, type EmbeddedOfficeReference } from './office/embedded-office-resources.js';
import { publishPresentationEvidence } from './pptx/presentation-evidence.js';
import { worksheetRangeSegment } from './selection.js';
import { IMAGE_RESOURCE_LEAF, isImageResourceRoute, resourceUri, splitRouteBases, storedImageRoute, VERSION_HISTORY_ROUTE, withContentBasis } from './resource-uri.js';
import { readVersionHistory } from './version-list.js';
import { ENTIRE_DOCUMENT, parsePageSelection, type PageSelection } from './view/pages.js';
import { officeImageFailure } from './office/office-image-recovery.js';
import { missingFontsAlert } from './office/office-export.js';
import { distinctLeafAlerts } from './reading-facts.js';

function imageLabel(format: string, metadata: ImageMetadata, recipe?: ImageResource): ImageLabel {
  const selection = recipe?.selectionArgs ?? metadata.selection;
  if (metadata.pageKind === 'worksheet-range' || selection?.sheet || selection?.range) {
    return {
      format,
      unitKind: 'sheet',
      evidence: 'worksheet range',
      ...(selection?.sheet !== undefined ? { sheet: selection.sheet } : {}),
      ...(selection?.range !== undefined ? { range: selection.range } : {}),
    };
  }
  if (recipe?.inkComposite) return { format, evidence: 'ink composite' };
  if (recipe?.tablePreview) return { format, evidence: 'saved preview' };
  if (recipe?.evidenceKind === 'embedded-asset' || metadata.pageKind === 'embedded-asset') {
    return { format, evidence: 'embedded image' };
  }
  const index = metadata.page ?? recipe?.page;
  const total = metadata.pageCount ?? recipe?.expectedPageCount;
  const evidence = recipe?.evidenceKind === 'page-crop'
    ? 'page crop'
    : metadata.pageKind === 'printed-page'
      ? 'printed page'
      : 'rendered page';
  return {
    format,
    evidence,
    ...(index === undefined ? {} : { unitKind: isPresentation(format) ? 'slide' : 'page', index }),
    ...(index === undefined || total === undefined ? {} : { total }),
  };
}

function imageAlerts(metadata?: ImageMetadata) {
  const alerts: ResourceAlert[] = [];
  if (metadata?.slideRegion) {
    alerts.push(alert('SLIDE_REGION', 'Slide crop at the declared frame. Rendered cells may extend beyond it.', 'info',
      { params: { overlay: metadata.slideRegion.overlay } }));
  }
  const fonts = metadata?.missingFonts?.length ? missingFontsAlert(metadata.missingFonts) : undefined;
  if (fonts) alerts.push(fonts);
  alerts.push(...(metadata?.warnings ?? []).map(message => alert('RENDER_WARNING', message)));
  if (metadata?.sourceSlideHidden && metadata.page !== undefined) {
    alerts.push(alert('SOURCE_SLIDE_HIDDEN', 'The source presentation marks this slide hidden.', 'info',
      { unit: { kind: 'slide', index: metadata.page }, source: `slides/${metadata.page}` }));
  }
  const preparation = metadata?.worksheetRenderPreparation;
  if (preparation) {
    const { hiddenSheetRevealed, revealedRowRecords: rows, revealedColumnSpans: columns,
      defaultRowsHidden, defaultColumnsHidden, worksheetFilterRemoved } = preparation;
    if (hiddenSheetRevealed || rows || columns || defaultRowsHidden || defaultColumnsHidden || worksheetFilterRemoved) {
      const sheet = metadata?.selection?.sheet;
      alerts.push(alert('WORKSHEET_HIDDEN_CONTENT', 'The worksheet image includes saved hidden content.', 'info', {
        ...(sheet && { source: sheet }),
        params: { ...(sheet && { sheet }), visibility: metadata?.worksheetVisibility ?? 'visible',
          rows, columns, defaultRowsHidden, defaultColumnsHidden, worksheetFilterRemoved },
      }));
    }
  }
  return alerts;
}
export class DocumentResources {
  service: DocumentService; config: DocumentConfig; registry: ResourceRegistry; flights: SingleFlight; health: Map<string, { fingerprint: string }>;
  word: WordResources;
  pdf: PdfResources;
  constructor(service: DocumentService, decodedStates?: import('./decoded-states.js').DecodedStates) {
    this.service = service;
    this.config = service.config;
    this.registry = new ResourceRegistry(service.workspace, this.config.maxArtifactBytes, this.config.totalTimeoutMs, decodedStates, this.config.maxInputBytes, this.config.cacheMaxBytes);
    this.flights = new SingleFlight(this.config.maxQueuedJobs + 1);
    this.health = new Map();
    this.word = new WordResources(this);
    this.pdf = new PdfResources(this);
  }
  sourceDto(state: ResourceState, version?: number, useStableAlias = false) {
    return sourceDto(state, version, useStableAlias);
  }
  async resolveResource({ uri, signal }: { uri: string; signal?: AbortSignal }) {
    return resolveResource(this, { uri, signal });
  }
  async bind(args: ServiceArgs, selectedText = false): Promise<BoundResource> {
    const bound = await bindResource(this, args, selectedText);
    if (!isWorkbook(bound.state.format) || !args.resourceUri) return bound;
    const parsed = parseResourceUri(args.resourceUri, { preferImage: args.intent === 'image' });
    const match = parseWorksheetRoute(parsed.route);
    if (!match || (!bound.state.workbook && /^[1-9]\d*$/u.test(match.selector) && bound.state.resources[parsed.route])) return bound;
    const state = await ensureWorkbookInventory(this, bound, args.signal);
    const names = state.workbook!.sheetNames;
    const name = decodeURIComponent(match.selector);
    const ordinal = /^[1-9]\d*$/u.test(name) ? Number(name) : 0;
    const named = names.indexOf(name) + 1;
    const index = ordinal && ordinal <= names.length ? ordinal : named;
    if (!index) fail('INVALID_ARGUMENT', 'Unknown worksheet. See index.txt for sheet names and 1-based indices.');
    const route = parsed.route.replace(`sheets/${match.selector}/`, `sheets/${index}/`);
    const uri = resourceUri(parsed.mount, route, parsed.version);
    return { ...bound, state, args: { ...bound.args, resourceUri: uri },
      ...(named && named !== index && { sheetNameConflict: `Sheet ${index} selected by index. For the worksheet named "${name}" use sheets/${named}.` }) };
  }
  async backendIdentity(format: string, signal?: AbortSignal) {
    return backendIdentity(this, format, signal);
  }
  project(state: ResourceState, parsed: DerivedArtifact, pictureResources: PreparedPicture[] = [], prefix = '', embedded?: EmbeddedOfficeReference[]) {
    return projectReading(this, state, parsed, pictureResources, prefix, undefined, embedded);
  }
  private assertReadingPolicy(state: ResourceState) {
    if (state.recipe.lineWidth !== this.config.readMaxLineLength) {
      fail('RESOURCE_RECIPE_CHANGED', 'The frozen reading policy differs from this deployment. Read the native path to establish a new representation.');
    }
  }
  private recordPresentationIdentity(state: ResourceState, parsed: DerivedArtifact) {
    const fingerprint = parsed.metadata.parserFingerprint, count = parsed.metadata.pageCount ?? null;
    if (state.parserFingerprint && state.parserFingerprint !== fingerprint) fail('BACKEND_CHANGED', 'Parser identity changed; read the source again.');
    if (state.sourcePageCount !== undefined && state.sourcePageCount !== count) fail('PAGE_MAPPING_UNAVAILABLE', 'The recorded presentation slide count changed.');
    state.parserFingerprint = fingerprint;
    state.sourcePageCount = count;
  }
  async ensureSlide(bound: BoundResource, page: number, signal?: AbortSignal): Promise<ResourceState> {
    const { mount } = bound.state, route = `slides/${page}/reading.txt`;
    return this.flights.run(`${mount}:slide:${page}`, async sharedSignal => {
      const state = await this.registry.load(mount);
      if (state.resources[route]) return state;
      this.assertReadingPolicy(state);
      if (state.sourcePageCount !== undefined && state.sourcePageCount !== null && page > state.sourcePageCount) {
        fail('PAGE_OUT_OF_RANGE', `Slide must be from 1 to ${state.sourcePageCount}.`);
      }
      const parsed = await this.service.derive('parse', { ...bound.args, page, parserFingerprint: state.recipe.backend ?? undefined, signal: sharedSignal },
        { forPublication: true });
      const { pictures, images } = await presentationPictures(parsed.artifacts, sharedSignal);
      const embedded = await prepareEmbeddedOfficeReferences(this, bound, parsed, sharedSignal);
      const projection = projectSlideReading(this, state, page, parsed, pictures, embedded);
      return this.registry.locked(mount, async current => {
        if (current.resources[route]) return current;
        this.recordPresentationIdentity(current, parsed);
        await storePresentationPictures(this.registry, current, images, sharedSignal);
        await publishPresentationEvidence(this.registry, current, projection.view, page, sharedSignal);
        for (const [path, resource] of projection.resources) {
          const upgradable = path.endsWith('/record.json') || path.includes('/tables/');
          this.registry.publish(current, path, resource, upgradable);
        }
        return current;
      }, sharedSignal);
    }, signal);
  }
  async ensureUnit(bound: BoundResource, signal?: AbortSignal) {
    const { mount } = bound.state;
    return this.flights.run(`${mount}:structural-reading`, async sharedSignal => {
      const state = await this.registry.load(mount);
      const route = 'reading.txt';
      if (state.resources[route]) return state;
      this.assertReadingPolicy(state);
      const priorFailure = state.failures?.all;
      const configuration = hash(jsonBytes(this.config));
      if (priorFailure && isSourceFailure(priorFailure.code) && priorFailure.configuration === configuration) {
        throw new DocumentError(priorFailure.code, priorFailure.message, { ...priorFailure, retryClass: 'changed-request' });
      }
      let parsed: DerivedArtifact, pictureResources: PreparedPicture[] = [], embedded: EmbeddedOfficeReference[] = [];
      let presentationImages: ReadonlyMap<string, Buffer> | undefined;
      try {
        parsed = await this.service.derive('parse', { ...bound.args, page: undefined, parserFingerprint: state.recipe.backend ?? undefined,
          selection: state.recipe.selection ?? undefined, signal: sharedSignal }, { forPublication: true });
        if (isEbook(state.format)) {
          const manifest = JSON.parse(parsed.artifacts['ebook-images.json']!.toString('utf8')) as EbookImageManifest;
          pictureResources = await prepareEbookPictures(manifest, parsed.artifacts, (bytes, suffix) => this.registry.putBytes(state, bytes, suffix));
        }
        if (isPresentation(state.format)) {
          ({ pictures: pictureResources, images: presentationImages } = await presentationPictures(parsed.artifacts, sharedSignal));
          embedded = await prepareEmbeddedOfficeReferences(this, bound, parsed, sharedSignal);
        }
        if (isWorkbook(state.format)) {
          embedded = await prepareEmbeddedOfficeReferences(this, bound, parsed, sharedSignal);
        }
      } catch (caught) {
        const e = caught as DocumentError;
        const code = typeof e?.code === 'string' ? e.code : 'DOCUMENT_PARSE_FAILED';
        const recorded = isSourceFailure(code, e?.reason);
        const capacity = code === 'DOCUMENT_BUSY' || isEbook(state.format)
          && ['DOCUMENT_TIMEOUT', 'DOCUMENT_OPERATION_FAILED', 'DOCUMENT_BACKEND_UNAVAILABLE'].includes(code);
        if (['DOCUMENT_BACKEND_CHANGED', 'DOCUMENT_BACKEND_UNAVAILABLE'].includes(code)) this.health.clear();
        if (code !== 'FS_ABORTED' && !sharedSignal.aborted) {
          if (e && typeof e === 'object') {
            e.details = { ...e.details, retryClass: capacity ? 'after-capacity' : 'changed-request', committedUnits: state.journal.processedUnits, recovery: null };
            e.retryable = !recorded;
          }
          if (recorded) {
            await this.registry.locked(mount, current => {
              current.failures ??= {};
              current.failures.all = { unit: 'all', code, message: typeof e?.code === 'string' ? e.message : 'Document parsing failed unexpectedly.', stage: e?.stage ?? 'parse', committedUnits: current.journal.processedUnits, recovery: null, configuration };
            });
          }
        }
        throw e;
      }
      return this.registry.locked(mount, async current => {
        if (current.resources[route]) return current;
        if (isPresentation(current.format)) this.recordPresentationIdentity(current, parsed);
        else {
          if (current.parserFingerprint && current.parserFingerprint !== parsed.metadata.parserFingerprint) fail('BACKEND_CHANGED', 'Parser identity changed; read the source again.');
          current.parserFingerprint = parsed.metadata.parserFingerprint;
          current.sourcePageCount = parsed.metadata.pageCount ?? null;
        }
        if (presentationImages) await storePresentationPictures(this.registry, current, presentationImages, sharedSignal);
        if (isWorkbook(current.format)) await publishWorkbookMediaImages(this, current, parsed.artifacts, sharedSignal);
        const projection = this.project(current, parsed, pictureResources, '', embedded);
        const projectedRaw = projection.view.raw;
        const presentation = isPresentation(current.format);
        const ebook = isEbook(current.format);
        const workbook = isWorkbook(current.format);
        const uri = (r: string) => this.registry.uri(current.mount, r);
        const provenance = buildProvenancePayload(current, projection.metadata);
        const diagnostics = {
          format: current.format,
          warnings: [...new Set([...(projection.metadata.warnings ?? []),
            ...(workbook ? projection.view.alerts.map(item => item.message) : [])])],
        };
        const pageRecords = presentation ? Object.values((projectedRaw as import('./pptx/pptx-types.js').PptxStructure).pages ?? {}) : [];
        const sections = { diagnostics,
          ...(presentation && { nonText: presentationCoverage(pageRecords, projection.view.units?.total ?? pageRecords.length) }),
          coverage: projection.metadata.coverage ?? projection.view.coverage, provenance,
          compatibility: projection.compatibilityAudit, embedded: projection.embeddedRecords };
        if (workbook) projection.view.reportSections = sections;
        const compactMap = ebook || presentation ? undefined
          : buildCompactSourceMap(projection.view.lines.length, projection.view.blocks);
        if (workbook) {
          this.registry.publish(current, 'index.txt', withBusinessResources(buildWorkbookIndex(
            current.format,
            projectedRaw as import('./grid-types.js').WorkbookIR,
            projection.view.workbookSheets,
            projection.view.lines.length,
            uri,
            '',
            Boolean(provenance),
            Number.MAX_SAFE_INTEGER,
          ), projection.resources, uri));
        } else if (presentation) {
          this.registry.publish(current, 'index.txt', withBusinessResources(buildPresentationIndex(
            current.format,
            projectedRaw as import('./resource-types.js').ExtractedStructure,
            projection.view,
            embedded,
            uri,
            Boolean(provenance),
          ), projection.resources, uri));
        }
        let characterDetails: string[] | undefined;
        if (ebook) {
          characterDetails = await freezeEbookEvidence(this.registry, current, projection.view, projection.resources, this.config, sharedSignal);
          await freezeEbookBody(this.registry, current, projection.view, projection.resources, sharedSignal);
        }
        if (workbook) await freezeWorkbook(this, current, projection.view, sharedSignal);
        if (presentation) await publishPresentationEvidence(this.registry, current, projection.view, undefined, sharedSignal);
        for (const [path, resource] of projection.resources) {
          if (presentation && current.resources[path] && /^(?:meta\/)?slides\//.test(path)) continue;
          this.registry.publish(current, path, resource);
        }
        this.registry.publish(current, route, projection.view);
        const frozenRoot = ebook || workbook || presentation;
        current.journal = frozenRoot ? { type: 'text', lines: [], references: [], alerts: [], processedUnits: 1, totalUnits: 1, sealed: true }
          : { ...projection.view, processedUnits: 1, totalUnits: 1, sealed: true };
        delete current.failures.all;
        if (compactMap) {
          const mapArtifact = await this.registry.putBytes(current, Buffer.from(compactMap.lines.join('\n') + '\n'), 'json');
          this.registry.publish(current, 'meta/source-map.json', {
            type: 'text',
            lines: [],
            rawArtifact: mapArtifact,
            artifactText: mapArtifact,
            selection: 'reading source map snapshot',
            representation: 'source-map',
            references: [],
            alerts: [],
            processedUnits: 1,
            totalUnits: 1,
          });
          const workbookEvidence = projection.view.workbookEvidence;
          this.registry.publish(current, 'meta/ir.json', {
            type: 'text',
            lines: workbookEvidence ? [] : Array.from(jsonLines(projectedRaw)),
            selection: projection.view.selection,
            representation: 'extracted-ir',
            ...(workbookEvidence ? { workbookEvidence: { ...workbookEvidence, text: true } } : { raw: projectedRaw }),
            references: [],
            alerts: [],
            processedUnits: 1,
            totalUnits: 1,
          });
        }
        if (!current.resources['issues.txt']) {
          const issues = buildIssuesLedger(projection.view.alerts, '', projection.view.unreadSheets, characterDetails);
          this.registry.publish(current, 'issues.txt', {
            type: 'text',
            lines: issues.lines,
            selection: 'document issue ledger',
            representation: 'issues',
            references: [],
            alerts: [],
            processedUnits: 1,
            totalUnits: 1,
          });
        }
        if (!workbook) {
          const diagArtifact = await this.registry.putBytes(current, jsonBytes(resourceReport(current, projection.view, sections)), 'json');
          this.registry.publish(current, 'meta/report.json', {
            type: 'text',
            lines: [],
            rawArtifact: diagArtifact,
            artifactText: diagArtifact,
            selection: 'document diagnostics snapshot',
            representation: 'diagnostics',
            references: [],
            alerts: [],
            processedUnits: 1,
            totalUnits: 1,
          });
        }
        return current;
      }, sharedSignal);
    }, signal);
  }
  // A logical read can visit several leaves. Hold one authorized revision for the whole traversal.
  async withReading<T>(input: ServiceArgs, work: (access: DocumentAccess) => Promise<T>): Promise<T> {
    const uri = input.resourceUri && parseResourceUri(input.resourceUri);
    if (uri && uri.route === VERSION_HISTORY_ROUTE) {
      const { state, version } = await readVersionHistory(this.registry, input, uri.mount, { offset: 1, limit: 1 });
      return work({
        source: this.sourceDto(state, version, true),
        read: (_, offset, limit) => this.read({ ...input, offset, limit }),
        freeze: async () => fail('INVALID_ARGUMENT', 'Version history requires a text read.'),
        worksheets: async () => fail('INVALID_ARGUMENT', 'Version history has no worksheets.'),
      });
    }
    const bound = await this.bind({ ...input, intent: 'text' }, true);
    const { args } = bound;
    const at = (target: Pick<ServiceArgs, 'page' | 'selection'>) => ({ ...args, ...target });
    const read = () => withRecoveryMode(args.recoveryMode ?? 'strict', () => work({
      source: this.sourceDto(bound.state, bound.version, bound.useStableAlias),
      sourceHash: bound.source.isArchived ? undefined : bound.state.source.sourceHash,
      ...(args.format === 'pdf' && { pdfPageCount: () => this.pdf.pageCount(bound) }),
      get pageCount() { return isWord(args.format) ? bound.state.word?.layout?.pageCount : bound.state.sourcePageCount ?? undefined; },
      read: (target, offset, limit) => this.read({ ...at(target), offset, limit }, bound),
      freeze: target => this.readNavigation({ ...at(target), offset: 1, limit: undefined }, bound),
      worksheets: refs => resolveWorkbookSelections(this, bound, refs),
    }));
    return args.format === 'pdf'
      ? this.service.withReadingInput(bound.source, args.format, bound.state.source.sourceHash, read)
      : read();
  }
  async read(args: ServiceArgs, session?: BoundResource): Promise<WindowCandidate> {
    const maxBytes = args.maxBytes ?? this.config.readMaxBytes;
    return this.readProjection(args, (state, route, resource, version, offset, limit, modelAddress) =>
      windowCandidate(this, state, route, resource, offset, limit, version, modelAddress, maxBytes), true, session);
  }
  async readNavigation(args: ServiceArgs, session?: BoundResource): Promise<FrozenReading> {
    return this.readProjection(args, (state, route, resource, version, _offset, _limit, modelAddress) => {
      const summary = readingSummary(this, state, route, resource, version, modelAddress);
      const scannedSheets = resource.workbookSheets?.map(sheet => sheet.name);
      const unreadSheets = resource.unreadSheets;
      const totalSheets = summary.units?.kind === 'sheet' ? summary.units.total : undefined;
      const hasSearchContext = Boolean(resource.blocks?.length || unreadSheets?.length || scannedSheets?.length
        || resource.rubyLines || resource.softHyphens);
      const markers = blockLineMarkers(resource.blocks);
      return {
        ...summary,
        recoveryMode: state.recipe.recoveryMode,
        lines: resource.lines,
        ...(session && { references: [...resource.references] }),
        headingStarts: headingStarts(resource),
        ...(markers.size ? { lineMarkers: markers } : {}),
        contextAt: (offset: number) => readingContext(resource, offset, markers),
        ...(resource.outlineLandmarks ? { outlineLandmarks: resource.outlineLandmarks } : {}),
        ...(hasSearchContext ? {
          searchContext: {
            ...(resource.blocks?.length ? { blocks: resource.blocks } : {}),
            ...(unreadSheets?.length ? { unreadSheets } : {}),
            ...(scannedSheets?.length ? { scannedSheets } : {}),
            ...(summary.part?.kind === 'sheet' && !summary.part.range && resource.workbookSheets?.[0]?.visibility
              ? { sheetVisibility: resource.workbookSheets[0].visibility } : {}),
            ...(totalSheets !== undefined ? { totalSheets } : {}),
            ...(resource.rubyLines ? { rubyLines: resource.rubyLines } : {}),
            ...(resource.softHyphens ? { softHyphens: resource.softHyphens } : {}),
          },
        } : {}),
      };
    }, false, session);
  }
  private async readProjection<Value extends FrozenReading | WindowCandidate>(
    args: ServiceArgs,
    project: (state: ResourceState, route: string, resource: TextResource, version: number,
      offset: number, limit: number, modelAddress?: Pick<BoundResource, 'useStableAlias'>) => Value,
    windowed = false, session?: BoundResource,
  ): Promise<Value> {
    const offset = positive(args.offset ?? 1, 'offset');
    const limit = positive(args.limit ?? this.config.readLimit, 'limit');
    if (limit > this.config.readLimit) fail('INVALID_ARGUMENT', 'limit exceeds the configured read cap.');
    const address = args.resourceUri && parseResourceUri(args.resourceUri);
    if (address && address.route === VERSION_HISTORY_ROUTE) {
      if (!windowed) fail('INVALID_ARGUMENT', 'Use a plain text read with lines and limit for the version list.');
      const { state, resource, version } = await readVersionHistory(this.registry, args, address.mount, { offset, limit });
      return project(state, address.route, resource, version, offset, limit);
    }
    const bound = session ? { ...session, args } : await this.bind({ ...args, intent: 'text' }, true);
    const maxBytes = args.maxBytes ?? this.config.readMaxBytes;
    const makeResult: ReadingProjection<Value> = (state, route, resource) => {
      const total = resource.lineWindow?.total ?? resource.lines.length;
      if (session) session.state = state;
      if (!session && offset > total + 1) fail('OFFSET_OUT_OF_RANGE', `Line offset ${offset} exceeds the ${total}-line selected view.`);
      const resolveCells = bound.args.cells
        ? createCellResolver(this.registry, state, route, resource, this.config)
        : undefined;
      return {
        ...project(state, route, resource, bound.version, Math.min(offset, total + 1), limit, bound.args.modelRead ? bound : undefined),
        ...(!bound.source.isArchived && { sourceHash: state.source.sourceHash }),
        ...(resolveCells ? { resolveCells } : {}),
      };
    };
    const result = await withRecoveryMode(bound.args.recoveryMode ?? 'strict', () =>
      this.readBound(bound, makeResult, windowed ? { offset, limit, maxBytes } : undefined));
    if (bound.state.alias) {
      const unitCount = result.units?.total ?? bound.state.workbook?.sheetNames.length ?? (typeof bound.state.sourcePageCount === 'number' && bound.state.sourcePageCount > 0 ? bound.state.sourcePageCount : undefined);
      const unitKind = result.units?.kind ?? (bound.state.workbook ? 'sheet' : bound.state.format === 'pdf' ? 'page' : isPresentation(bound.state.format) ? 'slide' : isEbook(bound.state.format) ? 'section' : undefined);
      if (unitCount !== undefined || bound.state.workbook?.sheetNames) {
        await this.registry.updateVersionSummary(bound.state.alias, bound.version, {
          ...(unitCount !== undefined && unitKind ? { unitCount, unitKind } : {}),
          ...(bound.state.workbook?.sheetNames ? { sheetNames: bound.state.workbook.sheetNames } : {}),
        }, args.signal);
      }
      if (address && address.version === undefined && isWorkbook(bound.state.format) && result.part?.kind === 'sheet' && result.part.label) {
        const reorder = await this.registry.sheetReorderNotice(
          bound.state.alias, bound.version, result.part.index, result.part.label, args.signal,
        );
        if (reorder) result.sheetReorderedNote = reorder;
      }
    }
    if (bound.sheetNameConflict) result.sheetReorderedNote = bound.sheetNameConflict;
    if (result.references) {
      result.references = result.references.map(reference => {
        if (reference.status !== 'available' || !reference.uri.startsWith('docio://')) return reference;
        const address = parseResourceUri(reference.uri);
        if (address.mount !== result.source.mount || (address.version !== undefined && address.version !== bound.version)) return reference;
        const version = bound.useStableAlias ? undefined : bound.version;
        if (address.version === version) return reference;
        return { ...reference, uri: resourceUri(address.mount, address.route, version) };
      });
    }
    return result;
  }
  private async readBound<Value extends FrozenReading | WindowCandidate>(
    bound: BoundResource, project: ReadingProjection<Value>,
    window?: { offset: number; limit: number; maxBytes: number },
  ): Promise<Value> {
    const { args } = bound;
    if (isEbook(args.format) && args.page !== undefined) fail('PAGE_TEXT_UNAVAILABLE', 'Ebooks use reading order and line windows, without fixed physical pages. Omit pages and continue with lines or limit.');
    if (args.page !== undefined && args.format !== 'pdf' && !isPresentation(args.format) && !isWord(args.format)) fail('PAGE_TEXT_UNAVAILABLE', 'This native format has no reliable physical page text mapping; use read_image with pages.');
    let state = bound.state;
    const workbook = isWorkbook(state.format);
    if (args.recalculate !== undefined && !workbook) {
      fail('INVALID_ARGUMENT', 'recalculate applies only to XLS and XLSX workbooks.');
    }
    const parsedUri = args.resourceUri ? parseResourceUri(args.resourceUri, { maxEmbeddedDepth: this.config.maxEmbeddedDepth }) : undefined;
    const rootLevelUri = parsedUri?.nodeLevel === 'A';
    const basePrefix = workbook && (args.recalculate === true || parsedUri?.sourceBasis === 'recalculated') ? RECALCULATED_WORKBOOK : '';
    const contentMode = args.content ?? parsedUri?.contentBasis ?? 'visible';
    const contentPrefix = contentMode === 'visible' ? '' : `${contentMode}/`;
    let route = parsedUri && !rootLevelUri
      ? (contentMode !== 'visible' && !parsedUri.contentBasis ? withContentBasis(parsedUri.route, contentMode) : parsedUri.route)
      : args.page !== undefined
        ? `${isWord(args.format) ? '' : contentPrefix}${args.format === 'pdf' ? 'pages' : isWord(args.format) ? 'layout/pages' : 'slides'}/${positive(args.page, 'page')}/reading.txt`
        : `${basePrefix}${contentPrefix}reading.txt`;
    if (isWord(args.format)) return this.word.read(bound, route, project, window);
    if (args.format === 'pdf') return this.pdf.read(bound, route, project, window);
    if (route === `original.${state.format}`) {
      return project(state, route, {
        type: 'text',
        lines: [`Original ${state.format.toUpperCase()} source bytes. ${EXPORT_ORIGINAL}`],
        selection: `original ${state.format} bytes`,
        representation: 'original-source-handle',
        references: [],
        alerts: [],
        processedUnits: 1,
        totalUnits: 1,
      });
    }
    const slidePage = slideReadingIndex(state.format, route);
    const sheetKind = workbook && parseWorksheetRoute(route)?.kind;
    const detail = sheetKind === 'detail' || (workbook && workbookAuditRoute.test(route));
    const worksheet = sheetKind === 'reading' || sheetKind === 'sidecar';
    const recalculate = workbook && (args.recalculate === true || route.startsWith(RECALCULATED_WORKBOOK)) && workbookRoute(route);
    if (workbook && contentMode !== 'visible') {
      const contentResult = await workbookContentResource(this, { ...bound, state }, route, args.selection, args.signal);
      return project(contentResult.state, route, contentResult.resource);
    }
    if (workbook && args.selection?.sheet) {
      const selected = await ensureWorkbookSelection(this, { ...bound, state }, args.selection, args.signal);
      state = selected.state;
      route = basePrefix ? `${basePrefix}${selected.route}` : selected.route;
      if (basePrefix && !state.resources[route]) {
        state = await recalculateResourceWorkbook(this, { ...bound, state }, args.signal, route);
      }
    } else {
      if (workbookAuditRoute.test(route)) {
        const rootNeeded = route.startsWith(RECALCULATED_WORKBOOK) ? `${RECALCULATED_WORKBOOK}reading.txt` : 'reading.txt';
        if (!state.resources[rootNeeded]) {
          state = rootNeeded.startsWith(RECALCULATED_WORKBOOK)
            ? await recalculateResourceWorkbook(this, { ...bound, state }, args.signal, rootNeeded)
            : await this.ensureUnit({ ...bound, state }, args.signal);
        }
      } else if (detail) {
        state = await ensureWorkbookDetail(this, bound, route, args.signal);
      }
      if (recalculate && !state.resources[route]) {
        state = await recalculateResourceWorkbook(this, { ...bound, state }, args.signal, route);
      }
      if (worksheet && !state.resources[route]) {
        ({ state, route } = await ensureWorkbookSelection(this, { ...bound, state }, route, args.signal));
      }
    }
    if (!state.resources[route] && !detail) {
      state = slidePage === undefined ? await this.ensureUnit({ ...bound, state }, args.signal) : await this.ensureSlide(bound, slidePage, args.signal);
    }
    const presentation = isPresentation(state.format);
    let resource = route === 'reading.txt' && !isEbook(state.format) && !isWorkbook(state.format) && !presentation
      ? { ...state.journal, selection: label(state.format, undefined, state.recipe.selection) }
      : state.resources[route] ?? (detail ? await workbookDetail(this, state, route, args.signal) : undefined);
    if (!resource && contentMode !== 'visible') {
      const { rest: baseRoute } = splitRouteBases(route);
      const fallback = state.resources[baseRoute];
      if (fallback && fallback.type !== 'image') {
        if (contentMode === 'all') {
          resource = fallback;
        } else {
          const unitMsg = baseRoute.startsWith('slides/') ? '(No hidden content on this slide)'
            : baseRoute.startsWith('sections/') ? '(No hidden content in this section)'
            : '(No hidden content in this document)';
          resource = {
            type: 'text', lines: [unitMsg], selection: `${asText(fallback).selection ?? 'document'} (hidden)`,
            representation: asText(fallback).representation, references: [], alerts: [], processedUnits: 1, totalUnits: 1,
          };
        }
      }
    }
    if (!resource) {
      const field = documentField(route);
      if (presentation && field && !route.startsWith('pages/')) {
        return project(state, route, fieldReading('presentation ' + field + 's', [], this.config));
      }
      const notesMatch = presentation ? /^slides\/([1-9]\d*)\/notes\.txt$/.exec(route) : null;
      if (notesMatch) {
        const root = resourceUri(state.alias ?? state.mount, '', bound.useStableAlias ? undefined : bound.version);
        fail('RESOURCE_NOT_FOUND', suggestCall('read', `Slide ${notesMatch[1]} has no speaker notes in this revision`,
          { file_path: `${root}/index.txt` }, 'See index.txt'));
      }
      const root = resourceUri(state.alias ?? state.mount, '', bound.useStableAlias ? undefined : bound.version);
      fail('RESOURCE_NOT_FOUND', suggestCall('read', `Unknown resource "${route}" in this revision`,
        { file_path: `${root}/index.txt` }, 'See index.txt'));
    }
    if (resource.type === 'image') fail('RESOURCE_TYPE_MISMATCH', 'This resource is not a text view.');
    if (route !== 'reading.txt' || presentation) this.registry.verify(resource);
    const text = await this.materializeEbookText(state, asText(resource), false, window, args.signal);
    return project(state, route, text);
  }
  async materializeEbookText(state: ResourceState, resource: TextResource, raw: boolean, window?: { offset: number; limit: number; maxBytes?: number }, signal?: AbortSignal): Promise<TextResource> {
    return materializeReadingText(this, state, resource, raw, window, signal);
  }
  private async finalizeImageItem(result: ResourceRenderResult, bound: BoundResource, args: ServiceArgs): Promise<ResourceRenderResult> {
    const source = this.sourceDto(bound.state, bound.version, bound.useStableAlias);
    const finalized: ResourceRenderResult = {
      ...result,
      source,
      resourceUri: resourceUri(source.mount, parseResourceUri(result.resourceUri).route, bound.useStableAlias ? undefined : bound.version),
      ...(!bound.source.isArchived ? { sourceHash: bound.state.source.sourceHash } : {}),
    };
    const sourceType = finalized.mimeType ?? 'image/png';
    const accepted = args.imageLimits?.mediaTypes;
    const target = args.imageOutput === 'attachment' ? attachmentMediaType(sourceType, accepted) : 'image/png';
    if (!target) throw new DocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'The attachment service accepts no supported image format.');
    const autoBackground = !!(args.modelRead && args.imageOutput === 'attachment'
      && (finalized.evidenceKind === 'saved-preview' || finalized.evidenceKind === 'embedded-asset')
      && mayNeedBackground(finalized.image, sourceType));
    if (target === sourceType && !autoBackground) {
      if (args.imageOutput === 'attachment' || finalized.mimeType !== 'image/png' || finalized.evidenceKind !== 'embedded-asset') return finalized;
      const info = inspectOriginalImage(finalized.image, this.config, 'image/png');
      if (!info) fail('WORKER_PROTOCOL', 'Stored PNG has an invalid container.');
      if (info.frames === 1 && info.defaultIsFirstFrame === undefined && (info.orientation ?? 1) === 1) return finalized;
    }
    try {
      const encoded = await this.service.encodeAttachmentImage(finalized.image, target, args.signal, autoBackground);
      if (autoBackground && target === sourceType && encoded.image.length > (args.imageLimits?.maxImageBytes ?? Infinity)) return finalized;
      return { ...finalized, image: encoded.image, width: encoded.width, height: encoded.height, mimeType: target,
        ...(encoded.background && { label: { ...finalized.label, background: encoded.background } }) };
    } catch (error) {
      aborted(args.signal);
      // A display-only enhancement can fall back to the verified original
      // when the attachment service accepts it and no transcode is required.
      if (autoBackground && target === sourceType && error instanceof DocumentError
        && ['DOCUMENT_BACKEND_UNAVAILABLE', 'DOCUMENT_TOO_LARGE', 'DOCUMENT_RENDER_FAILED'].includes(error.code)) return finalized;
      throw error;
    }
  }
  async render(args: ServiceArgs): Promise<ResourceRenderResult> {
    const bound = await this.bind({ ...args, intent: 'image' });
    return withRecoveryMode(bound.args.recoveryMode ?? 'strict', async () => {
      const result = await this.renderImageResource(bound, args.source);
      return this.finalizeImageItem(result, bound, args);
    });
  }
  async renderBatch(args: ServiceArgs): Promise<ResourceRenderBatchResult> {
    const parsedUri = args.resourceUri
      ? parseResourceUri(args.resourceUri, { maxEmbeddedDepth: this.config.maxEmbeddedDepth, preferImage: true })
      : undefined;
    if (parsedUri && !args.worksheetReferences && (parsedUri.nodeLevel !== 'A' || isImageResourceRoute(parsedUri.route))) {
      const single = await this.render({ ...args, resourceUri: parsedUri.canonicalUri });
      const root = single.source.versionRoot ?? resourceUri(single.source.mount, '');
      return {
        items: [single],
        root,
        source: single.source,
        ...(single.sourceHash ? { sourceHash: single.sourceHash } : {}),
        ...(single.dpi !== undefined ? { dpi: single.dpi } : {}),
        ...(single.label.total !== undefined ? { unitTotal: single.label.total } : {}),
        alerts: distinctLeafAlerts(single.alerts ?? []),
      };
    }
    const bound = await this.bind({ ...args, intent: 'image' });
    return withRecoveryMode(bound.args.recoveryMode ?? 'strict', () => this.renderBoundBatch(bound, args));
  }
  private async renderBoundBatch(bound: BoundResource, args: ServiceArgs): Promise<ResourceRenderBatchResult> {
    const format = bound.args.format;
    if (isEbook(format)) {
      fail('PAGE_TEXT_UNAVAILABLE', 'Ebooks have no fixed physical page numbers. Read an embedded image URI returned by the reading view.');
    }
    const baseMaxImages = args.modelRead
      ? (args.imageLimits?.maxImagesPerMessage ?? DEFAULT_HOST_MAX_READ_IMAGES)
      : (typeof args.maxImages === 'number'
        ? Math.min(this.config.maxDocumentPages, args.maxImages)
        : this.config.maxDocumentPages);
    const maxImages = Math.min(
      baseMaxImages,
      args.maxImages ?? baseMaxImages,
      args.imageLimits?.maxImagesPerMessage ?? baseMaxImages,
    );
    if (args.worksheetReferences && !isWorkbook(format)) fail('INVALID_ARGUMENT', 'range applies only to XLS and XLSX workbooks.');
    const resolveRequestedPages = (): PageSelection => {
      if (args.pages !== undefined) {
        return typeof args.pages === 'string'
          ? parsePageSelection(args.pages, maxImages, args.modelRead ? 'render' : 'export') : args.pages;
      }
      if (args.page !== undefined) return [args.page];
      return ENTIRE_DOCUMENT;
    };
    if (isWord(format)) {
      const batch = await this.word.renderBatch(bound, resolveRequestedPages());
      const items = await Promise.all(batch.items.map(item => this.finalizeImageItem(item, bound, args)));
      const source = items[0]?.source ?? this.sourceDto(bound.state, bound.version, bound.useStableAlias);
      return {
        items,
        root: source.versionRoot ?? resourceUri(source.mount, ''),
        source,
        ...(!bound.source.isArchived ? { sourceHash: bound.state.source.sourceHash } : {}),
        ...(batch.dpi !== undefined ? { dpi: batch.dpi } : {}),
        ...(batch.unitTotal !== undefined ? { unitTotal: batch.unitTotal } : {}),
        alerts: distinctLeafAlerts(batch.alerts),
      };
    }
    const worksheetArea = isWorkbook(format) && args.pages === undefined && args.page === undefined;
    const batch = worksheetArea
      ? await renderWorksheetView(this, bound, args, maxImages).catch(error => officeImageFailure(error, bound, args))
      : format === 'pdf'
        ? await this.service.renderPdfPages({ ...bound.args, pages: resolveRequestedPages(), selection: undefined })
        : await this.service.renderOfficePages({ ...bound.args, pages: resolveRequestedPages(), selection: undefined })
          .catch(error => officeImageFailure(error, bound, args));
    let state = bound.state;
    if (worksheetArea && !state.workbook) {
      state = await ensureWorkbookInventory(this, bound, args.signal).catch(() => state);
    }
    const staged: {
      rendered: typeof batch.items[number];
      base: string;
      imageHash: string;
      renderIdentity: string;
      artifact: string;
    }[] = [];
    for (const rendered of batch.items) {
      const { image } = rendered;
      const imageHash = hash(image);
      const renderIdentity = hash(jsonBytes({
        fingerprint: rendered.renderFingerprint ?? rendered.renderId,
        generation: rendered.generation,
        dpi: rendered.dpi,
        width: rendered.width,
        height: rendered.height,
      }));
      const artifact = await this.registry.putBytes(state, image, 'png');
      let base: string;
      if (rendered.pageKind === 'worksheet-range' || rendered.selection?.sheet || rendered.selection?.range) {
        const sheetName = rendered.selection?.sheet;
        const sheetIndex = (sheetName ? state.workbook?.sheetNames.indexOf(sheetName) ?? -1 : -1) + 1
          || rendered.sourceWorksheetOrder || 1;
        base = rendered.selection?.range
          ? `sheets/${sheetIndex}/ranges/${worksheetRangeSegment(rendered.selection.range)}`
          : `sheets/${sheetIndex}`;
      } else {
        base = `${isPresentation(state.format) ? 'slides' : 'pages'}/${rendered.page}`;
      }
      staged.push({ rendered, base, imageHash, renderIdentity, artifact });
    }
    const publishedRoutes: string[] = [];
    state = await this.registry.locked(state.mount, current => {
      for (const entry of staged) {
        const route = `${entry.base}/${IMAGE_RESOURCE_LEAF}`;
        const previous = current.resources[route] as ImageResource | undefined;
        if (previous?.expectedPageCount !== undefined && (entry.rendered.page !== previous.page || entry.rendered.pageCount !== previous.expectedPageCount)) {
          fail('PAGE_MAPPING_UNAVAILABLE', 'PDFium page numbering does not match the frozen native-text page index.');
        }
        const dpiKey = String(entry.rendered.dpi ?? this.config.renderDpi);
        const { image: _image, ...metadata } = entry.rendered;
        const variant = {
          artifact: entry.artifact,
          imageHash: entry.imageHash,
          renderIdentity: entry.renderIdentity,
          ...(entry.rendered.renderFingerprint ? { renderFingerprint: entry.rendered.renderFingerprint } : {}),
          metadata,
        };
        const existingVariant = previous?.variants?.[dpiKey];
        if (existingVariant && existingVariant.imageHash !== entry.imageHash && existingVariant.renderIdentity === entry.renderIdentity) {
          fail('RESOURCE_REPRODUCTION_MISMATCH', 'The image could not be reproduced exactly.');
        }
        const variants = { ...(previous?.variants ?? {}), [dpiKey]: variant };
        const keepPrimary = Boolean(previous?.artifact && previous.metadata?.dpi !== entry.rendered.dpi);
        const imageResource: ImageResource = {
          ...(previous ?? {
            type: 'image',
            ...(entry.rendered.page !== undefined ? { page: entry.rendered.page } : {}),
            selection: label(state.format, entry.rendered.page, entry.rendered.selection),
            ...(entry.rendered.selection ? { selectionArgs: entry.rendered.selection } : {}),
          }),
          ...(keepPrimary ? {} : {
            renderFingerprint: entry.rendered.renderFingerprint,
            artifact: entry.artifact,
            imageHash: entry.imageHash,
            renderIdentity: entry.renderIdentity,
            metadata,
          }),
          variants,
        };
        delete imageResource.digest;
        current.resources[route] = { ...imageResource, digest: resourceDigest(imageResource) };
        publishedRoutes.push(route);
      }
      return current;
    }, args.signal);
    const items: ResourceRenderResult[] = [];
    const allAlerts: ResourceAlert[] = [];
    const batchFonts = batch.missingFonts?.length ? missingFontsAlert(batch.missingFonts) : undefined;
    if (batchFonts) allAlerts.push(batchFonts);
    for (let index = 0; index < staged.length; index++) {
      const entry = staged[index]!;
      const route = publishedRoutes[index]!;
      const rawItem: ResourceRenderResult = {
        ...entry.rendered,
        label: imageLabel(state.format, entry.rendered),
        evidenceKind: 'rendered-page',
        resourceUri: this.registry.uri(state.mount, route),
        source: this.sourceDto(state),
        mount: state.mount,
        selectionLabel: state.resources[route]!.selection,
        representation: 'page-image',
        alerts: imageAlerts(entry.rendered),
      };
      const finalized = await this.finalizeImageItem(rawItem, { ...bound, state }, args);
      items.push(finalized);
      allAlerts.push(...(finalized.alerts ?? []));
    }
    const source = items[0]?.source ?? this.sourceDto(state, bound.version, bound.useStableAlias);
    return {
      items,
      root: source.versionRoot ?? resourceUri(source.mount, ''),
      source,
      ...(!bound.source.isArchived ? { sourceHash: state.source.sourceHash } : {}),
      ...(batch.dpi !== undefined ? { dpi: batch.dpi } : {}),
      ...(batch.pageCount !== undefined ? { unitTotal: batch.pageCount } : {}),
      alerts: distinctLeafAlerts(allAlerts),
    };
  }
  private async renderImageResource(bound: BoundResource, originalSource: Source): Promise<ResourceRenderResult> {
    const { args } = bound;
    if (isWord(args.format)) return this.word.render(bound, args.resourceUri ? parseResourceUri(args.resourceUri).route : undefined);
    let state = bound.state; let recipe: ImageResource | undefined, route: string | undefined;
    if (args.resourceUri) {
      route = parseResourceUri(args.resourceUri).route;
      if (!state.workbook && isWorkbook(state.format) && (route.startsWith('sheets/') || route.startsWith('recalculated/sheets/'))
        && !state.resources[storedImageRoute(state.resources, route)]) {
        state = await ensureWorkbookInventory(this, bound, args.signal);
      }
      if (!state.resources[storedImageRoute(state.resources, route)] && isImageResourceRoute(route) && !pageImageIndex(state.format, route)) {
        if (state.format === 'pdf' && pdfFigurePage(route)) {
          state = await ensurePdfFigure(this.pdf, bound, route);
        } else if (isPresentation(state.format) || isEbook(state.format)) {
          const slide = slideReadingIndex(state.format, route);
          state = slide === undefined ? await this.ensureUnit(bound, args.signal) : await this.ensureSlide(bound, slide, args.signal);
        } else if (isWorkbook(state.format) && /^sheets\/[1-9]\d*\/figures\/[1-9]\d*\//.test(route)) {
          state = await this.ensureUnit(bound, args.signal);
        }
      }
      const storedRoute = storedImageRoute(state.resources, route);
      recipe = state.resources[storedRoute] as ImageResource | undefined;
      if (recipe && !recipe.artifact && !recipe.ebookSource) route = storedRoute;
      if (!recipe) {
        const page = pageImageIndex(state.format, route);
        const selection = worksheetImageSelection(state, route);
        if (page !== undefined) recipe = { type: 'image', page, selection: label(state.format, page) };
        else if (selection) recipe = { type: 'image', selection: label(state.format, undefined, selection), selectionArgs: selection };
      }
      if (!recipe && /^slides\/\d+\/tables\/\d+\/image\.png$/u.test(route)) {
        if (!state.resources[route.replace(/image\.png$/u, 'reading.txt')]) fail('RESOURCE_NOT_FOUND', 'No such table on this slide.');
        fail('PAGE_MAPPING_UNAVAILABLE', 'No verified table region for this slide. Read the full slide image.');
      }
      if (!recipe || recipe.type !== 'image') fail('RESOURCE_TYPE_MISMATCH', 'This resource is not an image.');
      this.registry.verify(recipe);
      if (isWorkbook(state.format) && (recipe.selectionArgs?.range || recipe.metadata?.selection?.range
        || recipe.metadata?.pageKind === 'worksheet-range')) {
        if (recipe.artifact && !recipe.metadata?.worksheetRenderPreparation) {
          const selection = recipe.selectionArgs ?? recipe.metadata?.selection;
          if (!selection?.sheet || !selection.range) fail('RESOURCE_EXPIRED', 'Select the original worksheet and range to render this image again.');
          recipe = { type: 'image', selection: recipe.selection, selectionArgs: selection };
          route = undefined;
        }
      }
      if (recipe.ebookSource && !recipe.artifact) {
        const fingerprint = state.recipe.backend ?? state.parserFingerprint;
        if (!fingerprint || state.parserFingerprint && state.parserFingerprint !== fingerprint) fail('RESOURCE_RECIPE_CHANGED', 'The electronic book image recipe has no consistent implementation identity; read the source again.');
        const sourceRecipe = recipe;
        const sourceType = sourceRecipe.ebookSource?.mediaType;
        const accepted = args.imageLimits?.mediaTypes;
        const originalType = args.imageOutput === 'attachment' && sourceType
          && (!accepted || accepted.includes(sourceType) || !accepted.includes('image/png')) ? sourceType : undefined;
        const rendered = await this.flights.run(`${state.mount}:ebook-image:${sourceRecipe.digest}:${fingerprint}:${originalType ?? 'normalized'}`, async signal => {
          this.registry.verify(sourceRecipe);
          const directory = await this.registry.directory(state.mount);
          const { original, dependencies } = await readEbookImageInputs(directory, sourceRecipe.ebookSource!, state.format, this.config, signal);
          if (originalType) {
            const info = inspectOriginalImage(original, this.config, originalType);
            if (!info || info.width !== sourceRecipe.metadata?.width || info.height !== sourceRecipe.metadata?.height) fail('RESOURCE_REPRODUCTION_MISMATCH', 'The original electronic book image differs from its registered dimensions or format.');
            return { image: original };
          }
          const saved = await this.registry.loadEbookImage(state, sourceRecipe, fingerprint, this.config.maxImageBytes, signal);
          if (saved) return saved;
          if (await this.backendIdentity(state.format, signal) !== fingerprint) fail('RESOURCE_RECIPE_CHANGED', 'The electronic book image implementation changed before materialization; read the source again.');
          const rendered = await this.service.renderEbookAsset(original, dependencies, signal);
          if (rendered.width !== sourceRecipe.metadata?.width || rendered.height !== sourceRecipe.metadata?.height) fail('WORKER_PROTOCOL', 'Electronic book normalized image dimensions differ from source evidence.');
          return this.registry.publishEbookImage(state, sourceRecipe, fingerprint, rendered.image, async () => {
            aborted(signal);
            if (await this.backendIdentity(state.format, signal) !== fingerprint) fail('RESOURCE_RECIPE_CHANGED', 'The electronic book image implementation changed before publication; read the source again.');
            const snapshot = await this.service.snapshot(bound.source.isArchived ? bound.source : originalSource, state.format, signal);
            try { if (snapshot.hash !== state.source.sourceHash) fail('RESOURCE_SOURCE_CHANGED', 'The source changed before its image could be published.'); }
            finally { await rm(snapshot.directory, { recursive: true, force: true }); }
          }, this.config.maxImageBytes, signal);
        }, args.signal);
        return {
          ...sourceRecipe.metadata!,
          image: rendered.image,
          mimeType: originalType ?? 'image/png',
          label: { format: state.format, evidence: 'embedded image' },
          evidenceKind: sourceRecipe.evidenceKind ?? 'embedded-asset',
          resourceUri: this.registry.uri(state.mount, parseResourceUri(args.resourceUri).route),
          source: this.sourceDto(state),
          mount: state.mount,
          selectionLabel: sourceRecipe.selection,
          representation: 'page-image',
          alerts: originalType ? [] : imageAlerts(sourceRecipe.metadata),
        };
      }
      if (recipe.artifact) {
        const requestedDpi = args.dpi;
        const variant = requestedDpi !== undefined ? recipe.variants?.[String(requestedDpi)] : undefined;
        const primaryMatches = requestedDpi === undefined
          || recipe.evidenceKind === 'embedded-asset'
          || recipe.metadata?.dpi === requestedDpi;
        const matched = variant ?? (primaryMatches ? {
          artifact: recipe.artifact,
          imageHash: recipe.imageHash,
          metadata: recipe.metadata,
        } : undefined);
        if (matched) {
          const image = await readRegisteredImage(this.registry, state, matched.artifact, matched.imageHash, args.signal);
          const metadata = matched.metadata;
          if (!metadata) fail('WORKER_PROTOCOL', 'Published image dimensions are missing.');
          return {
            ...metadata,
            image,
            label: imageLabel(state.format, metadata, recipe),
            evidenceKind: recipe.evidenceKind ?? 'rendered-page',
            resourceUri: this.registry.uri(state.mount, parseResourceUri(args.resourceUri).route),
            source: this.sourceDto(state),
            mount: state.mount,
            selectionLabel: recipe.selection,
            representation: 'page-image',
            alerts: imageAlerts(metadata),
          };
        }
        const page = recipe.page ?? pageImageIndex(state.format, route!);
        const selection = recipe.selectionArgs ?? recipe.metadata?.selection ?? worksheetImageSelection(state, route!);
        recipe = {
          ...recipe,
          artifact: undefined,
          imageHash: undefined,
          ...(page !== undefined ? { page } : {}),
          ...(selection ? { selectionArgs: selection } : {}),
        };
      }
    }
    if (isEbook(args.format)) fail('PAGE_TEXT_UNAVAILABLE', 'Ebooks have no fixed physical page numbers. Read an embedded image URI returned by the reading view.');
    const imageSelection = recipe?.selectionArgs ?? args.selection;
    const renderArgs = { ...bound.args, page: recipe?.page ?? args.page, crop: recipe?.crop,
      selection: imageSelection?.sheet || imageSelection?.range ? imageSelection : undefined, imageLimits: undefined };
    const parentImage = await this.service.render(renderArgs).catch(error => officeImageFailure(error, bound, renderArgs));
    const rendered = recipe?.slideRegion ? await cropSlide(parentImage, recipe.slideRegion, this.config, args.signal) : parentImage;
    const base = rendered.selection?.sheet
      ? rendered.selection.range
        ? `sheets/${rendered.sourceWorksheetOrder ?? ((state.workbook?.sheetNames.indexOf(rendered.selection.sheet) ?? -1) + 1 || 1)}/ranges/${worksheetRangeSegment(rendered.selection.range)}`
        : `sheets/${rendered.sourceWorksheetOrder ?? ((state.workbook?.sheetNames.indexOf(rendered.selection.sheet) ?? -1) + 1 || 1)}`
      : `${isPresentation(state.format) ? 'slides' : 'pages'}/${rendered.page}`;
    if (recipe && route && !recipe.artifact && (imageSelection?.range && route !== storedImageRoute(state.resources, `${base}/${IMAGE_RESOURCE_LEAF}`)
      || recipe.page !== undefined && rendered.page !== recipe.page)) {
      fail('PAGE_MAPPING_UNAVAILABLE', 'The image does not match the source location selected by its route.');
    }
    if (recipe?.expectedPageCount !== undefined && (rendered.page !== recipe.page || rendered.pageCount !== recipe.expectedPageCount)) fail('PAGE_MAPPING_UNAVAILABLE', 'PDFium page numbering does not match the frozen native-text page index.');
    if (recipe?.renderFingerprint && rendered.renderFingerprint !== recipe.renderFingerprint && args.dpi === undefined) fail('RESOURCE_EXPIRED', 'The renderer changed before this image was materialized; read the source page again.');
    const { image, ...metadata } = rendered;
    const imageHash = hash(image);
    const renderIdentity = hash(jsonBytes({ fingerprint: rendered.renderFingerprint ?? rendered.renderId, generation: rendered.generation, dpi: rendered.dpi, width: rendered.width, height: rendered.height,
      ...(rendered.slideRegion && { region: rendered.slideRegion, frame: recipe?.slideRegion }) }));
    const artifact = await this.registry.putBytes(state, image, 'png');
    state = await this.registry.locked(state.mount, current => {
      route ??= `${base}/${IMAGE_RESOURCE_LEAF}`;
      const previous = current.resources[route] as ImageResource | undefined;
      if (previous?.expectedPageCount !== undefined && (rendered.page !== previous.page || rendered.pageCount !== previous.expectedPageCount)) fail('PAGE_MAPPING_UNAVAILABLE', 'PDFium page numbering does not match the frozen native-text page index.');
      const dpiKey = String(rendered.dpi ?? this.config.renderDpi);
      const variant = {
        artifact,
        imageHash,
        renderIdentity,
        ...(rendered.renderFingerprint ? { renderFingerprint: rendered.renderFingerprint } : {}),
        metadata,
      };
      const existingVariant = previous?.variants?.[dpiKey];
      if (existingVariant && existingVariant.imageHash !== imageHash && existingVariant.renderIdentity === renderIdentity) {
        fail('RESOURCE_REPRODUCTION_MISMATCH', 'The image could not be reproduced exactly.');
      }
      const variants = { ...(previous?.variants ?? {}), [dpiKey]: variant };
      const keepPrimary = Boolean(previous?.artifact && previous.metadata?.dpi !== rendered.dpi);
      const imageResource: ImageResource = {
        ...(previous ?? { type: 'image', page: rendered.page, selection: label(state.format, rendered.page, rendered.selection) }),
        ...(keepPrimary ? {} : { renderFingerprint: rendered.renderFingerprint, artifact, imageHash, renderIdentity, metadata }),
        variants,
      };
      delete imageResource.digest;
      current.resources[route] = { ...imageResource, digest: resourceDigest(imageResource) };
      return current;
    }, args.signal);
    return {
      ...rendered,
      label: imageLabel(state.format, rendered, recipe),
      evidenceKind: recipe?.evidenceKind ?? 'rendered-page',
      resourceUri: this.registry.uri(state.mount, route!),
      source: this.sourceDto(state),
      mount: state.mount,
      selectionLabel: state.resources[route!]!.selection,
      representation: 'page-image',
      alerts: imageAlerts(rendered),
    };
  }
  async export(args: ServiceArgs): Promise<PreparedExport> {
    return prepareDocumentExport(this, args);
  }
  async portable(state: ResourceState, resource: TextResource, format: string, images?: readonly PortableImageAsset[], signal?: AbortSignal) {
    return portableResource(this, state, resource, format, images, signal);
  }
  async close() { await this.flights.close(); await this.registry.flushPrune(); this.word.clear(); }
}
