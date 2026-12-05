import { jsonLines, resourceDigest } from './resource-payloads.js';
import type { DocumentService } from './document-service.js';
import type { DocumentConfig, ServiceArgs, DerivedArtifact } from './service-types.js';
import type {
  ResourceState, TextResource, ImageResource, BoundResource, PreparedPicture,
  ResourceRenderResult, PreparedBundleExport, ImageLabel, ImageMetadata,
} from './resource-types.js';
import type { WindowCandidate } from './read-window-types.js';
import { headingStarts, type FrozenReading, type ReadingProjection } from './reading-navigation.js';
import { rm } from 'node:fs/promises';
import { basename } from 'node:path';
import { ResourceRegistry, parseResourceUri, hash, jsonBytes } from './resource-registry.js';
import { SingleFlight } from './cache.js';
import { cursorSupplied, foreignCursorMessage, revisionCursor, staleCursorMessage } from './reading-facts.js';
import { DocumentError, aborted, isSourceFailure } from './errors.js';
import { presentationPictures, readRegisteredImage, storePresentationPictures } from './presentation-picture-storage.js';
import { WordResources } from './word-resources.js';
import { PdfResources } from './pdf-resources.js';
import { isEbook, isPresentation, isWord, isWorkbook } from './document-formats.js';
import type { EbookImageManifest } from './ebook-images.js';
import { prepareEbookPictures } from './ebook-assets.js';
import { readEbookImageInputs } from './ebook-image-source.js';
import { inspectOriginalImage } from './original-image.js';
import { attachmentMediaType } from './image-delivery.js';
import { freezeEbookBody } from './ebook-body-storage.js';
import { EBOOK_SOURCE_MAP_SERIALIZER_VERSION, freezeEbookEvidence } from './ebook-evidence.js';
import { alert, asText, fail, label, positive } from './resource-projection-utils.js';
import {
  backendIdentity, bindResource, READING_VERSION, resolveResource,
  pageImageIndex, slideReadingIndex, sourceDto, worksheetImageSelection,
} from './resource-binding.js';
import {
  ensureWorkbookDetail, ensureWorkbookInventory, ensureWorkbookSelection, freezeWorkbook, recalculateResourceWorkbook, workbookDetail,
} from './workbook-resources.js';
import { RECALCULATED_WORKBOOK, workbookDetailRoute, workbookReadingRoute, workbookRoute, workbookSelectionSidecarRoute } from './workbook-routes.js';
import { materializeReadingText, projectReading, projectSlideReading } from './resource-projection.js';
import { readingSummary, windowCandidate } from './resource-window.js';
import { portableResource, prepareBundleExport, type PortableImageAsset } from './portable-export.js';
import { WORKSHEET_REVEAL_SCHEMA } from './worksheet-reveal.js';
import { prepareEmbeddedOfficeReferences, type EmbeddedOfficeReference } from './embedded-office-resources.js';
import { publishPresentationEvidence } from './presentation-evidence.js';
import { worksheetRangeSegment } from './selection.js';
import { IMAGE_RESOURCE_LEAF, isImageResourceRoute, storedImageRoute } from './resource-uri.js';

export { READING_VERSION, WORD_READING_VERSION } from './resource-binding.js';
function imageLabel(format: string, metadata: ImageMetadata, recipe?: ImageResource): ImageLabel {
  const selection = recipe?.selectionArgs ?? metadata.selection;
  if (metadata.pageKind === 'worksheet-range' || selection?.range) {
    return {
      format,
      unitKind: 'sheet',
      evidence: 'worksheet range',
      ...(selection?.sheet !== undefined ? { sheet: selection.sheet } : {}),
      ...(selection?.range !== undefined ? { range: selection.range } : {}),
    };
  }
  if (recipe?.evidenceKind === 'embedded-asset' || metadata.pageKind === 'embedded-asset') {
    return { format, evidence: 'embedded image' };
  }
  const index = metadata.page ?? recipe?.page;
  const total = metadata.pageCount ?? recipe?.expectedPageCount;
  return {
    format,
    evidence: recipe?.evidenceKind === 'page-crop' ? 'page crop' : 'rendered page',
    ...(index === undefined ? {} : { unitKind: isPresentation(format) ? 'slide' : 'page', index }),
    ...(index === undefined || total === undefined ? {} : { total }),
  };
}

function imageAlerts(metadata?: ImageMetadata) {
  const alerts = (metadata?.warnings ?? []).map(message => alert('RENDER_WARNING', message));
  if (metadata?.sourceSlideHidden && metadata.page !== undefined) {
    alerts.push(alert('SOURCE_SLIDE_HIDDEN', 'The source presentation marks this slide hidden.', 'info',
      { source: `slides/${metadata.page}`, params: { slide: metadata.page } }));
  }
  const preparation = metadata?.worksheetRenderPreparation;
  if (preparation?.schema === WORKSHEET_REVEAL_SCHEMA) {
    const { hiddenSheetRevealed, revealedRowRecords: rows, revealedColumnSpans: columns,
      defaultRowsHidden, defaultColumnsHidden, worksheetFilterRemoved } = preparation;
    if (hiddenSheetRevealed || rows || columns || defaultRowsHidden || defaultColumnsHidden || worksheetFilterRemoved) {
      alerts.push(alert('WORKSHEET_HIDDEN_CONTENT', 'The worksheet image includes saved hidden content.', 'info', {
        params: { visibility: metadata?.worksheetVisibility ?? 'visible', rows, columns, defaultRowsHidden, defaultColumnsHidden, worksheetFilterRemoved },
      }));
    }
  }
  return alerts;
}
const ISSUED_CURSOR_READINGS = 1024;
const ISSUED_CURSORS_PER_READING = 8;

export class DocumentResources {
  service: DocumentService; config: DocumentConfig; registry: ResourceRegistry; flights: SingleFlight; health: Map<string, { fingerprint: string }>;
  word: WordResources;
  pdf: PdfResources;
  private readonly issuedCursors = new Map<string, Set<string>>();
  constructor(service: DocumentService, decodedStates?: import('./decoded-states.js').DecodedStates) {
    this.service = service;
    this.config = service.config;
    this.registry = new ResourceRegistry(service.workspace, this.config.maxArtifactBytes, this.config.lockTimeoutMs, decodedStates, this.config.maxInputBytes);
    this.flights = new SingleFlight(this.config.maxQueuedJobs + 1);
    this.health = new Map();
    this.word = new WordResources(this);
    this.pdf = new PdfResources(this);
  }
  sourceDto(state: ResourceState) {
    return sourceDto(state, this.registry);
  }
  async resolveResource({ uri, signal }: { uri: string; signal?: AbortSignal }) {
    return resolveResource(this, { uri, signal });
  }
  async bind(args: ServiceArgs, selectedText = false): Promise<BoundResource> {
    return bindResource(this, args, selectedText);
  }
  async backendIdentity(format: string, signal?: AbortSignal) {
    return backendIdentity(this, format, signal);
  }
  project(state: ResourceState, parsed: DerivedArtifact, pictureResources: PreparedPicture[] = [], prefix = '', embedded?: EmbeddedOfficeReference[]) {
    return projectReading(this, state, parsed, pictureResources, prefix, undefined, embedded);
  }
  private assertReadingPolicy(state: ResourceState) {
    if (state.recipe.lineWidth !== this.config.maxLineChars || JSON.stringify(state.recipe.grid) !== JSON.stringify(this.config.grid ?? {})) {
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
        await publishPresentationEvidence(this.registry, current, projection.view, 'source-slide-reading-v4', page, sharedSignal);
        for (const [path, resource] of projection.resources) this.registry.publish(current, path, resource);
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
        if (!current.resources['index.txt'] && !isEbook(current.format)) this.registry.publish(current, 'index.txt', { type: 'text', lines: [`Source: ${current.source.sourcePath}`, `Source pages: ${current.sourcePageCount ?? 'unknown'}`, 'Figure and table totals: not inventoried globally.'], selection: 'initial inventory', representation: 'source-inventory-v4', references: [], alerts: [], processedUnits: 0, totalUnits: 0 });
        const projection = this.project(current, parsed, pictureResources, '', embedded);
        const projectedRaw = projection.view.raw;
        const presentation = isPresentation(current.format);
        const sourceMap = { serializerVersion: isEbook(current.format) ? EBOOK_SOURCE_MAP_SERIALIZER_VERSION : READING_VERSION,
          totalLines: projection.view.lines.length, blocks: projection.view.blocks };
        if (isEbook(current.format)) {
          await freezeEbookEvidence(this.registry, current, projection.view, projection.resources, sourceMap, this.config.maxArtifactBytes, sharedSignal);
          await freezeEbookBody(this.registry, current, projection.view, projection.resources, sharedSignal);
        }
        if (isWorkbook(current.format)) await freezeWorkbook(this, current, projection.view, sharedSignal);
        if (presentation) await publishPresentationEvidence(this.registry, current, projection.view, READING_VERSION, undefined, sharedSignal);
        for (const [path, resource] of projection.resources) this.registry.publish(current, path, resource);
        this.registry.publish(current, route, projection.view);
        const frozenRoot = isEbook(current.format) || isWorkbook(current.format) || presentation;
        current.journal = frozenRoot ? { type: 'text', lines: [], references: [], alerts: [], processedUnits: 1, totalUnits: 1, sealed: true }
          : { ...projection.view, processedUnits: 1, totalUnits: 1, sealed: true };
        delete current.failures.all;
        if (!isEbook(current.format) && !presentation) {
          const mapArtifact = isWorkbook(current.format) ? await this.registry.putBytes(current, Buffer.from(JSON.stringify(sourceMap)), 'json') : undefined;
          this.registry.publish(current, 'source-map.json', { type: 'text', lines: mapArtifact ? [] : Array.from(jsonLines(sourceMap)), ...(mapArtifact ? { rawArtifact: mapArtifact, artifactText: mapArtifact } : { raw: sourceMap }), selection: 'reading source map snapshot', representation: 'source-map-v4', references: [], alerts: [], processedUnits: 1, totalUnits: 1 });
          const workbookEvidence = projection.view.workbookEvidence;
          this.registry.publish(current, 'data.json', { type: 'text', lines: workbookEvidence ? [] : Array.from(jsonLines(projectedRaw)),
            selection: projection.view.selection, representation: 'extracted-ir-v4',
            ...(workbookEvidence ? { workbookEvidence: { ...workbookEvidence, text: true } } : { raw: projectedRaw }),
            references: [], alerts: [], processedUnits: 1, totalUnits: 1 });
        }
        if (!current.resources['diagnostics.txt']) {
          const diagnostics = [...new Set([
            ...(projection.metadata.warnings ?? []), ...(isWorkbook(current.format)
              ? projection.view.alerts.map(item => item.message) : []),
          ])];
          diagnostics.push(JSON.stringify(projection.metadata.coverage ?? {}));
          this.registry.publish(current, 'diagnostics.txt', { type: 'text', lines: diagnostics,
            selection: 'initial diagnostics snapshot', representation: 'diagnostics-v4', references: [],
            alerts: [], processedUnits: 1, totalUnits: 1 });
        }
        return current;
      }, sharedSignal);
    }, signal);
  }
  cursor(state: ResourceState, route: string, revision: string | null | undefined, supplied?: string): string {
    const current = revisionCursor(state.key, route, revision);
    const address = hash(jsonBytes([state.source.sourceIdentity, state.source.world, state.recipe.selection ?? null, route]));
    const issued = this.issuedCursors.get(address) ?? new Set<string>();
    if (cursorSupplied(supplied) && supplied !== current) {
      const name = basename(state.source.sourcePath.replaceAll('\\', '/'));
      fail('RESOURCE_SOURCE_CHANGED', issued.has(supplied) ? staleCursorMessage(name) : foreignCursorMessage(name),
        { retryClass: 'changed-request' });
    }
    issued.delete(current);
    issued.add(current);
    if (issued.size > ISSUED_CURSORS_PER_READING) issued.delete(issued.values().next().value!);
    this.issuedCursors.delete(address);
    this.issuedCursors.set(address, issued);
    if (this.issuedCursors.size > ISSUED_CURSOR_READINGS) this.issuedCursors.delete(this.issuedCursors.keys().next().value!);
    return current;
  }
  async read(args: ServiceArgs): Promise<WindowCandidate> {
    return this.readProjection(args, (state, route, resource, cursor, offset, limit) =>
      this.window(state, route, resource, offset, limit, cursor), true);
  }
  async readNavigation(args: ServiceArgs): Promise<FrozenReading> {
    return this.readProjection(args, (state, route, resource, cursor) => {
      const summary = readingSummary(this, state, route, resource, cursor);
      const scannedSheets = resource.workbookSheets?.map(sheet => sheet.name);
      const unreadSheets = resource.unreadSheets;
      const totalSheets = summary.units?.kind === 'sheet' ? summary.units.total : undefined;
      const hasSearchContext = Boolean(resource.blocks?.length || unreadSheets?.length || scannedSheets?.length
        || resource.rubyLines || resource.softHyphens);
      return {
        ...summary,
        lines: resource.lines,
        headingStarts: headingStarts(resource),
        ...(resource.outlineLandmarks ? { outlineLandmarks: resource.outlineLandmarks } : {}),
        ...(hasSearchContext ? {
          searchContext: {
            ...(resource.blocks?.length ? { blocks: resource.blocks } : {}),
            ...(unreadSheets?.length ? { unreadSheets } : {}),
            ...(scannedSheets?.length ? { scannedSheets } : {}),
            ...(totalSheets !== undefined ? { totalSheets } : {}),
            ...(resource.rubyLines ? { rubyLines: resource.rubyLines } : {}),
            ...(resource.softHyphens ? { softHyphens: resource.softHyphens } : {}),
          },
        } : {}),
      };
    });
  }
  private async readProjection<Value extends FrozenReading | WindowCandidate>(
    args: ServiceArgs,
    project: (state: ResourceState, route: string, resource: TextResource, cursor: string,
      offset: number, limit: number) => Value,
    windowed = false,
  ): Promise<Value> {
    const offset = positive(args.offset ?? 1, 'offset');
    const limit = positive(args.limit ?? this.config.maxLines, 'limit');
    if (limit > this.config.maxLines) fail('INVALID_ARGUMENT', 'limit exceeds the configured read cap.');
    const makeResult: ReadingProjection<Value> = (state, route, resource, cursor) => {
      const total = resource.lineWindow?.total ?? resource.lines.length;
      if (offset > total + 1) fail('OFFSET_OUT_OF_RANGE', `Offset is beyond the ${total}-line selected view.`);
      const result = project(state, route, resource, cursor, offset, limit);
      if (args.resourceUri && parseResourceUri(args.resourceUri).revision) {
        result.resourceUri = this.registry.revisionUri(state, route);
        if ('references' in result) {
          result.references = result.references.map(reference => {
            if (reference.status !== 'available') return reference;
            const address = parseResourceUri(reference.uri);
            if (address.mount !== state.alias || address.revision) return reference;
            return { ...reference, uri: this.registry.revisionUri(state, address.route) };
          });
        }
      }
      return result;
    };
    try {
      const bound = await this.bind({ ...args, intent: 'text' }, true);
      args = bound.args;
      if (isEbook(args.format) && args.page !== undefined) fail('PAGE_TEXT_UNAVAILABLE', 'Ebooks use reading order and line windows, without fixed physical pages. Omit page and continue with offset/limit.');
      if (args.page !== undefined && args.format !== 'pdf' && !isPresentation(args.format)) fail('PAGE_TEXT_UNAVAILABLE', 'This native format has no reliable physical page text mapping; use view=image with page.');
      let state = bound.state;
      let route = args.resourceUri ? parseResourceUri(args.resourceUri).route : args.page === undefined ? 'reading.txt'
        : `${args.format === 'pdf' ? 'pages' : 'slides'}/${positive(args.page, 'page')}/reading.txt`;
      if (isWord(args.format)) return this.word.read(bound, route, makeResult,
        windowed ? { offset, limit, maxBytes: this.config.maxOutputBytes } : undefined);
      if (args.format === 'pdf') return this.pdf.read(bound, route, makeResult,
        windowed ? { offset, limit, maxBytes: this.config.maxOutputBytes } : undefined);
      const slidePage = slideReadingIndex(state.format, route);
      const workbook = isWorkbook(state.format);
      const detail = workbook && workbookDetailRoute.test(route);
      const worksheet = workbook && (workbookReadingRoute.test(route) || workbookSelectionSidecarRoute.test(route));
      const recalculate = state.format === 'xlsx' && route.startsWith(RECALCULATED_WORKBOOK) && workbookRoute(route);
      if (detail) state = await ensureWorkbookDetail(this, bound, route, args.signal);
      if (recalculate && !state.resources[route]) state = await recalculateResourceWorkbook(this, { ...bound, state }, args.signal, route);
      if (workbook && !args.resourceUri && args.selection?.sheet) {
        ({ state, route } = await ensureWorkbookSelection(this, bound, args.selection, args.signal));
      } else if (worksheet && !state.resources[route]) {
        ({ state, route } = await ensureWorkbookSelection(this, { ...bound, state }, route, args.signal));
      }
      if (!state.resources[route] && !detail) {
        state = slidePage === undefined ? await this.ensureUnit({ ...bound, state }, args.signal) : await this.ensureSlide(bound, slidePage, args.signal);
      }
      const presentation = isPresentation(state.format);
      const resource = route === 'reading.txt' && !isEbook(state.format) && !isWorkbook(state.format) && !presentation
        ? { ...state.journal, selection: label(state.format, undefined, state.recipe.selection) }
        : state.resources[route] ?? (detail ? await workbookDetail(this, state, route, args.signal) : undefined);
      if (!resource) fail('RESOURCE_NOT_FOUND', 'The resource has not been registered for this revision.');
      if (resource.type === 'image') fail('RESOURCE_TYPE_MISMATCH', 'This resource is not a text view.');
      if (route !== 'reading.txt' || presentation) this.registry.verify(resource);
      const revision = route === 'reading.txt' && isWorkbook(state.format) ? state.journal.digest : resource.digest;
      const cursor = this.cursor(state, route, revision, args.cursor);
      const text = await this.materializeEbookText(state, asText(resource), false, windowed ? { offset, limit, maxBytes: this.config.maxOutputBytes } : undefined, args.signal);
      return makeResult(state, route, text, cursor);
    } catch (error) {
      if (cursorSupplied(args.cursor) && error instanceof DocumentError && error.reason !== 'alias-not-registered'
        && ['DOCUMENT_RESOURCE_NOT_FOUND', 'DOCUMENT_PAGE_OUT_OF_RANGE'].includes(error.code)) {
        const name = basename((args.source.embedding?.root.sourcePath ?? args.source.path).replaceAll('\\', '/'));
        fail('RESOURCE_SOURCE_CHANGED', foreignCursorMessage(name), { retryClass: 'changed-request' });
      }
      throw error;
    }
  }
  async materializeEbookText(state: ResourceState, resource: TextResource, raw: boolean, window?: { offset: number; limit: number; maxBytes?: number }, signal?: AbortSignal): Promise<TextResource> {
    return materializeReadingText(this, state, resource, raw, window, signal);
  }
  window(
    state: ResourceState,
    route: string,
    resource: TextResource,
    offset: number,
    limit: number,
    cursor: string,
  ): WindowCandidate {
    return windowCandidate(this, state, route, resource, offset, limit, cursor);
  }
  async render(args: ServiceArgs): Promise<ResourceRenderResult> {
    const result = await this.renderImageResource(args);
    const revisionRoot = result.source.revisionRoot;
    if (revisionRoot && args.resourceUri && parseResourceUri(args.resourceUri).revision) {
      result.resourceUri = revisionRoot + parseResourceUri(result.resourceUri).route;
    }
    const sourceType = result.mimeType ?? 'image/png';
    const accepted = args.imageLimits?.mediaTypes;
    const target = args.imageOutput === 'attachment' ? attachmentMediaType(sourceType, accepted) : 'image/png';
    if (!target) throw new DocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'The attachment service accepts no supported image format.');
    if (target === sourceType) {
      if (args.imageOutput === 'attachment' || result.mimeType !== 'image/png' || result.evidenceKind !== 'embedded-asset') return result;
      const info = inspectOriginalImage(result.image, this.config, 'image/png');
      if (!info) fail('WORKER_PROTOCOL', 'Stored PNG has an invalid container.');
      if (info.frames === 1 && info.defaultIsFirstFrame === undefined && (info.orientation ?? 1) === 1) return result;
    }
    const encoded = await this.service.encodeAttachmentImage(result.image, target, args.signal);
    return { ...result, image: encoded.image, width: encoded.width, height: encoded.height, mimeType: target };
  }
  private async renderImageResource(args: ServiceArgs): Promise<ResourceRenderResult> {
    const originalSource = args.source;
    const bound = await this.bind({ ...args, intent: 'image' });
    args = bound.args;
    if (isWord(args.format)) return this.word.render(bound, args.resourceUri ? parseResourceUri(args.resourceUri).route : undefined);
    let state = bound.state; let recipe: ImageResource | undefined, route: string | undefined;
    if (args.resourceUri) {
      route = parseResourceUri(args.resourceUri).route;
      if (!state.workbook && isWorkbook(state.format) && route.startsWith('sheets/') && !state.resources[storedImageRoute(state.resources, route)]) {
        state = await ensureWorkbookInventory(this, bound, args.signal);
      }
      if (!state.resources[storedImageRoute(state.resources, route)] && isImageResourceRoute(route) && !pageImageIndex(state.format, route)
        && (isPresentation(state.format) || isEbook(state.format))) {
        const slide = slideReadingIndex(state.format, route);
        state = slide === undefined ? await this.ensureUnit(bound, args.signal) : await this.ensureSlide(bound, slide, args.signal);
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
      if (!recipe || recipe.type !== 'image') fail('RESOURCE_TYPE_MISMATCH', 'This resource is not an image.');
      this.registry.verify(recipe);
      if (isWorkbook(state.format) && (recipe.selectionArgs?.range || recipe.metadata?.selection?.range
        || recipe.metadata?.pageKind === 'worksheet-range')) {
        if (!this.config.enableWorksheetRangeImages) throw new DocumentError('DOCUMENT_BACKEND_UNAVAILABLE',
          'Worksheet range images are disabled.', { reason: 'worksheet-render-unavailable' });
        if (recipe.artifact && recipe.metadata?.worksheetRenderPreparation?.schema !== WORKSHEET_REVEAL_SCHEMA) {
          const selection = recipe.selectionArgs ?? recipe.metadata?.selection;
          if (!selection?.sheet || !selection.range) fail('RESOURCE_EXPIRED', 'Select the original worksheet and range to render this image again.');
          return this.render({ ...args, resourceUri: undefined, source: bound.source, selection });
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
            const snapshot = await this.service.snapshot(originalSource, state.format, signal);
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
          representation: 'page-image-v4',
          alerts: originalType ? [] : imageAlerts(sourceRecipe.metadata),
        };
      }
      if (recipe.artifact) {
        const image = await readRegisteredImage(this.registry, state, recipe.artifact, recipe.imageHash, args.signal);
        const metadata = recipe.metadata;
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
          representation: 'page-image-v4',
          alerts: imageAlerts(metadata),
        };
      }
    }
    if (isEbook(args.format)) fail('PAGE_TEXT_UNAVAILABLE', 'Ebooks have no fixed physical page numbers. Read an embedded image URI returned by the reading view.');
    const imageSelection = recipe?.selectionArgs ?? args.selection;
    const rendered = await this.service.render({ ...bound.args, page: recipe?.page ?? args.page, crop: recipe?.crop, selection: imageSelection?.sheet || imageSelection?.range ? imageSelection : undefined, imageLimits: undefined });
    const base = rendered.selection?.range ? `sheets/s${rendered.sourceWorksheetOrder ?? 1}/ranges/${worksheetRangeSegment(rendered.selection.range)}`
      : `${isPresentation(state.format) ? 'slides' : 'pages'}/${rendered.page}`;
    if (recipe && !recipe.artifact && (imageSelection?.range && route !== storedImageRoute(state.resources, `${base}/${IMAGE_RESOURCE_LEAF}`)
      || recipe.page !== undefined && rendered.page !== recipe.page)) {
      fail('PAGE_MAPPING_UNAVAILABLE', 'The image does not match the source location selected by its route.');
    }
    if (recipe?.expectedPageCount !== undefined && (rendered.page !== recipe.page || rendered.pageCount !== recipe.expectedPageCount)) fail('PAGE_MAPPING_UNAVAILABLE', 'PDFium page numbering does not match the frozen native-text page index.');
    if (recipe?.renderFingerprint && rendered.renderFingerprint !== recipe.renderFingerprint) fail('RESOURCE_EXPIRED', 'The renderer changed before this image was materialized; read the source page again.');
    const { image, ...metadata } = rendered;
    const imageHash = hash(image);
    const renderIdentity = hash(jsonBytes({ fingerprint: rendered.renderFingerprint ?? rendered.renderId, generation: rendered.generation, width: rendered.width, height: rendered.height }));
    const artifact = await this.registry.putBytes(state, image, 'png');
    state = await this.registry.locked(state.mount, current => {
      if (!route) {
        route = `${base}/${IMAGE_RESOURCE_LEAF}`;
        for (let revision = 2; current.resources[route]; revision++) {
          const existing = current.resources[route] as ImageResource;
          if (!existing.artifact) break;
          if (existing.imageHash === imageHash && existing.renderIdentity === renderIdentity) break;
          route = `${base}/renders/${revision}/${IMAGE_RESOURCE_LEAF}`;
        }
      }
      const previous = current.resources[route!] as ImageResource | undefined;
      if (previous?.expectedPageCount !== undefined && (rendered.page !== previous.page || rendered.pageCount !== previous.expectedPageCount)) fail('PAGE_MAPPING_UNAVAILABLE', 'PDFium page numbering does not match the frozen native-text page index.');
      if (previous?.imageHash && previous.imageHash !== imageHash) fail('RESOURCE_REPRODUCTION_MISMATCH', 'The image could not be reproduced exactly.');
      const imageResource: ImageResource = { ...(previous ?? { type: 'image', page: rendered.page, selection: label(state.format, rendered.page, rendered.selection) }), renderFingerprint: rendered.renderFingerprint, artifact, imageHash, renderIdentity, metadata };
      delete imageResource.digest;
      current.resources[route!] = { ...imageResource, digest: resourceDigest(imageResource) };
      return current;
    }, args.signal);
    return {
      ...rendered,
      label: imageLabel(state.format, rendered, recipe),
      evidenceKind: recipe?.evidenceKind ?? 'rendered-page',
      resourceUri: this.registry.uri(state.mount, args.resourceUri ? parseResourceUri(args.resourceUri).route : route!),
      source: this.sourceDto(state),
      mount: state.mount,
      selectionLabel: state.resources[route!]!.selection,
      representation: 'page-image-v4',
      alerts: imageAlerts(rendered),
    };
  }
  async export(args: ServiceArgs): Promise<PreparedBundleExport> {
    return prepareBundleExport(this, args);
  }
  async portable(state: ResourceState, resource: TextResource, format: string, images?: readonly PortableImageAsset[], signal?: AbortSignal) {
    return portableResource(this, state, resource, format, images, signal);
  }
  async close() { await this.flights.close(); this.word.clear(); }
}
