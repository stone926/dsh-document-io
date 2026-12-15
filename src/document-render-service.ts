import { rm } from 'node:fs/promises';
import { isOpenPages, resolvePages, type PageSelection } from './view/pages.js';
import type { DocumentConfig, Source, SourceSnapshot, ServiceArgs, ParseMetadata, DerivedArtifact, RenderResult, RenderBatchResult, PageRenderResult } from './service-types.js';
import { officeFingerprint as fingerprint } from './office/office-host.js';
import { assertOfficeFileSource } from './office/host-office-files.js';
import { cachedArtifact, readArtifact } from './cache.js';
import { DocumentError, aborted, assertWorkerProtocol as protocol } from './errors.js';
import { validateResult } from './validate-result.js';
import { prepareWorksheetRaster } from './xlsx/worksheet-range-input.js';
import { WORKSHEET_REVEAL_SCHEMA } from './xlsx/worksheet-reveal.js';
import { sourceSlideMap, slideMappingError } from './office/office-slide-map.js';
import { paintOfficeSlide, paintOfficeSlides } from './office/office-slide-renderer.js';
import { normalizeSelection } from './selection.js';
import { isDocumentFormat, isEbook, isPresentation, isWorkbook, type PresentationFormat } from './document-formats.js';
import { DEFAULT_HOST_MAX_READ_IMAGES } from './config.js';
import { PDF_PHYSICAL_MAX_DIMENSION } from './pdf/pdf-native-policy.js';
import type { DocumentService } from './document-service.js';

const PDF_HEADER = Buffer.from('%PDF-');
const LEGACY_OFFICE_FORMATS = new Set(['doc', 'xls', 'ppt']);

export function renderedImage(value: DerivedArtifact, pageRequired: true): PageRenderResult;
export function renderedImage(value: DerivedArtifact, pageRequired: false): RenderResult;
export function renderedImage(value: DerivedArtifact, pageRequired: boolean): RenderResult {
  const meta = value.metadata;
  protocol(typeof meta.width === 'number' && Number.isSafeInteger(meta.width) && meta.width > 0 && typeof meta.height === 'number' && Number.isSafeInteger(meta.height) && meta.height > 0);
  const result: RenderResult = { ...meta, page: typeof meta.page === 'number' ? meta.page : undefined, pageCount: typeof meta.pageCount === 'number' ? meta.pageCount : undefined,
    pageKind: typeof meta.pageKind === 'string' ? meta.pageKind : undefined, width: meta.width, height: meta.height, renderId: meta.derivedId, image: Buffer.from(cachedArtifact(value, 'page.png')) };
  if (pageRequired) protocol(typeof result.pageCount === 'number' && typeof result.page === 'number' && typeof result.renderer === 'string' && typeof result.renderFingerprint === 'string');
  return result;
}

export function pageImageConfig(config: DocumentConfig, { dpi, imageLimits, maxImages, maxTotalImageBytes, modelRead }: ServiceArgs) {
  const capped = (value: number, limit?: number) => typeof limit === 'number' && Number.isFinite(limit) ? Math.min(value, limit) : value;
  const hostImages = imageLimits?.maxImagesPerMessage ?? DEFAULT_HOST_MAX_READ_IMAGES;
  const baseMaxImages = modelRead ? hostImages : (typeof maxImages === 'number' ? Math.min(config.maxDocumentPages, maxImages) : config.maxDocumentPages);
  const hostBytes = imageLimits?.maxMessageImageBytes ?? config.maxArtifactBytes;
  const baseMaxBytes = modelRead ? hostBytes : (typeof maxTotalImageBytes === 'number' ? Math.min(config.maxArtifactBytes, maxTotalImageBytes) : config.maxArtifactBytes);
  return { ...config, renderDpi: dpi ?? config.renderDpi,
    maxReadImages: capped(capped(baseMaxImages, maxImages), imageLimits?.maxImagesPerMessage),
    maxReadImageBytes: capped(capped(baseMaxBytes, maxTotalImageBytes), imageLimits?.maxMessageImageBytes),
    maxImageBytes: capped(capped(config.maxImageBytes, imageLimits?.maxImageBytes), imageLimits?.maxMessageImageBytes),
    maxImagePixels: capped(config.maxImagePixels, imageLimits?.maxImagePixels),
    maxImageDimension: capped(PDF_PHYSICAL_MAX_DIMENSION, imageLimits?.maxImageDimension) };
}

function officeImageWarnings(format: string, missingFonts: string[], operation: string) {
  const missingSummary = missingFonts.length
    ? `${missingFonts.slice(0, 12).join(', ')}${missingFonts.length > 12 ? ` (+${missingFonts.length - 12} more)` : ''}` : '';
  return [
    ...(missingSummary ? [`${operation} reports missing fonts (${missingSummary}); layout may differ.`] : []),
    ...(LEGACY_OFFICE_FORMATS.has(format) ? ['Binary Office font coverage is unknown, including when missingFonts is empty.'] : []),
    ...(isWorkbook(format) ? ['Print/export view may omit non-printing cells. Formula rendering is engine-loaded and may differ from saved cached values. Cell/sheet-to-page mapping is unavailable.'] : []),
  ];
}

function canDirectRenderSlides(sourceSlides: boolean, crop: ServiceArgs['crop'], dpi: number): boolean {
  return sourceSlides && !crop && Number.isSafeInteger(dpi) && dpi >= 24 && dpi <= 600;
}

function isDirectSlideFallbackError(error: unknown): boolean {
  return error instanceof DocumentError && (
    error.code === 'DOCUMENT_BACKEND_UNAVAILABLE'
    || error.code === 'DOCUMENT_UNSUPPORTED_FORMAT'
    || error.reason === 'output-too-large'
  );
}

async function convertOfficeToRenderedPdf(
  service: DocumentService,
  source: Source,
  format: string,
  signal: AbortSignal,
  sourceSlides: boolean,
) {
  const pdf = await service.officePdf.convert({ source, format, signal, sourceSlides });
  const slides = sourceSlides ? sourceSlideMap(pdf.inspection, format) : undefined;
  aborted(signal);
  if (!(pdf.pdf instanceof Uint8Array) || pdf.pdf.length > service.config.maxArtifactBytes) {
    throw new DocumentError('DOCUMENT_TOO_LARGE', 'Converted PDF exceeds the artifact limit.', { stage: 'export-pdf' });
  }
  if (!Buffer.from(pdf.pdf).subarray(0, 5).equals(PDF_HEADER)) {
    throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Office provider returned invalid PDF bytes.', { stage: 'export-pdf', reason: 'invalid-output' });
  }
  const renderedSource: Source = {
    ...source,
    stat: async (activeSignal?: AbortSignal) => {
      const current = await source.stat(activeSignal);
      return current && { ...current, size: pdf.pdf.length };
    },
    open: async function* (activeSignal?: AbortSignal) { aborted(activeSignal); yield pdf.pdf; },
  };
  return { pdf, slides, renderedSource };
}

function decorateOfficeRenderedPage<T extends RenderResult>(
  rendered: T,
  format: string,
  sourceVersion: string | undefined,
  pdf: Awaited<ReturnType<DocumentService['officePdf']['convert']>>,
  slides: ReturnType<typeof sourceSlideMap> | undefined,
  dpi: number,
  warnings: string[],
): T {
  return {
    ...rendered,
    sourceFormat: format,
    sourceVersion,
    renderer: `${pdf.backend} + ${rendered.renderer}`,
    generation: pdf.generation,
    backend: pdf.backend,
    dpi,
    missingFonts: [...(pdf.missingFonts ?? [])],
    pageKind: slides ? 'slide' : isWorkbook(format) ? 'printed-page' : 'rendered-page',
    mapping: slides ? 'source-order-and-export-count-verified' : isWorkbook(format) ? 'unavailable' : 'rendered-pages',
    ...(slides && rendered.page !== undefined ? { sourceSlideHidden: slides.hidden.includes(rendered.page) } : {}),
    ...(pdf.inspection?.docFieldVisibilityPreparation ? { docFieldVisibilityPreparation: pdf.inspection.docFieldVisibilityPreparation } : {}),
    warnings,
  };
}

async function renderOfficeSlide(service: DocumentService, args: ServiceArgs, format: PresentationFormat, signal: AbortSignal): Promise<PageRenderResult> {
  const { source, page } = args;
  const config = pageImageConfig(service.config, args);
  const limits = { dpi: config.renderDpi, maxPixels: config.maxImagePixels,
    maxDimension: config.maxImageDimension, maxBytes: config.maxImageBytes };
  const binding = await service.officeHost.bind('renderImages', signal);
  const snapshot = await service.snapshot(source, format, signal);
  const renderFingerprint = fingerprint(['office-direct-slide-1', binding.fingerprint, limits]);
  const key = fingerprint({ purpose: renderFingerprint, security: service.securityIdentity(source), source: snapshot.hash, format, page });
  let owned = false;
  try {
    const value = await service.flights.run(key, async sharedSignal => {
      owned = true;
      try {
        const hit = await service.cache.get(key, ['page.png']);
        if (hit) return hit;
        const painted = await paintOfficeSlide({ host: service.officeHost, binding, snapshot, format, page,
          ...limits, maxInputBytes: config.maxInputBytes, signal: sharedSignal,
          validate: (bytes, extension, active, sourceSlides) => service.inspectOfficeBytes(bytes, extension, active, sourceSlides) });
        const metadata: ParseMetadata = { derivedId: key, renderFingerprint, renderer: 'dsh-office-kit-slide',
          backend: 'dsh-office-kit', generation: binding.generation, format, sourceFormat: format, sourceVersion: snapshot.version,
          page: painted.page, pageCount: painted.count, pageKind: 'slide', mapping: 'source-order-and-render-count-verified',
          sourceSlideHidden: painted.hidden, width: painted.width, height: painted.height, dpi: limits.dpi,
          missingFonts: painted.missingFonts,
          warnings: [...painted.warnings, ...officeImageWarnings(format, painted.missingFonts, 'Office slide renderer')] };
        const artifacts = { 'page.png': painted.image };
        await service.cache.put(key, metadata, artifacts);
        return { metadata, artifacts };
      } finally { if (!service.officeWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true }); }
    }, signal);
    await assertOfficeFileSource(source, snapshot.version, 'rasterize', signal);
    await service.officeHost.assertCurrent(binding, signal);
    return renderedImage(value, true);
  } finally {
    if (!owned && !service.officeWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
  }
}

export async function renderOffice(service: DocumentService, args: ServiceArgs): Promise<PageRenderResult> {
  const { source, format, page } = args;
  if (isEbook(format)) throw new DocumentError('DOCUMENT_UNSUPPORTED_FORMAT', 'Ebooks provide structural text reading; fixed page image rendering is unavailable.');
  if (!isDocumentFormat(format)) throw new DocumentError('DOCUMENT_UNSUPPORTED_FORMAT', 'Unsupported Office format.');
  if (page !== undefined && (!Number.isSafeInteger(page) || page < 1)) throw new DocumentError('DOCUMENT_PAGE_OUT_OF_RANGE', 'page must be a positive integer.');
  if (isWorkbook(format) && page === undefined) throw new DocumentError('DOCUMENT_PAGE_REQUIRED', 'Workbook images require an explicit printed page; sheet order is not printed page order.', { reason: 'selector-required', stage: 'export-pdf' });
  const signal = service.combinedSignal(args.signal);
  await service.ready;
  const sourceVersion = service.routedSnapshot(source)?.version ?? source.version;
  const sourceSlides = isPresentation(format);
  const dpi = args.dpi ?? service.config.renderDpi;
  if (canDirectRenderSlides(sourceSlides, args.crop, dpi)) {
    try { return await renderOfficeSlide(service, args, format as PresentationFormat, signal); }
    catch (error) {
      if (!isDirectSlideFallbackError(error)) throw error;
    }
  }
  const { pdf, slides, renderedSource } = await convertOfficeToRenderedPdf(service, source, format, signal, sourceSlides);
  const rendered = await service.derive('render_page', { ...args, source: renderedSource, format: 'pdf', signal, expectedPageCount: slides?.count,
    derivation: { format, provider: pdf.backend, cacheKey: pdf.cacheKey, generation: pdf.generation, fingerprint: pdf.fingerprint } });
  await assertOfficeFileSource(source, sourceVersion, 'rasterize', signal);
  const warnings = [...(rendered.warnings ?? []), ...(pdf.inspection?.warnings ?? []),
    ...officeImageWarnings(format, pdf.missingFonts ?? [], 'Office export')];
  return decorateOfficeRenderedPage(rendered, format, sourceVersion, pdf, slides, dpi, warnings);
}

export async function renderPdfPages(service: DocumentService, args: ServiceArgs & { pages: PageSelection }): Promise<RenderBatchResult> {
  const { source, pages: requestedPages } = args;
  const signal = service.combinedSignal(args.signal);
  await service.ready;
  const jobConfig = pageImageConfig(service.config, args);
  const maxImages = jobConfig.maxReadImages;
  const maxTotalBytes = jobConfig.maxReadImageBytes;
  const snapshot = await service.snapshot(source, 'pdf', signal);
  let owned = false;
  try {
    const semanticOptions = {
      renderDpi: jobConfig.renderDpi,
      maxImageBytes: jobConfig.maxImageBytes,
      maxImagePixels: jobConfig.maxImagePixels,
      maxImageDimension: jobConfig.maxImageDimension,
    };
    const health = await service.rendererWorker.request(
      'health',
      { config: jobConfig, format: 'pdf', backend: 'rasterize' },
      { signal, timeoutMs: service.config.totalTimeoutMs },
    );
    const backendFingerprint = health.renderFingerprint;
    if (typeof backendFingerprint !== 'string' || !backendFingerprint) {
      throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Worker did not report a backend fingerprint.');
    }
    const pageCacheKey = (page: number) => fingerprint({
      protocol: 2,
      security: service.securityIdentity(source),
      source: snapshot.hash,
      op: 'render_page',
      format: 'pdf',
      page,
      options: semanticOptions,
      ...(args.expectedPageCount !== undefined && { expectedPageCount: args.expectedPageCount }),
      ...(args.derivation ? { derivation: args.derivation } : {}),
      backendFingerprint,
    });
    const cachedByPage = new Map<number, PageRenderResult>();
    let pagesToRender: PageSelection = requestedPages;
    if (Array.isArray(requestedPages)) {
      if (requestedPages.length > maxImages) {
        throw new DocumentError('DOCUMENT_TOO_LARGE',
          `Selected ${requestedPages.length} pages, exceeding the ${maxImages}-image limit per read. Specify fewer pages.`,
          { stage: 'rasterize', reason: 'output-too-large' });
      }
      const missing: number[] = [];
      for (const page of requestedPages) {
        const hit = await service.cache.get(pageCacheKey(page), ['page.png']);
        aborted(signal);
        if (hit) cachedByPage.set(page, renderedImage(hit, true));
        else missing.push(page);
      }
      pagesToRender = missing;
    }
    if (isOpenPages(pagesToRender) || pagesToRender.length > 0) {
      const batchKey = fingerprint({
        protocol: 2,
        security: service.securityIdentity(source),
        source: snapshot.hash,
        op: 'render_pages',
        pages: pagesToRender,
        options: semanticOptions,
        maxImages,
        maxTotalBytes,
        ...(args.expectedPageCount !== undefined && { expectedPageCount: args.expectedPageCount }),
        ...(args.derivation ? { derivation: args.derivation } : {}),
        backendFingerprint,
      });
      const pending = service.flights.run(batchKey, async sharedSignal => {
        owned = true;
        try {
          const timeoutMs = service.config.totalTimeoutMs;
          const result = await service.rendererWorker.request('render_pages', {
            source: snapshot.file,
            outputDir: snapshot.outputDir,
            format: 'pdf',
            pages: pagesToRender,
            maxImages,
            maxTotalBytes,
            config: jobConfig,
            renderFingerprint: backendFingerprint,
            expectedPageCount: args.expectedPageCount,
          }, { signal: sharedSignal, timeoutMs });
          aborted(sharedSignal);
          if (result.renderFingerprint !== backendFingerprint) {
            throw new DocumentError('DOCUMENT_BACKEND_CHANGED', 'Document backend changed during processing; read the source again.', { retryable: true });
          }
          protocol(result.sourceSha256 === snapshot.hash);
          if (args.expectedPageCount !== undefined && result.pageCount !== args.expectedPageCount) throw slideMappingError();
          const entries = result.renderedPages;
          protocol(Array.isArray(entries) && entries.length >= 1);
          const artifacts: Record<string, Buffer> = {};
          let renderedBytes = 0;
          for (const entry of entries) {
            const png = await readArtifact(snapshot.outputDir!, entry.artifact, jobConfig.maxImageBytes);
            renderedBytes += png.byteLength;
            if (renderedBytes > maxTotalBytes) {
              throw new DocumentError('DOCUMENT_TOO_LARGE',
                `Rendered pages exceed the ${maxTotalBytes}-byte total image budget; select fewer pages or lower dpi.`,
                { stage: 'rasterize', reason: 'output-too-large' });
            }
            artifacts[entry.artifact] = png;
          }
          const expected = resolvePages(pagesToRender, result.pageCount ?? undefined, maxImages, 'render');
          validateResult('render_pages', result, artifacts, jobConfig, 'pdf', undefined, expected);
          const built: PageRenderResult[] = [];
          for (const entry of entries) {
            const png = artifacts[entry.artifact]!;
            const key = pageCacheKey(entry.page);
            const pageMeta: ParseMetadata = {
              derivedId: key,
              sourceFormat: 'pdf',
              sourceVersion: snapshot.version,
              sourceSha256: snapshot.hash,
              page: entry.page,
              pageCount: result.pageCount,
              width: entry.width,
              height: entry.height,
              dpi: jobConfig.renderDpi,
              crop: entry.crop ?? null,
              renderer: result.renderer,
              renderFingerprint: result.renderFingerprint,
              pageKind: 'physical-page',
              warnings: entry.warnings,
            };
            await service.cache.put(key, pageMeta, { 'page.png': png });
            built.push(renderedImage({ metadata: pageMeta, artifacts: { 'page.png': png } }, true));
          }
          return built;
        } finally {
          if (!service.rendererWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
        }
      }, signal);
      pending.catch(() => {});
      if (!owned) await rm(snapshot.directory, { recursive: true, force: true });
      const fresh = await pending;
      for (const item of fresh) cachedByPage.set(item.page, item);
    }
    aborted(signal);
    const current = await source.stat(signal);
    if (!current || current.version !== snapshot.version) {
      throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Source changed during PDF rendering; read it again.', { retryable: true });
    }
    const ordered = Array.isArray(requestedPages)
      ? requestedPages.map(page => cachedByPage.get(page)!)
      : [...cachedByPage.values()].sort((a, b) => a.page - b.page);
    protocol(ordered.length > 0 && ordered.every(Boolean));
    const totalBytes = ordered.reduce((sum, item) => sum + item.image.byteLength, 0);
    if (totalBytes > maxTotalBytes) {
      throw new DocumentError('DOCUMENT_TOO_LARGE',
        `Rendered pages exceed the ${maxTotalBytes}-byte total image budget; select fewer pages or lower dpi.`,
        { stage: 'rasterize', reason: 'output-too-large' });
    }
    const warnings = [...new Set(ordered.flatMap(item => item.warnings ?? []))];
    return {
      items: ordered,
      pageCount: ordered[0]!.pageCount,
      dpi: jobConfig.renderDpi,
      warnings,
    };
  } finally {
    if (!owned && !service.rendererWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
  }
}

async function renderOfficeSlides(service: DocumentService, args: ServiceArgs & { pages: PageSelection }, format: PresentationFormat, signal: AbortSignal): Promise<RenderBatchResult> {
  const { source, pages } = args;
  const config = pageImageConfig(service.config, args);
  const limits = {
    dpi: config.renderDpi,
    maxImages: config.maxReadImages,
    maxSingleBytes: config.maxImageBytes,
    maxTotalBytes: config.maxReadImageBytes,
    maxPixels: config.maxImagePixels,
    maxDimension: config.maxImageDimension,
  };
  const binding = await service.officeHost.bind('renderImages', signal);
  const snapshot = await service.snapshot(source, format, signal);
  const renderFingerprint = fingerprint(['office-direct-slide-1', binding.fingerprint, {
    dpi: limits.dpi,
    maxPixels: limits.maxPixels,
    maxDimension: limits.maxDimension,
    maxBytes: limits.maxSingleBytes,
  }]);
  const pageKey = (page: number) => fingerprint({ purpose: renderFingerprint, security: service.securityIdentity(source), source: snapshot.hash, format, page });
  const cached = new Map<number, PageRenderResult>();
  let missing: PageSelection = pages;
  if (Array.isArray(pages)) {
    if (pages.length > limits.maxImages) {
      await rm(snapshot.directory, { recursive: true, force: true });
      throw new DocumentError('DOCUMENT_TOO_LARGE',
        `Selected ${pages.length} slides, exceeding the ${limits.maxImages}-image limit per read. Specify fewer pages.`,
        { stage: 'rasterize', reason: 'output-too-large' });
    }
    const uncached: number[] = [];
    for (const page of pages) {
      const hit = await service.cache.get(pageKey(page), ['page.png']);
      aborted(signal);
      if (hit) cached.set(page, renderedImage(hit, true));
      else uncached.push(page);
    }
    missing = uncached;
  }
  let owned = false;
  try {
    if (isOpenPages(missing) || missing.length > 0) {
      const flightKey = fingerprint({ purpose: renderFingerprint, security: service.securityIdentity(source), source: snapshot.hash, format, missing, maxImages: limits.maxImages, maxTotalBytes: limits.maxTotalBytes });
      const painted = await service.flights.run(flightKey, async sharedSignal => {
        owned = true;
        try {
          const batch = await paintOfficeSlides({
            host: service.officeHost,
            binding,
            snapshot,
            format,
            pages: missing,
            ...limits,
            maxInputBytes: config.maxInputBytes,
            signal: sharedSignal,
            validate: (bytes, extension, active, sourceSlides) => service.inspectOfficeBytes(bytes, extension, active, sourceSlides),
          });
          const items: PageRenderResult[] = [];
          for (const slide of batch.slides) {
            const key = pageKey(slide.page);
            const metadata: ParseMetadata = {
              derivedId: key,
              renderFingerprint,
              renderer: 'dsh-office-kit-slide',
              backend: 'dsh-office-kit',
              generation: binding.generation,
              format,
              sourceFormat: format,
              sourceVersion: snapshot.version,
              page: slide.page,
              pageCount: batch.count,
              pageKind: 'slide',
              mapping: 'source-order-and-render-count-verified',
              sourceSlideHidden: slide.hidden,
              width: slide.width,
              height: slide.height,
              dpi: batch.dpi,
              missingFonts: batch.missingFonts,
              warnings: [...batch.warnings, ...officeImageWarnings(format, batch.missingFonts, 'Office slide renderer')],
            };
            await service.cache.put(key, metadata, { 'page.png': slide.image });
            items.push(renderedImage({ metadata, artifacts: { 'page.png': slide.image } }, true));
          }
          return items;
        } finally {
          if (!service.officeWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
        }
      }, signal);
      for (const item of painted) cached.set(item.page, item);
    }
    await assertOfficeFileSource(source, snapshot.version, 'rasterize', signal);
    await service.officeHost.assertCurrent(binding, signal);
    const ordered = Array.isArray(pages)
      ? pages.map(page => cached.get(page)!)
      : [...cached.values()].sort((a, b) => a.page - b.page);
    protocol(ordered.length > 0 && ordered.every(Boolean));
    const totalBytes = ordered.reduce((sum, item) => sum + item.image.byteLength, 0);
    if (totalBytes > limits.maxTotalBytes) {
      throw new DocumentError('DOCUMENT_TOO_LARGE',
        `Rendered slides exceed the ${limits.maxTotalBytes}-byte total image budget; select fewer pages or lower dpi.`,
        { stage: 'rasterize', reason: 'output-too-large' });
    }
    const missingFonts = [...new Set(ordered.flatMap(item => item.missingFonts ?? []))];
    const warnings = [...new Set(ordered.flatMap(item => item.warnings ?? []))];
    return {
      items: ordered,
      pageCount: ordered[0]!.pageCount,
      dpi: limits.dpi,
      missingFonts,
      warnings,
    };
  } finally {
    if (!owned && !service.officeWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
  }
}

export async function renderOfficePages(service: DocumentService, args: ServiceArgs & { pages: PageSelection }): Promise<RenderBatchResult> {
  const { source, format, pages } = args;
  if (isEbook(format)) throw new DocumentError('DOCUMENT_UNSUPPORTED_FORMAT', 'Ebooks provide structural text reading; fixed page image rendering is unavailable.');
  if (!isDocumentFormat(format)) throw new DocumentError('DOCUMENT_UNSUPPORTED_FORMAT', 'Unsupported Office format.');
  const signal = service.combinedSignal(args.signal);
  await service.ready;
  const sourceVersion = service.routedSnapshot(source)?.version ?? source.version;
  const sourceSlides = isPresentation(format);
  const dpi = args.dpi ?? service.config.renderDpi;
  if (canDirectRenderSlides(sourceSlides, args.crop, dpi)) {
    try {
      return await renderOfficeSlides(service, args, format as PresentationFormat, signal);
    } catch (error) {
      if (!isDirectSlideFallbackError(error)) throw error;
    }
  }
  const { pdf, slides, renderedSource } = await convertOfficeToRenderedPdf(service, source, format, signal, sourceSlides);
  const batch = await service.renderPdfPages({
    ...args,
    source: renderedSource,
    format: 'pdf',
    pages,
    signal,
    expectedPageCount: slides?.count,
    derivation: { format, provider: pdf.backend, cacheKey: pdf.cacheKey, generation: pdf.generation, fingerprint: pdf.fingerprint },
  });
  await assertOfficeFileSource(source, sourceVersion, 'rasterize', signal);
  const sharedWarnings = [...(pdf.inspection?.warnings ?? []), ...officeImageWarnings(format, pdf.missingFonts ?? [], 'Office export')];
  const items = batch.items.map(rendered => decorateOfficeRenderedPage(
    rendered,
    format,
    sourceVersion,
    pdf,
    slides,
    dpi,
    [...new Set([...(rendered.warnings ?? []), ...sharedWarnings])],
  ));
  return {
    items,
    pageCount: batch.pageCount,
    dpi,
    missingFonts: [...(pdf.missingFonts ?? [])],
    warnings: [...new Set([...(batch.warnings ?? []), ...sharedWarnings])],
  };
}

export async function renderWorksheetAreas(service: DocumentService, args: ServiceArgs): Promise<RenderBatchResult> {
  if (args.page !== undefined || args.pages !== undefined) {
    throw new DocumentError('INVALID_ARGS', 'pages and sheet/range are mutually exclusive', { reason: 'range-invalid' });
  }
  const selection = args.selection?.sheet || args.selection?.range
    ? normalizeSelection(args.format, args.selection, service.config)
    : undefined;
  const jobConfig = pageImageConfig(service.config, args);
  const signal = service.combinedSignal(args.signal);
  const snapshot = await service.snapshot(args.source, args.format, signal);
  let owned = false;
  try {
    const health = await service.rangeRenderer.health(signal);
    const key = fingerprint({
      protocol: 4,
      op: selection?.sheet ? WORKSHEET_REVEAL_SCHEMA : 'worksheet-areas-all-1',
      inputPolicy: 'source-content-1',
      security: service.securityIdentity(args.source),
      source: snapshot.hash,
      format: args.format,
      selection: selection ?? null,
      renderer: health.fingerprint,
      generation: health.generation,
      dpi: jobConfig.renderDpi,
      maxImages: jobConfig.maxReadImages,
      maxTotalBytes: jobConfig.maxReadImageBytes,
      maxImageBytes: jobConfig.maxImageBytes,
      maxImagePixels: jobConfig.maxImagePixels,
      maxImageDimension: jobConfig.maxImageDimension,
    });
    const pending = service.flights.run(key, async sharedSignal => {
      owned = true;
      try {
        const hit = await service.cache.get(key);
        aborted(sharedSignal);
        if (hit) return hit;
        let rasterSource: SourceSnapshot = snapshot;
        let prepMeta: Record<string, unknown> = {};
        let prepWarnings: string[] = [];
        if (selection?.sheet) {
          const prepared = await prepareWorksheetRaster(service, args.source, snapshot, args.format, { ...selection, sheet: selection.sheet }, sharedSignal);
          rasterSource = prepared.rasterSource;
          prepMeta = prepared.metadata;
          prepWarnings = prepared.warnings;
        } else if (args.format === 'xls') {
          const prepared = await service.prepareLegacySnapshot(snapshot, args.format, sharedSignal);
          rasterSource = prepared;
          prepWarnings = service.preparationWarnings(prepared.containerPreparation);
          if (prepared.containerPreparation) prepMeta = { containerPreparation: prepared.containerPreparation };
        }
        const rendered = await service.rangeRenderer.renderAreas(rasterSource, {
          ...(selection?.sheet !== undefined ? { sheet: selection.sheet } : {}),
          ...(selection?.range !== undefined ? { range: selection.range } : {}),
          expectedGeneration: health.generation,
          format: args.format,
          signal: sharedSignal,
          imageLimits: args.imageLimits,
          dpi: jobConfig.renderDpi,
          maxImages: jobConfig.maxReadImages,
          maxTotalBytes: jobConfig.maxReadImageBytes,
        });
        const artifacts: Record<string, Buffer> = {};
        const imageEntries = rendered.images.map((item, index) => {
          const name = `area-${index + 1}.png`;
          artifacts[name] = item.image;
          return { artifact: name, width: item.width, height: item.height, sheet: item.sheet, range: item.range, imageSha256: item.imageSha256 };
        });
        const metadata: ParseMetadata = {
          ...prepMeta,
          sourceSha256: snapshot.hash,
          sourceVersion: snapshot.version,
          sourceFormat: args.format,
          derivedId: key,
          generation: health.generation,
          renderer: rendered.renderer,
          renderFingerprint: rendered.renderFingerprint,
          representation: rendered.representation,
          pageKind: rendered.pageKind,
          pageCount: rendered.pageCount,
          dpi: rendered.dpi,
          missingFonts: rendered.missingFonts,
          imageEntries,
          warnings: [...new Set([...rendered.warnings, ...prepWarnings])],
        };
        aborted(sharedSignal);
        await service.cache.put(key, metadata, artifacts);
        return { metadata, artifacts };
      } finally {
        if (!service.officeWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
      }
    }, signal);
    pending.catch(() => {});
    if (!owned) await rm(snapshot.directory, { recursive: true, force: true });
    const result = await pending;
    aborted(signal);
    const current = await args.source.stat(signal);
    if (!current || current.version !== snapshot.version) {
      throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Source changed during worksheet rendering.', { retryable: true });
    }
    await service.rangeRenderer.assertGeneration(health.generation, signal);
    const meta = result.metadata;
    const entries = meta.imageEntries as { artifact: string; width: number; height: number; sheet: string; range: string; imageSha256: string }[] | undefined;
    protocol(Array.isArray(entries) && entries.length > 0);
    const items: RenderResult[] = entries.map(entry => ({
      ...meta,
      page: undefined,
      image: Buffer.from(cachedArtifact(result, entry.artifact)),
      width: entry.width,
      height: entry.height,
      dpi: typeof meta.dpi === 'number' ? meta.dpi : jobConfig.renderDpi,
      pageCount: typeof meta.pageCount === 'number' ? meta.pageCount : undefined,
      pageKind: 'worksheet-range',
      selection: { sheet: entry.sheet, ...(entry.range ? { range: entry.range } : {}) },
      missingFonts: Array.isArray(meta.missingFonts) ? [...(meta.missingFonts as string[])] : [],
    }));
    return {
      items,
      pageCount: typeof meta.pageCount === 'number' ? meta.pageCount : undefined,
      dpi: typeof meta.dpi === 'number' ? meta.dpi : jobConfig.renderDpi,
      missingFonts: Array.isArray(meta.missingFonts) ? [...(meta.missingFonts as string[])] : [],
      warnings: Array.isArray(meta.warnings) ? [...meta.warnings] : [],
    };
  } finally {
    if (!owned && !service.officeWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
  }
}

export async function renderRange(service: DocumentService, args: ServiceArgs): Promise<RenderResult> {
  if (args.page !== undefined) throw new DocumentError('INVALID_ARGS', 'page and sheet/range are mutually exclusive', { reason: 'range-invalid' });
  const selection = normalizeSelection(args.format, args.selection, service.config);
  if (!selection?.sheet || !selection.range) throw new DocumentError('INVALID_ARGS', 'worksheet images require both an exact sheet and a closed range', { reason: 'selector-required' });
  const sheet = selection.sheet;
  const signal = service.combinedSignal(args.signal);
  const snapshot = await service.snapshot(args.source, args.format, signal);
  let owned = false;
  try {
    const health = await service.rangeRenderer.health(signal);
    const key = fingerprint({ protocol: 3, op: WORKSHEET_REVEAL_SCHEMA, inputPolicy: 'source-content-1', security: service.securityIdentity(args.source), source: snapshot.hash, format: args.format,
      selection, renderer: health.fingerprint, generation: health.generation, dpi: args.dpi ?? service.config.renderDpi, imageLimits: args.imageLimits ?? {},
      maxImageBytes: service.config.maxImageBytes, maxImagePixels: service.config.maxImagePixels });
    const pending = service.flights.run(key, async sharedSignal => {
      owned = true;
      try {
        const hit = await service.cache.get(key, ['page.png']);
        aborted(sharedSignal);
        if (hit) return hit;
        const prepared = await prepareWorksheetRaster(service, args.source, snapshot, args.format, { ...selection, sheet }, sharedSignal);
        const rendered = await service.rangeRenderer.render(prepared.rasterSource, { ...selection, expectedGeneration: health.generation, format: args.format, signal: sharedSignal, imageLimits: args.imageLimits, dpi: args.dpi });
        const { image, ...metadata } = rendered;
        const value = { metadata: { ...metadata, ...prepared.metadata, sourceSha256: snapshot.hash, sourceVersion: snapshot.version, sourceFormat: args.format, derivedId: key,
          generation: health.generation, selection, warnings: [...new Set([...metadata.warnings, ...prepared.warnings])] }, artifacts: { 'page.png': image } };
        aborted(sharedSignal);
        await service.cache.put(key, value.metadata, value.artifacts);
        return value;
      } finally { if (!service.officeWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true }); }
    }, signal);
    pending.catch(() => {});
    if (!owned) await rm(snapshot.directory, { recursive: true, force: true });
    const result = await pending;
    aborted(signal);
    const current = await args.source.stat(signal);
    if (!current || current.version !== snapshot.version) throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Source changed during worksheet rendering.', { retryable: true });
    await service.rangeRenderer.assertGeneration(health.generation, signal);
    return renderedImage(result, false);
  } finally { if (!owned) await rm(snapshot.directory, { recursive: true, force: true }); }
}
