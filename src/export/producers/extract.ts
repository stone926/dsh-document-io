import { mediaContentTypes } from '../../image/media-containers.js';
import { extname } from 'node:path';
import type { DocumentResources } from '../../document-resources.js';
import type {
  BoundResource, BundleCoverage, ExportFile, PublishedResource, ResourceAlert, ResourceReference, ResourceState,
} from '../../resource-types.js';
import type { ServiceArgs, Source } from '../../service-types.js';
import type { WorkbookIR } from '../../grid-types.js';
import type { EbookDocument } from '../../ebook/ebook-parser.js';
import type { EbookImageManifest } from '../../ebook/ebook-images.js';
import type { PortableImageAsset } from '../../portable-export.js';
import { DocumentError } from '../../errors.js';
import { checkedExportBytes } from '../../export-options.js';
import { isEbook, isPresentation, isWord, isWorkbook } from '../../document-formats.js';
import { exportDelimited, isDelimitedSource } from '../../grid.js';
import { delimitedFormulaLegend, FORMULA_LEGEND_NOTE_CODE } from '../../formula-legend.js';
import { distinctLeafAlerts } from '../../reading-facts.js';
import { parseResourceUri, jsonBytes } from '../../resource-registry.js';
import { alert, asText, escapeHtml, fail, label, linesBytes } from '../../resource-projection-utils.js';
import { exportEbookEvidence, readEbookRaw } from '../../ebook/ebook-evidence.js';
import { slideReadingIndex } from '../../resource-binding.js';
import { ensureWorkbookDetail, ensureWorkbookSelection, recalculateResourceWorkbook, workbookContentResource, workbookDetail } from '../../xlsx/workbook-resources.js';
import { RECALCULATED_WORKBOOK, workbookAuditRoute, parseWorksheetRoute, isWorksheetSelection } from '../../xlsx/workbook-routes.js';
import { exportWorkbookEvidence } from '../../xlsx/workbook-evidence.js';
import { prepareSlideExport, slideExportImage, slideFigureExportReferences } from '../../pptx/pptx-export.js';
import { readPresentationEvidence, readPresentationText } from '../../pptx/presentation-evidence.js';
import { resourceUri, splitRouteBases, withContentBasis } from '../../resource-uri.js';
import { ExportAssetCollector } from '../assets.js';
import { defaultMainFileName, safeExportStem } from '../capabilities.js';
import type { ExtractExportFormat, PreparedExport } from '../types.js';

export type ExtractOwner = Pick<
  DocumentResources,
  'bind' | 'config' | 'ensureSlide' | 'ensureUnit' | 'materializeEbookText' | 'pdf'
  | 'flights' | 'portable' | 'project' | 'registry' | 'render' | 'renderBatch' | 'service' | 'sourceDto' | 'word'
>;

const DELIMITED_SOURCE = 'CSV/TSV export applies to a workbook, a worksheet or cell range, or one table or chart resource '
  + '(use its table path); export this selection as text, markdown, html, or json.';

const ASSET_EXPORT_FAILURES = [
  'FS_ABORTED', 'DOCUMENT_TOO_LARGE', 'DOCUMENT_SOURCE_CHANGED',
  'DOCUMENT_RESOURCE_SOURCE_CHANGED', 'DOCUMENT_RESOURCE_RECIPE_CHANGED', 'DOCUMENT_RESOURCE_ACCESS_DENIED',
];

function exportImageReferences(references: readonly ResourceReference[], preserveUnavailable: boolean): ResourceReference[] {
  const seen = new Set<string>();
  return references.filter(reference => {
    if (reference.kind !== 'image') return false;
    if (preserveUnavailable && reference.status !== 'available') return true;
    const key = reference.uri ?? reference.label;
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}

const EBOOK_ASSET_MEDIA_TYPES: Readonly<Record<string, string>> = {
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.png': 'image/png',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.bmp': 'image/bmp',
  '.svg': 'image/svg+xml',
  '.woff2': 'font/woff2',
  '.woff': 'font/woff',
  '.ttf': 'font/ttf',
  '.otf': 'font/otf',
  '.css': 'text/css',
  ...mediaContentTypes,
};

function mediaTypeForEbookAsset(name: string): string {
  return EBOOK_ASSET_MEDIA_TYPES[extname(name).toLowerCase()] ?? 'application/octet-stream';
}

function wrapHtmlDocument(body: string, title: string): string {
  return `<!doctype html>\n<html><head><meta charset="utf-8"><title>${escapeHtml(title)}</title></head><body>\n${body}\n</body></html>\n`;
}

function* tableMarkerEvidenceFiles(
  owner: Pick<DocumentResources, 'registry'>,
  state: ResourceState,
  references: ResourceReference[],
): Iterable<ExportFile> {
  const paths = new Set<string>();
  for (const reference of references) {
    if (reference.status !== 'available' || (reference.kind !== 'grid' && reference.kind !== 'data')) continue;
    const route = parseResourceUri(reference.uri).route;
    if (reference.kind === 'grid' && (reference.inline || reference.role === undefined) && route.endsWith('/reading.txt')) {
      paths.add(route);
      paths.add('meta/' + route.replace(/reading\.txt$/, 'record.json'));
    } else if (reference.kind === 'data' && /^meta\/slides\/\d+\/(?:tables|figures)\/\d+\/record\.json$/.test(route)) {
      paths.add(route);
    }
  }
  for (const route of paths) {
    const resource = asText(state.resources[route]);
    owner.registry.verify(resource);
    yield {
      name: `tables/${route.replace(/^meta\//u, '')}`,
      data: route.endsWith('.json') ? jsonBytes(resource.raw) : linesBytes(resource.lines),
      encoding: 'utf8',
    };
  }
}

type ExportImageFn = (reference: ResourceReference) => Promise<{ image: Buffer; mimeType?: string; evidenceKind?: string }>;

async function resolveExtractResource(
  owner: ExtractOwner,
  activeBound: BoundResource,
  requestedRoute: string | undefined,
  recalculate: boolean,
) {
  const args = activeBound.args;
  let state = activeBound.state;
  let route = requestedRoute ?? 'reading.txt';
  let recalculated: true | undefined;

  if (isWorkbook(state.format)) {
    const contentMode = args.content ?? (route.includes('hidden/') ? 'hidden' : route.includes('all/') ? 'all' : 'visible');
    if (contentMode !== 'visible') {
      const targetRoute = withContentBasis(recalculate && !route.startsWith(RECALCULATED_WORKBOOK) ? `${RECALCULATED_WORKBOOK}${route}` : route, contentMode);
      const contentResult = await workbookContentResource(owner, { ...activeBound, state }, targetRoute, args.selection, args.signal);
      return {
        state: contentResult.state,
        route: targetRoute,
        resource: contentResult.resource,
        recalculated: recalculate ? true : undefined,
        slideImages: undefined,
        selection: contentResult.resource.selection ?? label(state.format, undefined, args.selection ?? state.recipe.selection),
        representation: contentResult.resource.representation ?? 'worksheet-cell-records',
      };
    }
    if (recalculate) {
      recalculated = true;
      if (args.selection?.sheet) {
        const base = await ensureWorkbookSelection(owner, { ...activeBound, state }, args.selection, args.signal);
        state = base.state;
        route = `${RECALCULATED_WORKBOOK}${base.route}`;
      } else if (!route.startsWith(RECALCULATED_WORKBOOK)) {
        route = `${RECALCULATED_WORKBOOK}${route}`;
      }
      if (!state.resources[route]) {
        state = await recalculateResourceWorkbook(owner, { ...activeBound, state }, args.signal, route);
      }
    } else {
      const selection = args.selection?.sheet
        ? args.selection
        : args.resourceUri && !state.resources[route] && isWorksheetSelection(route)
          ? route
          : undefined;
      if (selection) ({ state, route } = await ensureWorkbookSelection(owner, activeBound, selection, args.signal));
    }
  }

  let resource: PublishedResource | undefined = state.resources[route];
  owner.registry.verify(resource);
  const { contentBasis, rest: baseRoute } = splitRouteBases(route);
  if (!resource && !isWorkbook(state.format) && contentBasis && state.resources[baseRoute]) {
    const fallback = state.resources[baseRoute]!;
    owner.registry.verify(fallback);
    if (fallback.type !== 'image') {
      resource = contentBasis === 'all'
        ? fallback
        : {
          type: 'text', lines: ['(No hidden content in this document)'],
          selection: `${asText(fallback).selection ?? 'document'} (hidden)`,
          representation: asText(fallback).representation, references: [], alerts: [], processedUnits: 1, totalUnits: 1,
        };
    }
  }
  if (!resource && isWorkbook(state.format) && (parseWorksheetRoute(route)?.kind === 'detail' || workbookAuditRoute.test(route))) {
    if (workbookAuditRoute.test(route) && !state.resources['reading.txt']) state = await owner.ensureUnit(activeBound, args.signal);
    if (!route.startsWith(RECALCULATED_WORKBOOK)) {
      state = await ensureWorkbookDetail(owner, { ...activeBound, state }, route, args.signal);
    }
    resource = await workbookDetail(owner, state, route, args.signal);
  }
  if (resource?.type === 'image') {
    fail('RESOURCE_TYPE_MISMATCH', 'An image leaf can only be exported as png.');
  }

  let slideImages: ReadonlyMap<string, Buffer> | undefined;
  let selection = resource?.selection ?? label(state.format, undefined, args.selection ?? state.recipe.selection);
  const representation = (resource && 'representation' in resource ? resource.representation : undefined) ?? 'page-local-reading';

  if (args.pages !== undefined) {
    if (!isPresentation(state.format)) {
      fail('PAGE_TEXT_UNAVAILABLE', 'This native format has no physical page text mapping; select structural resources or PNG pages.');
    }
    const selected = await prepareSlideExport(owner, activeBound);
    ({ state, resource, images: slideImages } = selected);
    selection = `source slides ${selected.pages.join(',')}`;
  } else if (!resource) {
    const slidePage = slideReadingIndex(state.format, route);
    state = slidePage === undefined
      ? await owner.ensureUnit({ ...activeBound, state }, args.signal)
      : await owner.ensureSlide(activeBound, slidePage, args.signal);
    resource = state.resources[route];
    if (!resource && !isWorkbook(state.format) && contentBasis && state.resources[baseRoute]) {
      const fallback = state.resources[baseRoute]!;
      if (fallback.type !== 'image') {
        resource = contentBasis === 'all'
          ? fallback
          : {
            type: 'text', lines: ['(No hidden content in this document)'],
            selection: `${asText(fallback).selection ?? 'document'} (hidden)`,
            representation: asText(fallback).representation, references: [], alerts: [], processedUnits: 1, totalUnits: 1,
          };
      }
    }
    owner.registry.verify(resource);
  }
  if (!resource || resource.type === 'image') {
    fail('RESOURCE_TYPE_MISMATCH', 'The selected resource has no text representation.');
  }
  return { state, route, resource, recalculated, slideImages, selection, representation };
}

async function materializeExtractResource(
  owner: ExtractOwner,
  state: ResourceState,
  resource: import('../../resource-types.js').TextResource,
  format: ExtractExportFormat,
  ebookSourceHtml: boolean,
  delimited: boolean,
  signal: AbortSignal | undefined,
) {
  const ebookEvidence = resource.ebookEvidence;
  let frozenJson: Buffer | undefined;
  if (format === 'json') {
    if (ebookEvidence) frozenJson = await exportEbookEvidence(owner.registry, state, ebookEvidence, signal, owner.config.maxArtifactBytes);
    else if (resource.workbookEvidence) {
      const evidence = resource.workbookEvidence;
      const index = evidence.selection?.sheet && !evidence.text ? resource.workbookSheets?.[0]?.index : undefined;
      const selected = index && evidence.sheets[index - 1];
      frozenJson = await exportWorkbookEvidence(owner.registry, state,
        selected ? { ...evidence, sheets: [selected] } : evidence, signal);
    }
    else if (resource.presentationEvidence) frozenJson = resource.presentationEvidence.preformatted
      ? Buffer.from(await readPresentationText(owner.registry, state, resource.presentationEvidence, signal))
      : jsonBytes(await readPresentationEvidence(owner.registry, state, resource, signal));
    else if (resource.rawArtifact) frozenJson = await owner.registry.bytes(state, resource.rawArtifact);
    else if (resource.jsonText) frozenJson = jsonBytes(resource.raw);
  }
  if (!frozenJson) {
    const ebookRawOnly = ebookEvidence && (ebookSourceHtml || delimited || (format !== 'text' && resource.representation === 'table-ir'));
    if (ebookRawOnly) {
      resource = { ...resource, raw: await readEbookRaw(owner.registry, state, ebookEvidence, signal) };
    } else {
      if (ebookEvidence?.kind === 'json' || ebookEvidence?.kind === 'section-meta' || ebookEvidence?.kind === 'figure-meta') {
        checkedExportBytes(ebookEvidence.lines.textBytes, owner.config.maxArtifactBytes);
      }
      const presentationBody = resource.presentationEvidence && !resource.presentationEvidence.text;
      const includeRaw = !ebookEvidence && !presentationBody && format !== 'text';
      resource = await owner.materializeEbookText(state, resource, includeRaw, undefined, signal);
    }
  }
  return { resource, frozenJson };
}

async function exportTextOrJson(params: {
  format: 'text' | 'json';
  route: string;
  defaultName: string;
  resource: import('../../resource-types.js').TextResource;
  frozenJson: Buffer | undefined;
  presentation: boolean;
  includeAssets: boolean;
  exportImage: ExportImageFn;
  collector: ExportAssetCollector;
  mainFiles: ExportFile[];
  alerts: ResourceAlert[];
}): Promise<BundleCoverage['assets']> {
  const { format, route, defaultName, resource, frozenJson, presentation, includeAssets, exportImage, collector, mainFiles, alerts } = params;
  if (format === 'json' && !frozenJson && resource.raw === undefined && !route.endsWith('.json')) {
    fail('UNSUPPORTED_REPRESENTATION', 'This text resource has no corresponding structured JSON representation.');
  }
  const data = format === 'text'
    ? linesBytes(resource.lines)
    : frozenJson ?? (resource.raw !== undefined ? jsonBytes(resource.raw) : linesBytes(resource.lines));
  mainFiles.push({ name: defaultName, data, encoding: 'utf8' });
  const images = exportImageReferences(resource.references ?? [], presentation);
  let assetsCoverage: BundleCoverage['assets'] = images.length ? (includeAssets ? 'complete' : 'not-requested') : 'not-applicable';
  if (includeAssets && images.length) {
    for (const reference of images) {
      if (reference.status !== 'available') {
        assetsCoverage = 'partial';
        collector.addUnavailable({ sourceUri: reference.uri ?? undefined, label: reference.label, reason: reference.reason ?? 'unavailable' });
        continue;
      }
      try {
        const result = await exportImage(reference);
        const routePath = parseResourceUri(reference.uri!).route;
        collector.addBinary(result.image, result.mimeType ?? 'image/png', {
          sourceUri: reference.uri!,
          sourceRoute: routePath,
          label: reference.label,
          evidenceKind: result.evidenceKind,
        });
      } catch (caught) {
        const error = caught as DocumentError;
        if (ASSET_EXPORT_FAILURES.includes(error.code)) throw error;
        assetsCoverage = 'partial';
        collector.addUnavailable({
          sourceUri: reference.uri ?? undefined,
          label: reference.label,
          reason: error.code ?? 'unavailable',
          message: error.message,
        });
      }
    }
    if (assetsCoverage === 'partial') {
      alerts.push(alert('OPTIONAL_ASSET_UNAVAILABLE', 'Some image resources could not be exported.'));
    }
  } else if (!includeAssets && images.length) {
    alerts.push({
      code: 'ASSETS_OMITTED',
      severity: 'info',
      count: images.length,
      message: `${images.length} image asset(s) were not exported.`,
    });
  }
  return assetsCoverage;
}

async function exportEbookHtml(params: {
  owner: ExtractOwner;
  activeBound: BoundResource;
  state: ResourceState;
  resource: import('../../resource-types.js').TextResource;
  includeAssets: boolean;
  includeEvidence: boolean;
  collector: ExportAssetCollector;
  mainFiles: ExportFile[];
  evidenceFiles: ExportFile[];
  alerts: ResourceAlert[];
}): Promise<{ main: string | null; representation: string; assetsCoverage: BundleCoverage['assets'] }> {
  const { owner, activeBound, state, resource, includeAssets, includeEvidence, collector, mainFiles, evidenceFiles, alerts } = params;
  const args = activeBound.args;
  const parsed = await owner.service.derive('parse', {
    ...activeBound.args,
    page: undefined,
    parserFingerprint: state.recipe.backend ?? undefined,
    signal: args.signal,
  });
  const raw = resource.raw as EbookDocument;
  const manifest = JSON.parse(parsed.artifacts['ebook-images.json']!.toString('utf8')) as EbookImageManifest;
  const { buildEbookHtmlExport } = await import('../../ebook/ebook-export.js');
  const output = await buildEbookHtmlExport(raw, includeAssets ? manifest : undefined, parsed.artifacts, owner.config, {
    signal: args.signal,
    renderImage: async (bytes, dependencies) => (await owner.service.renderEbookAsset(bytes, dependencies, args.signal)).image,
  });
  for (const file of output.files) {
    mainFiles.push({ name: file.name, data: file.bytes, encoding: /\.(?:html|json|css)$/.test(file.name) ? 'utf8' : 'binary' });
  }
  for (const asset of output.assetFiles) {
    collector.addBinary(asset.bytes, mediaTypeForEbookAsset(asset.name), { preferredName: asset.name, evidenceKind: 'ebook-asset' });
  }
  if (includeEvidence) {
    evidenceFiles.push({
      name: 'ebook-chapters.json',
      data: Buffer.from(JSON.stringify(output.chaptersEvidence, null, 2) + '\n', 'utf8'),
      encoding: 'utf8',
    });
  }
  const assetsCoverage: BundleCoverage['assets'] = !includeAssets
    ? 'not-requested'
    : output.issues.some(issue => /IMAGE|FONT|RESOURCE|ASSET|STYLESHEET/.test(issue.code)) ? 'partial' : 'complete';
  const issues = new Map<string, { code: string; message: string; source: string; sections: Set<number> }>();
  for (const issue of output.issues) {
    const key = JSON.stringify([issue.code, issue.source, issue.message]);
    if (!issues.has(key)) issues.set(key, { ...issue, sections: new Set() });
    for (const section of issue.sections ?? [issue.section]) issues.get(key)!.sections.add(section);
  }
  for (const issue of issues.values()) {
    alerts.push(alert(issue.code, `${issue.message} Source: ${issue.source}; ${issue.sections.size} section(s).`));
  }
  return { main: output.main, representation: 'ebook-source-html', assetsCoverage };
}

async function exportPortableDocument(params: {
  owner: ExtractOwner;
  activeBound: BoundResource;
  state: ResourceState;
  resource: import('../../resource-types.js').TextResource;
  format: 'markdown' | 'html';
  defaultName: string;
  presentation: boolean;
  includeAssets: boolean;
  exportImage: ExportImageFn;
  collector: ExportAssetCollector;
  mainFiles: ExportFile[];
  alerts: ResourceAlert[];
}): Promise<{ representation: string; assetsCoverage: BundleCoverage['assets'] }> {
  const { owner, activeBound, state, resource, format, defaultName, presentation, includeAssets, exportImage, collector, mainFiles, alerts } = params;
  const references = [...(resource.references ?? [])];
  if (isEbook(state.format) && resource.representation === 'table-cell-records') {
    // The portable parent renders nested tables in place. Resolve their
    // assets from the same frozen resource tree as a direct child export.
    const seen = new Set<string>();
    for (const item of references) {
      if (item.kind !== 'grid' || !item.uri || seen.has(item.uri)) continue;
      seen.add(item.uri);
      const table = state.resources[parseResourceUri(item.uri).route];
      if (table?.type === 'text' && table.representation === 'table-cell-records') {
        owner.registry.verify(table);
        for (const ref of table.references ?? []) references.push(ref);
      }
    }
  }
  const unavailableImages = references.filter(r => r.kind === 'image' && r.status !== 'available');
  const imageReferences = [...new Map(references
    .filter(r => r.kind === 'image' && r.status === 'available').map(r => [r.uri, r])).values()];
  const totalImages = imageReferences.length + unavailableImages.length;
  let assetsCoverage: BundleCoverage['assets'] = !totalImages ? 'not-applicable' : includeAssets ? 'complete' : 'not-requested';
  if (includeAssets && unavailableImages.length) {
    assetsCoverage = 'partial';
    for (const unavailable of unavailableImages) {
      collector.addUnavailable({ label: unavailable.label, reason: unavailable.reason ?? 'unavailable' });
    }
    if (isEbook(state.format)) {
      alerts.push(alert('OPTIONAL_ASSET_UNAVAILABLE', `${unavailableImages.length} ebook image/media resources have no pixel export.`));
    } else {
      alerts.push(...unavailableImages.map(r => alert('OPTIONAL_ASSET_UNAVAILABLE', `${r.label}: ${r.reason}`)));
    }
  }
  const exportedImages: PortableImageAsset[] = [];
  if (includeAssets) {
    for (const reference of imageReferences) {
      try {
        const result = await exportImage(reference);
        const routePath = parseResourceUri(reference.uri!).route;
        const added = collector.addBinary(result.image, result.mimeType ?? 'image/png', {
          sourceUri: reference.uri!,
          sourceRoute: routePath,
          label: reference.label,
          evidenceKind: result.evidenceKind,
        });
        if (!presentation || reference.role !== 'evidence') {
          exportedImages.push({ route: routePath, name: added.linkPath, label: reference.label, lines: reference.lines });
        }
      } catch (caught) {
        const error = caught as DocumentError;
        if (ASSET_EXPORT_FAILURES.includes(error.code)) throw error;
        assetsCoverage = 'partial';
        collector.addUnavailable({
          sourceUri: reference.uri ?? undefined,
          label: reference.label,
          reason: error.code ?? 'unavailable',
          message: error.message,
        });
        alerts.push(alert('OPTIONAL_ASSET_UNAVAILABLE', `${reference.label}: ${error.code ?? 'unavailable'}`));
      }
    }
  } else if (totalImages > 0) {
    alerts.push({
      code: 'ASSETS_OMITTED',
      severity: 'info',
      count: totalImages,
      message: `${totalImages} image asset(s) were not exported.`,
    });
  }
  const body = await owner.portable(state, resource, format, exportedImages, activeBound.args.signal);
  const title = safeExportStem(state.source.embedding?.filename ?? activeBound.source.path);
  const content = format === 'html' ? wrapHtmlDocument(body, title) : body;
  mainFiles.push({ name: defaultName, data: Buffer.from(content, 'utf8'), encoding: 'utf8' });
  return { representation: 'portable-structure', assetsCoverage };
}

export async function produceContentExtract(
  owner: ExtractOwner,
  bound: BoundResource,
  format: ExtractExportFormat,
  requestedRoute: string | undefined,
  authorizedSource: Source,
  options: {
    includeAssets: boolean;
    includeEvidence: boolean;
    assetLinkPrefix: string;
    evidenceLinkPrefix: string;
    recalculate: boolean;
  },
): Promise<PreparedExport> {
  const { includeAssets, includeEvidence, assetLinkPrefix, evidenceLinkPrefix, recalculate } = options;
  const activeBound = bound;
  const args = activeBound.args;
  const originalSourceDto = owner.sourceDto(bound.state, bound.version);
  const delimited = format === 'csv' || format === 'tsv';

  if (isEbook(args.format) && args.pages !== undefined) {
    fail('PAGE_TEXT_UNAVAILABLE', 'Ebooks have no fixed physical page numbers. Export without pages.');
  }
  if (args.pages !== undefined && args.format !== 'pdf' && !isPresentation(args.format)) {
    fail('PAGE_TEXT_UNAVAILABLE', 'This native format has no physical page text mapping; use PNG print pages or structural selection.');
  }
  if (isWord(args.format)) {
    const wordRoute = args.content && args.content !== 'visible'
      ? withContentBasis(requestedRoute ?? 'reading.txt', args.content)
      : requestedRoute ?? 'reading.txt';
    return owner.word.exportContent(activeBound, wordRoute, {
      format,
      includeAssets,
      includeEvidence,
      assetLinkPrefix,
      evidenceLinkPrefix,
    });
  }
  if (delimited && (args.format === 'pdf' || (!args.resourceUri && !isWorkbook(args.format)))) {
    fail('INVALID_ARGUMENT', DELIMITED_SOURCE);
  }
  if (args.format === 'pdf') {
    const pdfRoute = args.content && args.content !== 'visible'
      ? withContentBasis(requestedRoute ?? 'reading.txt', args.content)
      : requestedRoute ?? 'reading.txt';
    return owner.service.withReadingInput(bound.source, args.format, bound.state.source.sourceHash, () =>
      owner.pdf.exportContent(activeBound, pdfRoute, {
        format,
        includeAssets,
        includeEvidence,
        assetLinkPrefix,
      }));
  }

  const effectiveRoute = args.content && args.content !== 'visible'
    ? withContentBasis(requestedRoute ?? 'reading.txt', args.content)
    : requestedRoute;
  const resolved = await resolveExtractResource(owner, activeBound, effectiveRoute, recalculate);
  const { state, route, recalculated, slideImages } = resolved;
  const ebookSourceHtml = format === 'html' && isEbook(state.format)
    && (route === 'reading.txt' || /^sections\/[1-9]\d*\/reading\.txt$/.test(route));
  let { resource, frozenJson } = await materializeExtractResource(
    owner, state, resolved.resource, format, ebookSourceHtml, delimited, args.signal,
  );

  const selection = resource.selection ?? resolved.selection;
  let representation = resource.representation ?? resolved.representation;
  const alerts: ResourceAlert[] = (resource.alerts ?? []).map(item =>
    delimited && item.code === FORMULA_LEGEND_NOTE_CODE
      ? { ...item, code: 'DELIMITED_FORMULA_LEGEND', message: delimitedFormulaLegend(!!recalculated),
        params: { recalculated: !!recalculated } }
      : item);
  const presentation = isPresentation(state.format);
  if (presentation && includeAssets) {
    const figures = slideFigureExportReferences(resource, routePath => owner.registry.uri(state.mount, routePath));
    if (figures.length) resource = { ...resource, references: [...(resource.references ?? []), ...figures] };
  }
  const defaultName = defaultMainFileName(format, state.source.embedding?.filename ?? activeBound.source.path, state.format);
  const imageArgs: ServiceArgs = {
    ...args,
    ...(state.source.embedding ? { source: authorizedSource } : {}),
    expectedResourceMount: state.mount,
  };

  const exportImage: ExportImageFn = async reference => {
    if (presentation && reference.uri) {
      const embedded = await slideExportImage(owner, state, reference.uri, slideImages, args.signal);
      if (embedded) return embedded;
    }
    const address = reference.uri && parseResourceUri(reference.uri);
    const local = address && address.mount === state.alias;
    const imageUri = local ? resourceUri(address.mount, address.route, activeBound.version) : reference.uri ?? undefined;
    return owner.render({
      ...imageArgs,
      imageOutput: 'attachment',
      resourceUri: imageUri,
      selection: undefined,
      expectedResourceMount: local ? state.mount : undefined,
    });
  };

  const mainFiles: ExportFile[] = [];
  const evidenceFiles: ExportFile[] = [];
  const collector = new ExportAssetCollector(owner.config.maxArtifactBytes, assetLinkPrefix);
  let main: string | null = defaultName;
  let assetsCoverage: BundleCoverage['assets'] = 'not-applicable';

  if (delimited) {
    const raw = isWorkbook(state.format) && route.endsWith('/report.json')
      ? (resource.raw as { workbook?: WorkbookIR }).workbook : resource.raw;
    if (!isDelimitedSource(raw)) fail('INVALID_ARGUMENT', DELIMITED_SOURCE);
    const output = exportDelimited(raw, format === 'csv' ? ',' : '\t', {
      selection: (raw as WorkbookIR).selection ?? state.recipe.selection,
      content: args.content ?? 'visible',
      maxExportBytes: owner.config.maxArtifactBytes,
    });
    mainFiles.push({ name: defaultName, data: output.bytes, encoding: 'utf8' });
    if (output.excludedHiddenRows || output.excludedHiddenCols) {
      alerts.push(alert('WORKSHEET_HIDDEN_ROWS_EXCLUDED',
        'Excluded hidden or filtered worksheet rows/columns from visible export; pass content="all" to include them.',
        'info',
        { params: { rows: output.excludedHiddenRows, columns: output.excludedHiddenCols } }));
    }
    if (includeEvidence) {
      evidenceFiles.push({ name: 'semantics.json', data: output.semanticsBytes ?? jsonBytes(output.metadata), encoding: 'utf8' });
    }
    representation = recalculated ? 'delimited-recalculated-values' : 'delimited-stored-values';
    alerts.push(alert('SPREADSHEET_FORMULAS', 'Spreadsheet software may interpret text beginning with formula characters.'));
  } else if (format === 'text' || format === 'json') {
    assetsCoverage = await exportTextOrJson({
      format, route, defaultName, resource, frozenJson, presentation, includeAssets, exportImage, collector, mainFiles, alerts,
    });
  } else if (ebookSourceHtml) {
    ({ main, representation, assetsCoverage } = await exportEbookHtml({
      owner, activeBound, state, resource, includeAssets, includeEvidence, collector, mainFiles, evidenceFiles, alerts,
    }));
  } else {
    ({ representation, assetsCoverage } = await exportPortableDocument({
      owner, activeBound, state, resource, format, defaultName, presentation, includeAssets, exportImage, collector, mainFiles, alerts,
    }));
  }

  if (presentation && includeEvidence) {
    for (const file of tableMarkerEvidenceFiles(owner, state, resource.references)) {
      evidenceFiles.push(file);
    }
  }

  const assetFiles = collector.getFiles();
  const assetRecords = collector.getRecords();
  const totalBytes = mainFiles.reduce((sum, file) => sum + file.data.length, 0)
    + assetFiles.reduce((sum, file) => sum + file.data.length, 0)
    + evidenceFiles.reduce((sum, file) => sum + file.data.length, 0);
  checkedExportBytes(totalBytes, owner.config.maxArtifactBytes);

  const knownLoss = Boolean(
    (resource && 'semanticQuality' in resource && resource.semanticQuality === 'known-loss')
    || (resource && 'sourceAccounting' in resource && resource.sourceAccounting?.semanticQuality === 'known-loss')
    || alerts.some(a => a.code === 'KNOWN_LOSS' || a.code === 'EBOOK_EXPORT_SOURCE_HTML_UNAVAILABLE'),
  );

  return {
    format,
    category: 'extract',
    source: originalSourceDto,
    representation,
    selection,
    defaultFileName: main ?? defaultName,
    main,
    ...(recalculated ? { recalculated } : {}),
    mainFiles,
    assetFiles,
    assetRecords,
    evidenceFiles,
    coverage: {
      selectedProcessingComplete: true,
      projectionComplete: true,
      assets: assetsCoverage,
      semanticQuality: knownLoss ? 'known-loss' : 'not-verified',
    },
    alerts: distinctLeafAlerts(alerts),
  };
}
