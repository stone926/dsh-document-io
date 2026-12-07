import type { ServiceArgs } from './service-types.js';
import { imageExtension, type ImageMediaType } from './image-delivery.js';
import type {
  ResourceState, TextResource, PublishedResource, ResourceReference, ResourceAlert, ExtractedStructure,
  ExportFile, PreparedBundleExport, BundleCoverage,
} from './resource-types.js';
import type { WorkbookIR, TableIR } from './grid-types.js';
import { parseResourceUri, jsonBytes } from './resource-registry.js';
import { DocumentError, aborted } from './errors.js';
import { allImagePages, checkedExportBytes, parsePages } from './export-options.js';
import { exportDelimited, exportWorkbookPortable, isDelimitedSource } from './grid.js';
import { distinctLeafAlerts } from './reading-facts.js';
import { isEbook, isOfficeConversionFormat, isPresentation, isWord, isWorkbook, OFFICE_CONVERSION_EXPORT_FORMATS } from './document-formats.js';
import { exportOfficeConversion } from './office-export.js';
import type { EbookDocument } from './ebook-parser.js';
import type { EbookImageManifest } from './ebook-images.js';
import { exportEbookEvidence, readEbookRaw } from './ebook-evidence.js';
import { alert, asText, escapeHtml, fail, label, linesBytes } from './resource-projection-utils.js';
import type { DocumentResources } from './document-resources.js';
import { slideReadingIndex } from './resource-binding.js';
import { ensureWorkbookDetail, ensureWorkbookSelection, recalculateResourceWorkbook, workbookDetail } from './workbook-resources.js';
import { RECALCULATED_WORKBOOK, workbookDetailRoute, workbookReadingRoute, workbookSelectionSidecarRoute } from './workbook-routes.js';
import { exportWorkbookEvidence } from './workbook-evidence.js';
import { tableHtml } from './resource-projection.js';
import { prepareSlideExport, slideExportImage } from './pptx-export.js';
import { readPresentationEvidence } from './presentation-evidence.js';
import { canRenderTableAsMarkdown, escapePortableMarkdown, tableMarkdown } from './portable-text.js';
import { resourceUri } from './resource-uri.js';

export interface PortableImageAsset {
  route: string;
  name: string;
  label: string;
  lines?: ResourceReference['lines'];
}

type PortableExport = Pick<DocumentResources,
  'bind' | 'config' | 'ensureSlide' | 'ensureUnit' | 'materializeEbookText' | 'pdf'
  | 'flights' | 'portable' | 'project' | 'registry' | 'render' | 'renderBatch' | 'service' | 'sourceDto' | 'word'>;

const SUPPORTED_EXPORT_FORMATS = new Set([
  'text', 'markdown', 'html', 'json', 'csv', 'tsv', 'png', 'source',
  ...OFFICE_CONVERSION_EXPORT_FORMATS,
]);

const DELIMITED_SOURCE = 'CSV/TSV export applies to a workbook, a worksheet or cell range, or one table resource '
  + '(a tables/N/grid.txt path of a presentation or book); export this selection as text, markdown, html or json.';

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

const ASSET_EXPORT_FAILURES = ['FS_ABORTED', 'DOCUMENT_TOO_LARGE', 'DOCUMENT_SOURCE_CHANGED',
  'DOCUMENT_RESOURCE_SOURCE_CHANGED', 'DOCUMENT_RESOURCE_RECIPE_CHANGED', 'DOCUMENT_RESOURCE_ACCESS_DENIED'];

function portableImagePath(route: string, index: number, presentation: boolean, mimeType: ImageMediaType = 'image/png') {
  const name = presentation ? route.replace(/\.[^/.]+$/, '') : `assets/image-${index}`;
  return `${name}.${imageExtension(mimeType)}`;
}

export async function prepareBundleExport(owner: PortableExport, args: ServiceArgs): Promise<PreparedBundleExport> {
  const format = args.exportFormat;
  if (!format || !SUPPORTED_EXPORT_FORMATS.has(format)) fail('INVALID_ARGUMENT', 'Unsupported export format.');
  if (args.resourceUri && (args.pages !== undefined || args.selection?.sheet || args.selection?.range)) fail('INVALID_ARGUMENT', 'A resource URI already selects its content.');
  if (args.include_assets !== undefined && !['text', 'markdown', 'html', 'json'].includes(format)) fail('INVALID_ARGUMENT', 'include_assets applies only to text, markdown, html and json.');
  if (args.dpi !== undefined && format !== 'png') fail('INVALID_ARGUMENT', 'dpi applies only to png exports.');
  if (args.pages !== undefined && args.selection?.sheet) fail('INVALID_ARGUMENT', 'pages and sheet/range are mutually exclusive.');
  const conversion = isOfficeConversionFormat(format);
  if (conversion && (args.pages !== undefined || args.selection?.sheet || args.selection?.range)) {
    fail('INVALID_ARGUMENT', `${format} conversion exports the entire document and cannot be combined with pages, sheet, or range.`);
  }
  const authorizedSource = args.source;
  const bound = await owner.bind({ ...args, intent: format === 'png' ? 'image' : 'text' });
  args = bound.args;
  const requestedRoute = args.resourceUri ? parseResourceUri(args.resourceUri).route : undefined;
  const recalculatedRoute = requestedRoute !== undefined && requestedRoute.startsWith(RECALCULATED_WORKBOOK);
  if (args.recalculate !== undefined) {
    if (!isWorkbook(args.format)) fail('INVALID_ARGUMENT', 'recalculate applies only to XLS and XLSX workbooks.');
    if (args.recalculate === false && recalculatedRoute) fail('INVALID_ARGUMENT', 'recalculate=false conflicts with a recalculated/ resource URI.');
    if (args.recalculate === true && (format === 'png' || format === 'source')) {
      fail('INVALID_ARGUMENT', 'recalculate cannot be combined with png or source exports.');
    }
  }
  if (conversion) {
    const allowedRoute = requestedRoute === undefined || requestedRoute === 'reading.txt'
      || (isWorkbook(args.format) && requestedRoute === `${RECALCULATED_WORKBOOK}reading.txt`);
    if (!allowedRoute) {
      fail('INVALID_ARGUMENT', `${format} conversion requires a document path or document root URI (reading.txt).`);
    }
    const shouldRecalculate = args.recalculate === true || recalculatedRoute;
    return exportOfficeConversion(owner, bound, format, shouldRecalculate);
  }
  const imageArgs = { ...args, ...(bound.state.source.embedding && { source: authorizedSource }),
    ...(requestedRoute && { resourceUri: resourceUri(owner.registry.addressName(bound.state.mount), requestedRoute, bound.version) }),
    expectedResourceMount: bound.state.mount };
  if (isEbook(args.format) && (args.pages !== undefined || format === 'png' && !args.resourceUri)) fail('PAGE_TEXT_UNAVAILABLE', 'Ebooks have no fixed physical page numbers. Export without pages, or export an embedded image URI as PNG.');
  if (args.pages !== undefined && format !== 'png' && args.format !== 'pdf' && !isPresentation(args.format)) fail('PAGE_TEXT_UNAVAILABLE', 'This native format has no physical page text mapping; use PNG print pages or structural selection.');
  const delimited = format === 'csv' || format === 'tsv';
  if (isWord(args.format)) return owner.word.export(bound, requestedRoute ?? 'reading.txt');
  if (format === 'source') fail('INVALID_ARGUMENT', 'Source export is available for Word resources.');
  if (delimited && (args.format === 'pdf' || !args.resourceUri && !isWorkbook(args.format))) fail('INVALID_ARGUMENT', DELIMITED_SOURCE);
  if (args.format === 'pdf' && format !== 'png') return owner.pdf.export(bound, requestedRoute ?? 'reading.txt');
  let state = bound.state;
  let route = requestedRoute ?? 'reading.txt';
  if (format !== 'png' && isWorkbook(state.format)) {
    if (args.recalculate === true) {
      if (state.format !== 'xlsx') {
        fail('INVALID_ARGUMENT', 'recalculate for text, json, markdown, html, csv, and tsv exports requires an XLSX workbook; convert XLS to xlsx with recalculate=true first.');
      }
      if (args.selection?.sheet) {
        const base = await ensureWorkbookSelection(owner, { ...bound, state }, args.selection, args.signal);
        state = base.state;
        route = `${RECALCULATED_WORKBOOK}${base.route}`;
      } else if (!route.startsWith(RECALCULATED_WORKBOOK)) {
        route = `${RECALCULATED_WORKBOOK}${route}`;
      }
      if (!state.resources[route]) {
        state = await recalculateResourceWorkbook(owner, { ...bound, state }, args.signal, route);
      }
    } else {
      const selection = args.resourceUri
        ? !state.resources[route] && (workbookReadingRoute.test(route) || workbookSelectionSidecarRoute.test(route)) && route
        : args.selection?.sheet && args.selection;
      if (selection) ({ state, route } = await ensureWorkbookSelection(owner, bound, selection, args.signal));
    }
  }
  let resource: PublishedResource | undefined = state.resources[route]; let files: ExportFile[] = [], main: string | null = null;
  if (!resource && route === `${RECALCULATED_WORKBOOK}reading.txt`) fail('RESOURCE_NOT_FOUND', 'Read the recalculated workbook URI before exporting its result.');
  owner.registry.verify(resource);
  let payloadBytes = 0;
  const addFile = (file: ExportFile) => {
    payloadBytes = checkedExportBytes(payloadBytes + file.data.length, owner.config.maxArtifactBytes);
    files.push(file);
  };
  if (!resource && isWorkbook(state.format) && workbookDetailRoute.test(route)) {
    if (!route.startsWith(RECALCULATED_WORKBOOK)) state = await ensureWorkbookDetail(owner, { ...bound, state }, route, args.signal);
    resource = await workbookDetail(owner, state, route, args.signal);
  }
  let selection = resource?.selection ?? label(state.format, undefined, args.selection ?? state.recipe.selection);
  let representation = (resource && 'representation' in resource ? resource.representation : undefined) ?? 'page-local-reading-v4';
  let alerts: ResourceAlert[] = [];
  let assets: BundleCoverage['assets'] = 'not-applicable';
  if (format === 'png') {
    if (args.resourceUri) {
      const result = await owner.render(imageArgs);
      alerts.push(...(result.alerts ?? []));
      addFile({ name: 'image.png', data: result.image, width: result.width, height: result.height });
    } else if (args.selection?.sheet) {
      const batch = await owner.renderBatch({
        ...imageArgs,
        maxImages: owner.config.maxDocumentPages,
        maxTotalImageBytes: owner.config.maxArtifactBytes,
      });
      alerts.push(...batch.alerts);
      if (batch.items.length === 1) {
        const only = batch.items[0]!;
        addFile({ name: 'image.png', data: only.image, width: only.width, height: only.height });
      } else {
        for (const [index, item] of batch.items.entries()) {
          addFile({ name: `area-${String(index + 1).padStart(4, '0')}.png`, data: item.image, width: item.width, height: item.height });
        }
      }
      selection = label(state.format, undefined, args.selection);
    } else {
      if (args.pages === undefined) fail('PAGE_REQUIRED', 'PNG document export requires an explicit pages selection.');
      const selected = args.pages === 'all' ? null : parsePages(args.pages, owner.config.maxDocumentPages);
      const first = await owner.render({ ...imageArgs, page: selected?.[0] ?? 1 });
      const pages = selected ?? allImagePages(first.pageCount, owner.config.maxDocumentPages);
      if (pages.some(page => page > (first.pageCount ?? 0))) fail('PAGE_OUT_OF_RANGE', 'The export selects an unavailable page.');
      for (const page of pages) {
        const result = page === first.page ? first : await owner.render({ ...imageArgs, page });
        alerts.push(...(result.alerts ?? []));
        addFile({ name: `page-${String(page).padStart(4, '0')}.png`, data: result.image, page, width: result.width, height: result.height });
      }
      selection = `pages ${pages.join(',')}`;
    }
    representation = 'rendered-images-v4';
  } else {
    if (resource?.type === 'image') fail('RESOURCE_TYPE_MISMATCH', 'An image leaf can only be exported as png.');
    let slideImages: ReadonlyMap<string, Buffer> | undefined;
    if (args.pages !== undefined) {
      if (!isPresentation(state.format)) fail('PAGE_TEXT_UNAVAILABLE', 'This native format has no physical page text mapping; select structural resources or PNG pages.');
      const selected = await prepareSlideExport(owner, bound);
      ({ state, resource, images: slideImages } = selected);
      selection = `source slides ${selected.pages.join(',')}`;
    } else if (!resource) {
      const slidePage = slideReadingIndex(state.format, route);
      state = slidePage === undefined ? await owner.ensureUnit(bound, args.signal) : await owner.ensureSlide(bound, slidePage, args.signal);
      resource = state.resources[route];
      owner.registry.verify(resource);
    }
    if (!resource || resource.type === 'image') fail('RESOURCE_TYPE_MISMATCH', 'The selected resource has no text representation.');
    const ebookSourceHtml = format === 'html' && isEbook(state.format)
      && (route === 'reading.txt' || /^sections\/[1-9]\d*\/reading\.txt$/.test(route));
    const evidence = resource.ebookEvidence;
    let frozenJson: Buffer | undefined;
    if (format === 'json') {
      if (evidence) frozenJson = await exportEbookEvidence(owner.registry, state, evidence, args.signal, owner.config.maxArtifactBytes);
      else if (resource.workbookEvidence) frozenJson = await exportWorkbookEvidence(owner.registry, state, resource.workbookEvidence, args.signal);
      else if (resource.presentationEvidence) frozenJson = jsonBytes(await readPresentationEvidence(owner.registry, state, resource, args.signal));
      else if (resource.rawArtifact) frozenJson = await owner.registry.bytes(state, resource.rawArtifact);
      else if (resource.jsonText) frozenJson = jsonBytes(resource.raw);
    }
    if (!frozenJson) {
      const ebookRawOnly = evidence && (ebookSourceHtml || delimited
        || format !== 'text' && resource.representation === 'table-ir-v4');
      if (ebookRawOnly) {
        resource = { ...resource, raw: await readEbookRaw(owner.registry, state, evidence, args.signal) };
      } else {
        if (evidence?.kind === 'json' || evidence?.kind === 'section-meta') {
          checkedExportBytes(evidence.lines.textBytes, owner.config.maxArtifactBytes);
        }
        const presentationBody = resource.presentationEvidence && !resource.presentationEvidence.text;
        const includeRaw = !evidence && !presentationBody && format !== 'text';
        resource = await owner.materializeEbookText(state, resource, includeRaw, undefined, args.signal);
      }
    }
    selection = resource.selection ?? selection; representation = resource.representation ?? representation;
    alerts = resource.alerts ?? [];
    const presentation = isPresentation(state.format);
    const exportImage = async (reference: ResourceReference) => {
      if (presentation && reference.uri) {
        const embedded = await slideExportImage(owner, state, reference.uri, slideImages, args.signal);
        if (embedded) return embedded;
      }
      const address = reference.uri && parseResourceUri(reference.uri);
      const local = address && address.mount === state.alias;
      const imageUri = local ? resourceUri(address.mount, address.route, bound.version) : reference.uri ?? undefined;
      return owner.render({ ...imageArgs, imageOutput: 'attachment', resourceUri: imageUri, selection: undefined,
        expectedResourceMount: local ? state.mount : undefined });
    };
    if (delimited) {
      const raw = resource.raw;
      if (!isDelimitedSource(raw)) fail('INVALID_ARGUMENT', DELIMITED_SOURCE);
      const output = exportDelimited(raw, format === 'csv' ? ',' : '\t', { selection: (raw as WorkbookIR).selection ?? state.recipe.selection });
      main = `data.${format}`; files = [{ name: main, data: output.bytes }, { name: 'semantics.json', data: output.semanticsBytes ?? jsonBytes(output.metadata) }];
      representation = 'delimited-stored-values-v4';
      alerts = [...alerts, alert('SPREADSHEET_FORMULAS', 'Source expressions are preserved. Spreadsheet software may interpret text beginning with formula characters.')];
    } else if (format === 'text' || format === 'json') {
      if (format === 'json' && !frozenJson && resource.raw === undefined && !route.endsWith('.json')) fail('UNSUPPORTED_REPRESENTATION', 'This text resource has no corresponding structured JSON representation.');
      main = format === 'text' ? 'reading.txt' : 'data.json';
      const data = format === 'text' ? linesBytes(resource.lines) : frozenJson ?? (resource.raw !== undefined ? jsonBytes(resource.raw) : linesBytes(resource.lines));
      files = [{ name: main, data }];
      {
        const images = exportImageReferences(resource.references ?? [], presentation);
        assets = images.length ? args.include_assets ? 'complete' : 'not-requested' : 'not-applicable';
        if (args.include_assets && images.length) {
          payloadBytes = data.length;
          const mappings = [];
          for (const [index, reference] of images.entries()) {
            if (reference.status !== 'available') { assets = 'partial'; mappings.push({ ...reference, relativePath: null }); continue; }
            try {
              const result = await exportImage(reference);
              const name = portableImagePath(parseResourceUri(reference.uri).route, index, presentation, result.mimeType);
              addFile({ name, data: result.image });
              mappings.push({ uri: reference.uri, relativePath: name, evidenceKind: result.evidenceKind, status: 'available' });
            } catch (caught) {
              const error = caught as DocumentError;
              if (ASSET_EXPORT_FAILURES.includes(error.code)) throw error;
              assets = 'partial'; mappings.push({ uri: reference.uri, relativePath: null, status: 'unavailable', reason: error.code ?? 'unavailable', message: error.message });
            }
          }
          addFile({ name: 'assets.json', data: jsonBytes({ schemaVersion: 4, resources: mappings }) });
          if (assets === 'partial') alerts = [...alerts, alert('OPTIONAL_ASSET_UNAVAILABLE', 'Some image resources could not be exported; assets.json records their status.')];
        }
      }
    } else if (ebookSourceHtml) {
      const parsed = await owner.service.derive('parse', { ...bound.args, page: undefined, parserFingerprint: state.recipe.backend ?? undefined, signal: args.signal });
      const raw = resource.raw as EbookDocument;
      const manifest = JSON.parse(parsed.artifacts['ebook-images.json']!.toString('utf8')) as EbookImageManifest;
      const { buildEbookHtmlExport } = await import('./ebook-export.js');
      const output = await buildEbookHtmlExport(raw, args.include_assets === false ? undefined : manifest, parsed.artifacts, owner.config, { signal: args.signal,
        renderImage: async (bytes, dependencies) => (await owner.service.renderEbookAsset(bytes, dependencies, args.signal)).image });
      for (const file of output.files) addFile({ name: file.name, data: file.bytes, encoding: /\.(?:html|json|css)$/.test(file.name) ? 'utf8' : 'binary' });
      main = output.main; representation = 'ebook-source-html-v4';
      assets = args.include_assets === false ? 'not-requested' : output.issues.some(issue => /IMAGE|FONT|RESOURCE|ASSET|STYLESHEET/.test(issue.code)) ? 'partial' : 'complete';
      const issues = new Map<string, { code: string; message: string; source: string; sections: Set<number> }>();
      for (const issue of output.issues) {
        const key = JSON.stringify([issue.code, issue.source, issue.message]);
        if (!issues.has(key)) issues.set(key, { ...issue, sections: new Set() });
        for (const section of issue.sections ?? [issue.section]) issues.get(key)!.sections.add(section);
      }
      alerts = [...alerts, ...[...issues.values()].map(issue => alert(issue.code, `${issue.message} Source: ${issue.source}; ${issue.sections.size} section(s). Details: export-manifest.json.`))];
    } else {
      main = format === 'markdown' ? 'document.md' : 'document.html';
      const includeAssets = args.include_assets ?? true;
      assets = includeAssets ? 'complete' : 'not-requested';
      const unavailableImages = (resource.references ?? []).filter(r => r.kind === 'image' && r.status !== 'available');
      if (includeAssets && unavailableImages.length) {
        assets = 'partial';
        if (isEbook(state.format)) {
          addFile({ name: 'assets.json', data: jsonBytes({ schemaVersion: 4, resources: unavailableImages.map(reference => ({ ...reference, relativePath: null })) }) });
          alerts.push(alert('OPTIONAL_ASSET_UNAVAILABLE', `${unavailableImages.length} ebook image/media resources have no pixel export; assets.json records their status. Source references and text alternatives remain in the reading and extracted structure.`));
        } else alerts.push(...unavailableImages.map(r => alert('OPTIONAL_ASSET_UNAVAILABLE', `${r.label}: ${r.reason}`)));
      }
      const imageReferences = [...new Map((resource.references ?? []).filter(r => r.kind === 'image' && r.status === 'available').map(r => [r.uri, r])).values()];
      const exportedImages: PortableImageAsset[] = [];
      if (includeAssets) for (const [index, reference] of imageReferences.entries()) {
        try {
          const result = await exportImage(reference);
          const routePath = parseResourceUri(reference.uri!).route;
          const name = portableImagePath(routePath, index, presentation, result.mimeType);
          addFile({ name, data: result.image });
          if (!presentation || reference.role !== 'evidence') {
            exportedImages.push({ route: routePath, name, label: reference.label, lines: reference.lines });
          }
        } catch (caught) {
          const e = caught as DocumentError;
          if (ASSET_EXPORT_FAILURES.includes(e.code)) throw e;
          assets = 'partial'; alerts.push(alert('OPTIONAL_ASSET_UNAVAILABLE', `${reference.label}: ${e.code ?? 'unavailable'}`));
        }
      }
      if (!imageReferences.length && !unavailableImages.length) assets = 'not-applicable';
      const body = await owner.portable(state, resource, format, exportedImages, args.signal);
      files.unshift({ name: main, data: Buffer.from(format === 'html' ? `<!doctype html><meta charset="utf-8"><title>Document export</title>\n${body}\n` : body) });
      representation = 'portable-structure-v4';
    }
    if (presentation && (args.include_assets ?? ['markdown', 'html'].includes(format))) {
      for (const file of tableMarkerFiles(owner, state, resource.references)) {
        addFile(file);
        if (assets === 'not-applicable') assets = 'complete';
      }
    }
  }
  checkedExportBytes(files.reduce((n, file) => n + file.data.length, 0), owner.config.maxArtifactBytes);
  aborted(args.signal);
  return { format, main, files, source: owner.sourceDto(state, bound.version), representation, selection,
    coverage: { selectedProcessingComplete: true, projectionComplete: true, assets,
      semanticQuality: resource && 'semanticQuality' in resource && resource.semanticQuality === 'known-loss'
        || resource && 'sourceAccounting' in resource && resource.sourceAccounting?.semanticQuality === 'known-loss'
        || alerts.some(a => a.code === 'KNOWN_LOSS' || a.code === 'EBOOK_EXPORT_SOURCE_HTML_UNAVAILABLE')
        ? 'known-loss' : 'not-verified' }, alerts: distinctLeafAlerts(alerts) };
}

function* tableMarkerFiles(owner: Pick<DocumentResources, 'registry'>, state: ResourceState, references: ResourceReference[]): Iterable<ExportFile> {
  const paths = new Set<string>();
  for (const reference of references) {
    if (reference.status !== 'available' || reference.kind !== 'grid' && reference.kind !== 'data') continue;
    const route = parseResourceUri(reference.uri).route;
    if (reference.kind === 'grid' && (reference.inline || reference.role === undefined) && route.endsWith('/grid.txt')) {
      paths.add(route);
      paths.add(route.replace(/grid\.txt$/, 'data.json'));
    } else if (reference.kind === 'data' && /^slides\/\d+\/(?:tables\/\d+\/(?:document\/)?data|figures\/\d+\/(?:document-)?meta)\.json$/.test(route)) {
      paths.add(route);
    }
  }
  for (const route of paths) {
    const resource = asText(state.resources[route]);
    owner.registry.verify(resource);
    yield { name: route, data: route.endsWith('.json') ? jsonBytes(resource.raw) : linesBytes(resource.lines) };
  }
}

function imageFigureHtml(image: PortableImageAsset): string {
  return `<figure><img src="${escapeHtml(image.name)}" alt="${escapeHtml(image.label)}"><figcaption>${escapeHtml(image.label)}</figcaption></figure>`;
}

function imageMarkdown(image: PortableImageAsset): string {
  return `![${image.label.replaceAll('[', '').replaceAll(']', '')}](${image.name})`;
}

function imageMarkerPattern(image: PortableImageAsset): RegExp {
  const figureRoute = image.route.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const figureNumber = /^body\/figures\/(\d+)\//u.exec(image.route)?.[1];
  const slideFigureNumber = /^slides\/\d+\/figures\/(\d+)\//u.exec(image.route)?.[1];
  const patterns = [`\\[(?:figure|equation preview) ${figureRoute}\\]`];
  if (figureNumber) patterns.push(`\\[(?:inline )?image ${figureNumber}(?:\\s+"[^"]*")?\\]`);
  if (slideFigureNumber) patterns.push(`\\[(?:figure|equation preview) ${slideFigureNumber}\\]`);
  return new RegExp(`(?<!\\\\)(?:${patterns.join('|')})`, 'u');
}

interface PortableTable {
  endLine: number;
  markup: string;
}

function renderPortableLines(lines: readonly string[], format: string, images: readonly PortableImageAsset[], tables: ReadonlyMap<number, PortableTable>): string {
  const byLine = new Map<number, PortableImageAsset[]>();
  const placed = new Set<PortableImageAsset>();
  for (const image of images) {
    const start = image.lines?.[0]?.start;
    if (start !== undefined && start >= 1 && start <= lines.length) {
      const list = byLine.get(start) ?? [];
      list.push(image);
      byLine.set(start, list);
    }
  }
  if (format === 'html') {
    const parts: string[] = [];
    let pending: string[] = [];
    const flush = () => {
      if (!pending.length) return;
      parts.push(`<pre>${escapeHtml(pending.join('\n'))}</pre>`);
      pending = [];
    };
    for (let index = 0; index < lines.length; index++) {
      const line = lines[index]!;
      const table = tables.get(index + 1);
      if (table) {
        flush();
        parts.push(table.markup);
        index = table.endLine - 1;
        continue;
      }
      const atLine = byLine.get(index + 1);
      if (!atLine?.length) {
        pending.push(line);
        continue;
      }
      const figures: string[] = [];
      let remaining = line;
      for (const image of atLine) {
        const pattern = imageMarkerPattern(image);
        if (pattern.test(remaining)) {
          remaining = remaining.replace(pattern, '').trim();
          figures.push(imageFigureHtml(image));
          placed.add(image);
        }
      }
      if (remaining) pending.push(remaining);
      if (figures.length) {
        flush();
        parts.push(...figures);
      }
    }
    flush();
    for (const image of images) if (!placed.has(image)) parts.push(imageFigureHtml(image));
    return parts.join('\n');
  }
  const outLines: string[] = [];
  for (let index = 0; index < lines.length; index++) {
    const table = tables.get(index + 1);
    if (table) {
      outLines.push('', table.markup, '');
      index = table.endLine - 1;
      continue;
    }
    let line = lines[index]!;
    const atLine = byLine.get(index + 1);
    const trailing: string[] = [];
    if (atLine?.length) {
      for (const image of atLine) {
        const pattern = imageMarkerPattern(image);
        if (pattern.test(line)) {
          line = line.replace(pattern, () => imageMarkdown(image));
          placed.add(image);
        } else {
          trailing.push(imageMarkdown(image));
          placed.add(image);
        }
      }
    }
    outLines.push(escapePortableMarkdown(line));
    for (const item of trailing) outLines.push('', item, '');
  }
  const trailingImages = images.filter(image => !placed.has(image)).map(image => `\n\n${imageMarkdown(image)}\n`).join('');
  return `${outLines.join('\n')}\n${trailingImages}`;
}

export async function portableResource(
  owner: Pick<DocumentResources, 'config' | 'registry'>,
  state: ResourceState,
  resource: TextResource,
  format: string,
  images: readonly PortableImageAsset[] = [],
  signal?: AbortSignal,
) {
  const raw = resource.raw as ExtractedStructure | undefined;
  const targetFormat = format === 'markdown' ? 'markdown' : 'html';
  if (raw?.data?.table_cells) {
    const body = targetFormat === 'markdown' && canRenderTableAsMarkdown(raw as TableIR)
      ? tableMarkdown(raw as TableIR) : tableHtml(raw!);
    const tail = images.map(image => targetFormat === 'html' ? `\n${imageFigureHtml(image)}` : `\n\n${imageMarkdown(image)}\n`).join('');
    return body + tail;
  }
  if (raw?.sheets) {
    const body = exportWorkbookPortable(raw as WorkbookIR, {
      ...owner.config.grid, selection: (raw as WorkbookIR).selection, maxRangeCells: owner.config.maxRangeCells,
      maxExportBytes: owner.config.maxArtifactBytes,
    }, targetFormat);
    const tail = images.map(image => targetFormat === 'html' ? `\n${imageFigureHtml(image)}` : `\n\n${imageMarkdown(image)}\n`).join('');
    return body + tail;
  }
  const tables = new Map<number, PortableTable>();
  const tableBlocks = new Map((resource.blocks ?? []).filter(block => block.mapping?.startsWith('source-table-'))
    .map(block => [block.startLine, block]));
  for (const reference of resource.references ?? []) {
    if (reference.kind !== 'grid' || !reference.uri) continue;
    const block = tableBlocks.get(reference.lines?.[0]?.start ?? 0);
    if (!block || tables.has(block.startLine)) continue;
    const route = parseResourceUri(reference.uri).route;
    const table = state.resources[route];
    if (!table || table.type === 'image') continue;
    const evidence = state.resources[route.replace(/\/grid\.txt$/, '/data.json')];
    const tableRaw = (table.raw ?? (evidence?.type !== 'image' && evidence?.ebookEvidence
      ? await readEbookRaw(owner.registry, state, evidence.ebookEvidence, signal) : undefined)) as TableIR | undefined;
    if (!tableRaw?.data?.table_cells) continue;
    const marker = resource.lines[block.startLine - 1]!;
    const context = /structure unverified|view="image"|visual only|image cells?|overlay/u.test(marker)
      ? marker.replace(/^\[table [^;]+; /u, '[table ') : undefined;
    const html = targetFormat === 'html' || !canRenderTableAsMarkdown(tableRaw);
    const body = html ? tableHtml(tableRaw) : tableMarkdown(tableRaw);
    const markup = targetFormat === 'html'
      ? `<section>${context ? `<p>${escapeHtml(context)}</p>` : ''}${body}</section>`
      : `${context ? `${escapePortableMarkdown(context)}\n\n` : ''}${body}`;
    tables.set(block.startLine, { endLine: block.endLine, markup });
  }
  return renderPortableLines(resource.lines, targetFormat, images, tables);
}
