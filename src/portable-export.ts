import type { ServiceArgs } from './service-types.js';
import { imageExtension } from './image-delivery.js';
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
import { isEbook, isPresentation, isWord, isWorkbook } from './document-formats.js';
import type { EbookDocument } from './ebook-parser.js';
import type { EbookImageManifest } from './ebook-images.js';
import { exportEbookEvidence, readEbookRaw } from './ebook-evidence.js';
import { alert, asText, escapeHtml, fail, label, linesBytes } from './resource-projection-utils.js';
import type { DocumentResources } from './document-resources.js';
import { slideReadingIndex } from './resource-binding.js';
import { workbookDetail, workbookDetailRoute } from './workbook-resources.js';
import { tableHtml } from './resource-projection.js';
import { prepareSlideExport, slideExportImage } from './pptx-export.js';

type PortableExport = Pick<DocumentResources,
  'bind' | 'config' | 'ensureSlide' | 'ensureUnit' | 'materializeEbookText' | 'pdf'
  | 'portable' | 'registry' | 'render' | 'service' | 'sourceDto' | 'word'>;

const escapeMarkdown = (value: unknown) => String(value).replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');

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

export async function prepareBundleExport(owner: PortableExport, args: ServiceArgs): Promise<PreparedBundleExport> {
  if (args.resourceUri && parseResourceUri(args.resourceUri).recalculate) fail('INVALID_ARGUMENT', 'Read the recalculation URI first, then export the returned frozen result URI.');
  const format = args.exportFormat;
  if (!format) fail('INVALID_ARGUMENT', 'Unsupported export format.');
  if (!['text', 'markdown', 'html', 'json', 'csv', 'tsv', 'png', 'source'].includes(format)) fail('INVALID_ARGUMENT', 'Unsupported export format.');
  if (args.resourceUri && (args.pages !== undefined || args.selection?.sheet || args.selection?.range)) fail('INVALID_ARGUMENT', 'A resource URI already selects its content.');
  if (args.include_assets !== undefined && !['text', 'markdown', 'html', 'json'].includes(format)) fail('INVALID_ARGUMENT', 'include_assets applies only to text, markdown, html and json.');
  if (args.pages !== undefined && args.selection?.sheet) fail('INVALID_ARGUMENT', 'pages and sheet/range are mutually exclusive.');
  const bound = await owner.bind({ ...args, intent: format === 'png' ? 'image' : 'text' });
  args = bound.args;
  if (isEbook(args.format) && (args.pages !== undefined || format === 'png' && !args.resourceUri)) fail('PAGE_TEXT_UNAVAILABLE', 'Ebooks have no fixed physical page numbers. Export without pages, or export an embedded image URI as PNG.');
  if (args.pages !== undefined && format !== 'png' && args.format !== 'pdf' && !isPresentation(args.format)) fail('PAGE_TEXT_UNAVAILABLE', 'This native format has no physical page text mapping; use PNG print pages or structural selection.');
  const delimited = format === 'csv' || format === 'tsv';
  if (isWord(args.format)) return owner.word.export(bound, args.resourceUri ? parseResourceUri(args.resourceUri).route : 'reading.txt');
  if (delimited && (args.format === 'pdf' || !args.resourceUri && !isWorkbook(args.format))) fail('INVALID_ARGUMENT', DELIMITED_SOURCE);
  if (args.format === 'pdf' && format !== 'png') return owner.pdf.export(bound, args.resourceUri ? parseResourceUri(args.resourceUri).route : 'reading.txt');
  if (format === 'source') fail('INVALID_ARGUMENT', 'Source export is available for Word resources.');
  let state = bound.state;
  let route = args.resourceUri ? parseResourceUri(args.resourceUri).route : 'reading.txt';
  let resource: PublishedResource | undefined = state.resources[route]; let files: ExportFile[] = [], main: string | null = null;
  owner.registry.verify(resource);
  let payloadBytes = 0;
  const addFile = (file: ExportFile) => {
    payloadBytes = checkedExportBytes(payloadBytes + file.data.length, owner.config.maxArtifactBytes);
    files.push(file);
  };
  if (!resource && isWorkbook(state.format) && workbookDetailRoute.test(route)) resource = await workbookDetail(owner, state, route);
  let selection = resource?.selection ?? label(state.format, undefined, state.recipe.selection);
  let representation = (resource && 'representation' in resource ? resource.representation : undefined) ?? 'page-local-reading-v4';
  let alerts: ResourceAlert[] = [];
  let assets: BundleCoverage['assets'] = 'not-applicable';
  if (format === 'png') {
    if (args.resourceUri || args.selection?.range) {
      const result = await owner.render(args);
      alerts.push(...(result.alerts ?? []));
      addFile({ name: 'image.png', data: result.image, width: result.width, height: result.height });
    } else {
      if (args.pages === undefined) fail('PAGE_REQUIRED', 'PNG document export requires an explicit pages selection.');
      const selected = args.pages === 'all' ? null : parsePages(args.pages, owner.config.maxDocumentPages);
      const first = await owner.render({ ...args, page: selected?.[0] ?? 1 });
      const pages = selected ?? allImagePages(first.pageCount, owner.config.maxDocumentPages);
      if (pages.some(page => page > (first.pageCount ?? 0))) fail('PAGE_OUT_OF_RANGE', 'The export selects an unavailable page.');
      for (const page of pages) {
        const result = page === first.page ? first : await owner.render({ ...args, page });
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
      else if (resource.rawArtifact) frozenJson = await owner.registry.bytes(state, resource.rawArtifact);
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
        resource = await owner.materializeEbookText(state, resource, !evidence && format !== 'text', undefined, args.signal);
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
      return owner.render({ ...args, imageOutput: 'attachment', resourceUri: reference.uri ?? undefined, selection: undefined });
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
              const name = presentation ? parseResourceUri(reference.uri).route : `assets/image-${index}.${imageExtension(result.mimeType ?? 'image/png')}`;
              addFile({ name, data: result.image });
              if (format === 'text' && !presentation) {
                files[0]!.data = Buffer.from(files[0]!.data.toString().replaceAll(reference.uri, name));
              }
              mappings.push({ uri: reference.uri, relativePath: name, evidenceKind: result.evidenceKind, status: 'available' });
            } catch (caught) {
              const error = caught as DocumentError;
              if (['FS_ABORTED', 'DOCUMENT_TOO_LARGE'].includes(error.code)) throw error;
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
      let body = await owner.portable(state, resource, format);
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
      if (includeAssets) for (const [index, reference] of imageReferences.entries()) {
        try {
          const result = await exportImage(reference);
          const name = presentation ? parseResourceUri(reference.uri).route : `assets/image-${index}.${imageExtension(result.mimeType ?? 'image/png')}`;
          addFile({ name, data: result.image });
          body += format === 'html' ? `\n<figure><img src="${name}" alt="${escapeHtml(reference.label)}"><figcaption>${escapeHtml(reference.label)}</figcaption></figure>` : `\n\n![${reference.label.replaceAll('[', '').replaceAll(']', '')}](${name})\n`;
          if (!presentation) body = body.replaceAll(reference.uri!, name);
        } catch (caught) {
          const e = caught as DocumentError;
          if (['FS_ABORTED', 'DOCUMENT_TOO_LARGE'].includes(e.code)) throw e;
          assets = 'partial'; alerts.push(alert('OPTIONAL_ASSET_UNAVAILABLE', `${reference.label}: ${e.code ?? 'unavailable'}`));
        }
      }
      if (!imageReferences.length && !unavailableImages.length) assets = 'not-applicable';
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
  return { format, main, files, source: owner.sourceDto(state), representation, selection,
    coverage: { selectedProcessingComplete: true, projectionComplete: true, assets,
      semanticQuality: resource && 'semanticQuality' in resource && resource.semanticQuality === 'known-loss'
        || resource && 'sourceAccounting' in resource && resource.sourceAccounting?.semanticQuality === 'known-loss'
        || alerts.some(a => a.code === 'KNOWN_LOSS' || a.code === 'EBOOK_EXPORT_SOURCE_HTML_UNAVAILABLE')
        ? 'known-loss' : 'not-verified' }, alerts: distinctLeafAlerts(alerts) };
}

function* tableMarkerFiles(owner: Pick<DocumentResources, 'registry'>, state: ResourceState, references: ResourceReference[]): Iterable<ExportFile> {
  const paths = new Set<string>();
  for (const reference of references) {
    if (reference.kind !== 'grid' || reference.status !== 'available' || !reference.inline && reference.role !== undefined) continue;
    const route = parseResourceUri(reference.uri).route;
    if (!route.endsWith('/grid.txt') || paths.has(route)) continue;
    const grid = asText(state.resources[route]);
    owner.registry.verify(grid);
    yield { name: route, data: linesBytes(grid.lines) };
    paths.add(route);
    const dataRoute = route.replace(/grid\.txt$/, 'data.json');
    const data = asText(state.resources[dataRoute]);
    owner.registry.verify(data);
    yield { name: dataRoute, data: jsonBytes(data.raw) };
  }
}

export async function portableResource(owner: Pick<DocumentResources, 'config'>, state: ResourceState, resource: TextResource, format: string) {
  const raw = resource.raw as ExtractedStructure | undefined;
  if (raw?.data?.table_cells) return tableHtml(raw!);
  if (raw?.sheets) return exportWorkbookPortable(raw as WorkbookIR, {
    ...owner.config.grid, selection: (raw as WorkbookIR).selection, maxRangeCells: owner.config.maxRangeCells,
    maxExportBytes: owner.config.maxArtifactBytes,
  });
  let text = resource.lines.join('\n');
  const htmlTables = [];
  for (const reference of resource.references ?? []) {
    if (reference.kind !== 'grid') continue;
    if (!reference.uri) continue;
    const table = state.resources[parseResourceUri(reference.uri).route];
    if (!table || table.type === 'image') continue;
    if ((table.raw as TableIR | undefined)?.data?.table_cells) htmlTables.push(`<section><h2>${escapeHtml(reference.label)}</h2>${tableHtml(table.raw as TableIR)}</section>`);
    else text += `\n\n[Full table: ${reference.label}]\n${table.lines.join('\n')}`;
  }
  return format === 'html' ? `<pre>${escapeHtml(text)}</pre>\n${htmlTables.join('\n')}` : `${escapeMarkdown(text)}\n${htmlTables.join('\n')}`;
}
