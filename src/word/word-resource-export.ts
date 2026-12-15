import type { BoundResource, ExportFile, ImageResource, PreparedExport, ResourceAlert, ResourceReference, ResourceRenderResult, ResourceState, SourceDto, TextResource } from '../resource-types.js';
import type { ExtractExportFormat } from '../export/types.js';
import { ExportAssetCollector, joinAssetLink } from '../export/assets.js';
import { defaultMainFileName, safeExportStem } from '../export/capabilities.js';
import type { TableIR } from '../grid-types.js';
import { exportDelimited } from '../grid.js';
import type { WordGraph, WordObject, WordProjectionOptions } from './word-types.js';
import { exportWordGraph, prepareWordPortableExport, projectWordCoverage, projectWordResource, wordResourceProjector } from './word-projector.js';
import { hasSourceXml } from './word-source-xml.js';
import { hash, jsonBytes, parseResourceUri } from '../resource-registry.js';
import { DocumentError } from '../errors.js';
import { checkedExportBytes } from '../export-options.js';
import { compactWordEvidence, compactWordSourceMap, wordOriginalFieldBindings, wordReadingJson } from './word-export.js';
import { legacyFieldResource, type LegacyFieldEvidence, type LegacyFieldInventory } from './word-legacy-fields.js';
import { distinctLeafAlerts, publicAlerts } from '../reading-facts.js';
import { escapeHtml } from '../resource-projection-utils.js';
import { escapePortableMarkdown, renderPlainHtmlDocument } from '../portable-text.js';

export interface WordLegacyObjectEvidence {
  sourceId: string;
  route: string;
  locator?: Record<string, unknown>;
  embeddedSources?: unknown[];
  embeddedMath?: { text?: string; path?: string; status?: string; code?: string; message?: string; diagnostics?: Record<string, unknown>[] }[];
}

export interface WordExportHost {
  maxArtifactBytes: number;
  resource(bound: BoundResource, route: string): Promise<{ state: ResourceState; resource: TextResource; verifiedGraph?: WordGraph }>;
  graph(state: ResourceState, artifact?: string): Promise<WordGraph>;
  binaryRoute(route: string): string;
  binaryOptions(state: ResourceState): WordProjectionOptions;
  options(state: ResourceState): WordProjectionOptions;
  withSourceXml(state: ResourceState, graph: WordGraph, options: WordProjectionOptions, objects: WordObject[], signal?: AbortSignal): Promise<WordProjectionOptions>;
  savedPreview(bound: BoundResource, state: ResourceState, graph: WordGraph, route: string, item: TextResource | ImageResource | null, output: 'png' | 'attachment'): Promise<ResourceRenderResult>;
  render(bound: BoundResource, route: string, output?: 'png' | 'attachment'): Promise<ResourceRenderResult>;
  current(bound: BoundResource, checkpoint: string): Promise<void>;
  pinnedUri(bound: BoundResource, route: string): string;
  evidenceParts(state: ResourceState, graph: WordGraph, parts: string[], signal?: AbortSignal): Promise<{ sha256?: string; bytes: Map<string, Buffer> } | undefined>;
  registryBytes(state: ResourceState, name: string): Promise<Buffer>;
  sourceDto(state: ResourceState, version?: number): SourceDto;
}

export interface WordExportOptions {
  format: ExtractExportFormat;
  includeAssets: boolean;
  includeEvidence: boolean;
  assetLinkPrefix: string;
  evidenceLinkPrefix?: string;
}

function fail(code: string, message: string): never {
  throw new DocumentError(`DOCUMENT_${code}`, message);
}

async function exportWordDelimited(
  host: WordExportHost,
  bound: BoundResource,
  state: ResourceState,
  route: string,
  projectionRoute: string,
  projectionOptions: WordProjectionOptions,
  resource: TextResource,
  graph: WordGraph | undefined,
  format: 'csv' | 'tsv',
  main: string,
  includeEvidence: boolean,
  alerts: ResourceAlert[],
): Promise<PreparedExport> {
  let table: TableIR | undefined;
  const tableData = (value: TextResource | null) => {
    const raw = value?.raw as (TableIR & { table?: TableIR }) | undefined;
    return raw?.data?.table_cells ? raw : raw?.table;
  };
  const fromResource = tableData(resource);
  if (fromResource?.data?.table_cells) {
    table = fromResource;
  } else if (graph) {
    const ownerRoute = projectionRoute.replace(/\/(?:grid\.txt|reading\.txt|data\.json|table\.html)$/, '');
    const tableObj = graph.objects.find(object => object.route === ownerRoute && (object.kind === 'table'
      || object.kind === 'drawing' && object.attributes.drawingKind === 'chart'));
    if (tableObj) {
      const projected = projectWordResource(graph, `${tableObj.route}/grid.txt`, projectionOptions) as TextResource | null;
      const candidate = tableData(projected);
      if (candidate?.data?.table_cells) table = candidate;
    }
  }
  if (!table?.data?.table_cells?.length) {
    fail('INVALID_ARGUMENT', 'CSV/TSV export for Word documents requires a single table or chart resource URI (such as body/tables/1/grid.txt or body/drawings/1/grid.txt).');
  }
  const cells = table.data.table_cells;
  const numRows = table.data.num_rows ?? cells.reduce((max, cell) => Math.max(max, (cell.start_row_offset_idx ?? 0) + (cell.row_span ?? 1)), 0);
  const numCols = table.data.num_cols ?? cells.reduce((max, cell) => Math.max(max, (cell.start_col_offset_idx ?? 0) + (cell.col_span ?? 1)), 0);
  const sizedTable: TableIR = { ...table, data: { ...table.data, num_rows: numRows, num_cols: numCols } };
  const output = exportDelimited(sizedTable, format === 'csv' ? ',' : '\t', { maxExportBytes: host.maxArtifactBytes });
  const evidenceFiles: ExportFile[] = includeEvidence
    ? [{ name: 'semantics.json', data: output.semanticsBytes ?? jsonBytes(output.metadata), encoding: 'utf8' }]
    : [];
  checkedExportBytes(output.bytes.length + evidenceFiles.reduce((n, f) => n + f.data.length, 0), host.maxArtifactBytes);
  await host.current(bound, 'export-return');
  return {
    format,
    category: 'extract',
    source: host.sourceDto(state, bound.version),
    representation: 'delimited-stored-values-v4',
    selection: route,
    defaultFileName: main,
    main,
    mainFiles: [{ name: main, data: output.bytes, encoding: 'utf8' }],
    assetFiles: [],
    assetRecords: [],
    evidenceFiles,
    coverage: {
      selectedProcessingComplete: true,
      projectionComplete: true,
      assets: 'not-applicable',
      semanticQuality: alerts.some(a => a.code === 'KNOWN_LOSS') ? 'known-loss' : 'not-verified',
    },
    alerts: distinctLeafAlerts(alerts),
  };
}

async function collectWordImageAssets(
  host: WordExportHost,
  bound: BoundResource,
  state: ResourceState,
  graph: WordGraph | undefined,
  originalBinary: boolean,
  localEvidence: ((route: string) => TextResource | ImageResource | null) | undefined,
  refs: readonly ResourceReference[],
  evidenceScope: WordGraph | undefined,
  includeAssets: boolean,
  collector: ExportAssetCollector,
  links: Map<string, string>,
  alerts: ResourceAlert[],
): Promise<PreparedExport['coverage']['assets']> {
  let assetsCoverage: PreparedExport['coverage']['assets'] = refs.length ? (includeAssets ? 'complete' : 'not-requested') : 'not-applicable';

  if (includeAssets && refs.length) {
    for (const ref of refs) {
      if (!ref.uri) {
        assetsCoverage = 'partial';
        collector.addUnavailable({ label: ref.label, reason: ref.reason ?? 'unavailable' });
        continue;
      }
      try {
        const imageRoute = parseResourceUri(ref.uri).route;
        const rendered = localEvidence && !imageRoute.startsWith('layout/')
          ? await host.savedPreview(bound, state, graph!, imageRoute, localEvidence(originalBinary ? host.binaryRoute(imageRoute) : imageRoute), 'attachment')
          : await host.render(bound, imageRoute, 'attachment');
        const added = collector.addBinary(rendered.image, rendered.mimeType ?? 'image/png', {
          sourceUri: ref.uri,
          sourceRoute: imageRoute,
          label: ref.label,
          evidenceKind: rendered.evidenceKind,
        });
        links.set(ref.uri, added.linkPath);
        alerts.push(...(rendered.alerts ?? []));
      } catch (error) {
        if (bound.args.signal?.aborted) throw error;
        const failure = error as DocumentError;
        assetsCoverage = 'partial';
        collector.addUnavailable({
          sourceUri: ref.uri,
          label: ref.label,
          reason: failure.code ?? 'DOCUMENT_RENDER_FAILED',
          message: failure.message,
        });
        alerts.push({
          code: 'WORD_PREVIEW_EXPORT_FAILED',
          severity: 'warning',
          message: `${ref.uri}: ${failure.code ?? 'DOCUMENT_RENDER_FAILED'}: ${failure.message}`,
        });
      }
    }
  }

  const missingPreviews = evidenceScope?.objects?.filter(object => ['picture', 'object', 'ole'].includes(object.kind)
    && object.attributes.excludedFromDefault !== true
    && !evidenceScope.representations.some(rep => (rep.ownerId ?? rep.sourceId) === object.sourceId
      && rep.admission === 'accepted' && (rep.kind === 'static-image' || rep.role === 'preview'))) ?? [];
  if (missingPreviews.length) {
    assetsCoverage = includeAssets ? 'partial' : 'not-requested';
    for (const object of missingPreviews) {
      collector.addUnavailable({
        sourceRoute: object.route,
        label: object.sourceId,
        reason: 'No static preview was extracted.',
      });
    }
    if (includeAssets) {
      alerts.push({
        code: 'WORD_SOURCE_PREVIEW_UNAVAILABLE',
        severity: 'warning',
        message: `${missingPreviews.length} source image/object previews could not be extracted.`,
      });
    }
  }
  if (!includeAssets && refs.length > 0) {
    alerts.push({
      code: 'ASSETS_OMITTED',
      severity: 'info',
      count: refs.length,
      message: `${refs.length} image asset(s) were not exported.`,
    });
  }
  return assetsCoverage;
}

async function collectWordEvidenceFiles(
  host: WordExportHost,
  bound: BoundResource,
  state: ResourceState,
  route: string,
  originalBinary: boolean,
  graph: WordGraph | undefined,
  graphArtifact: string | undefined,
  resource: TextResource,
  whole: WordGraph | undefined,
  bindingScope: WordGraph | undefined,
  evidenceScope: WordGraph | undefined,
  evidenceRefs: readonly { ref: ResourceReference; path: string }[],
  evidenceLinkPrefix: string,
  localEvidence: ((route: string) => TextResource | ImageResource | null) | undefined,
  xmlObjects: ReadonlyMap<string, WordObject>,
  localXml: (owner: string) => string | undefined,
  withSourceFile: (owner: string, data: unknown) => unknown,
  evidenceFiles: ExportFile[],
  links: Map<string, string>,
  alerts: ResourceAlert[],
): Promise<void> {
  const fieldBindings = bindingScope && wordOriginalFieldBindings(bindingScope, route);
  if (fieldBindings) evidenceFiles.push({ name: 'original-field-bindings.json', data: jsonBytes(fieldBindings), encoding: 'utf8' });
  if (graphArtifact || route.startsWith('binary/storages/') || route.startsWith('binary/fields/')) {
    const accounting = evidenceScope
      ? evidenceScope.coverage?.accountingBasis === 'projected-source-responsibility'
        ? evidenceScope.coverage : projectWordCoverage(evidenceScope, host.options(state))
      : { scope: route, unit: 'resource', semanticFidelity: 'not-proven' };
    evidenceFiles.push(
      { name: 'issues.json', data: jsonBytes(evidenceScope?.issues ?? publicAlerts(resource.alerts)), encoding: 'utf8' },
      { name: 'coverage.json', data: jsonBytes(accounting), encoding: 'utf8' },
    );
    const embeddedSources: Record<string, unknown>[] = [];
    const embeddedPayloads = new Map<string, string>();
    const sourceObjects = (evidenceScope?.objects ?? []).map(object => ({
      sourceId: object.sourceId, route: object.route, locator: object.locator, attributes: object.attributes,
    }));
    const legacy = whole?.legacy as { objects?: WordLegacyObjectEvidence[]; fieldEvidence?: LegacyFieldInventory; originalSha256?: string } | undefined;
    if (legacy?.fieldEvidence) evidenceFiles.push({ name: 'legacy-field-evidence.json', data: jsonBytes(legacy.fieldEvidence), encoding: 'utf8' });
    if (legacy?.objects?.some(object => object.embeddedMath?.length)) {
      evidenceFiles.push({
        name: 'legacy-storage-evidence.json',
        data: jsonBytes({
          scope: 'original-doc-storage-evidence',
          originalSha256: legacy.originalSha256,
          liveUsage: 'unverified',
          bodyMapping: 'unknown',
          objects: legacy.objects.map(object => ({
            ...object,
            embeddedSources: object.embeddedSources?.map(source => { const { data, ...metadata } = source as Record<string, unknown>; return metadata; }),
          })),
        }),
        encoding: 'utf8',
      });
      for (const object of legacy.objects) {
        sourceObjects.push({ sourceId: object.sourceId, route: object.route, locator: object.locator ?? {}, attributes: { embeddedSources: object.embeddedSources ?? [] } });
      }
    }
    if (route.startsWith('binary/storages/') && resource.raw && typeof resource.raw === 'object') {
      const raw = resource.raw as WordLegacyObjectEvidence;
      if (raw.sourceId && raw.route && Array.isArray(raw.embeddedSources)) {
        sourceObjects.push({ sourceId: raw.sourceId, route: raw.route, locator: raw.locator ?? {}, attributes: { embeddedSources: raw.embeddedSources } });
      }
    }
    if (route.startsWith('binary/fields/') && resource.raw && typeof resource.raw === 'object') {
      const raw = resource.raw as LegacyFieldEvidence & Partial<LegacyFieldInventory>;
      for (const field of Array.isArray(raw.entries) ? raw.entries : [raw]) {
        if (field.sourceId && field.route && Array.isArray(field.embeddedSources)) {
          sourceObjects.push({ sourceId: field.sourceId, route: field.route, locator: field.locator ?? {}, attributes: { embeddedSources: field.embeddedSources } });
        }
      }
    }
    const packageParts = graph
      ? await host.evidenceParts(state, graph, sourceObjects.flatMap(object => Array.isArray(object.attributes.embeddedSources)
        ? object.attributes.embeddedSources.flatMap(source => source?.encoding === 'package-part' && typeof source.part === 'string' ? [source.part as string] : []) : []), bound.args.signal)
      : undefined;
    for (const object of sourceObjects) {
      const sources = object.attributes.embeddedSources;
      if (!Array.isArray(sources)) continue;
      for (const [index, source] of sources.entries()) {
        if (!source || typeof source !== 'object') continue;
        const { data, ...metadata } = source as Record<string, unknown>;
        const item: Record<string, unknown> = { sourceId: object.sourceId, route: object.route, locator: object.locator, ...metadata };
        embeddedSources.push(item);
        try {
          let payload: Buffer;
          if (metadata.encoding === 'base64' && typeof data === 'string') {
            payload = Buffer.from(data, 'base64');
            if (payload.toString('base64') !== data) throw new Error('Embedded source base64 is invalid.');
          } else if (metadata.encoding === 'package-part' && typeof metadata.part === 'string') {
            const part = metadata.packageSha256 === packageParts?.sha256 ? packageParts?.bytes.get(metadata.part) : undefined;
            if (!part) throw new Error('The embedded part cannot be read from the stored source package.');
            payload = part;
          } else {
            throw new Error(String(metadata.reason ?? 'Exact embedded bytes are available only in the identified source package.'));
          }
          if (payload.length !== metadata.bytes || hash(payload) !== metadata.sha256) {
            throw new Error('Embedded source bytes do not match their declared size or SHA-256.');
          }
          let name = embeddedPayloads.get(String(metadata.sha256));
          if (!name) {
            name = `embedded/${object.route}/embedded-${index + 1}.bin`;
            evidenceFiles.push({ name, data: payload, encoding: 'binary' });
            embeddedPayloads.set(String(metadata.sha256), name);
          }
          item.relativePath = name;
          item.status = 'available';
        } catch (caught) {
          item.status = 'unavailable';
          item.error = (caught as Error).message;
          alerts.push({
            code: 'WORD_EMBEDDED_SOURCE_EXPORT_FAILED',
            severity: 'warning',
            message: `${object.route}: ${String(metadata.part ?? metadata.path)}: ${String(item.error)}`,
          });
        }
      }
    }
    if (embeddedSources.length) evidenceFiles.push({ name: 'embedded-sources.json', data: jsonBytes(embeddedSources), encoding: 'utf8' });
  }
  for (const { ref, path } of evidenceRefs) {
    const name = `objects/${path}`;
    try {
      const item = path.startsWith('binary/fields/') || path.startsWith('binary/storages/')
        ? (await host.resource(bound, path)).resource
        : localEvidence?.(originalBinary ? host.binaryRoute(path) : path) ?? null;
      if (!item || item.type === 'image') throw new Error('No local text evidence exists for this reference.');
      let data: Buffer;
      const selectedRoute = originalBinary ? host.binaryRoute(path) : path;
      if (path.endsWith('.json')) {
        data = jsonBytes(selectedRoute.endsWith('/data.json')
          ? withSourceFile(selectedRoute.slice(0, -'/data.json'.length), item.raw ?? { lines: item.lines })
          : item.raw ?? { lines: item.lines });
      } else if (path.endsWith('.xml')) {
        const raw = item.raw as { text?: unknown } | undefined;
        if (typeof raw?.text !== 'string') throw new Error('The source XML fragment is unavailable.');
        data = Buffer.from(raw.text);
      } else {
        data = Buffer.from(item.lines.join('\n') + '\n');
      }
      if (path.endsWith('/recovery.txt')) {
        const object = xmlObjects.get(selectedRoute.slice(0, -'/recovery.txt'.length));
        const xml = object && localXml(object.route);
        if (object && xml !== undefined) {
          const sourceName = `objects/${object.route}/source.xml`;
          if (!evidenceFiles.some(file => file.name === sourceName)) evidenceFiles.push({ name: sourceName, data: Buffer.from(xml), encoding: 'utf8' });
          data = Buffer.concat([Buffer.from(`Local source fragment: source.xml (reserialized XML; original location: ${JSON.stringify(object.locator)})\n`), data]);
        }
      }
      if (!evidenceFiles.some(file => file.name === name)) evidenceFiles.push({ name, data, encoding: 'utf8' });
      links.set(ref.uri!, joinAssetLink(evidenceLinkPrefix, name));
    } catch (caught) {
      const failure = caught as Error;
      const diagnostic = { status: 'unavailable', message: failure.message, sourceResource: ref.uri, source: state.source.sourcePath };
      const data = path.endsWith('.json')
        ? jsonBytes(diagnostic)
        : Buffer.from(path.endsWith('.xml')
          ? `<docio-diagnostic status="unavailable"><message>${escapeHtml(failure.message)}</message><source>${escapeHtml(ref.uri!)}</source></docio-diagnostic>\n`
          : `Evidence export failed: ${failure.message}\nOriginal resource: ${ref.uri}\nSource: ${state.source.sourcePath}\n`);
      evidenceFiles.push({ name, data, encoding: 'utf8' });
      links.set(ref.uri!, joinAssetLink(evidenceLinkPrefix, name));
      alerts.push({ code: 'WORD_EVIDENCE_EXPORT_FAILED', severity: 'warning', message: `${ref.uri}: ${failure.message}` });
    }
  }
}

export async function exportWordContent(
  host: WordExportHost,
  bound: BoundResource,
  route: string,
  options: WordExportOptions,
): Promise<PreparedExport> {
  const { format, includeAssets, includeEvidence, assetLinkPrefix, evidenceLinkPrefix = 'evidence' } = options;
  const selected = await host.resource(bound, route);
  const state = selected.state;
  const resource = selected.resource;
  const alerts: ResourceAlert[] = [...resource.alerts];
  const originalBinary = route.startsWith('binary/');
  const graphArtifact = originalBinary ? state.word?.binaryGraphArtifact : state.word?.graphArtifact;
  const graph = graphArtifact ? selected.verifiedGraph ?? await host.graph(state, graphArtifact) : undefined;
  const projectionRoute = originalBinary ? host.binaryRoute(route) : route;
  const projectionOptions = originalBinary ? host.binaryOptions(state) : host.options(state);
  const sourceName = state.source.embedding?.filename ?? bound.source.path;
  const title = safeExportStem(sourceName);
  const main = defaultMainFileName(format, sourceName, state.format);

  if (format === 'csv' || format === 'tsv') {
    return exportWordDelimited(host, bound, state, route, projectionRoute, projectionOptions, resource, graph, format, main, includeEvidence, alerts);
  }

  const targetFormat = format === 'html' || format === 'markdown' ? format : 'text';
  const portableSession = graph ? prepareWordPortableExport(graph, projectionRoute, projectionOptions) : null;
  const whole = graph && ['reading.txt', 'body/reading.txt', 'data.json'].includes(projectionRoute)
    ? portableSession
      ? { ...portableSession.raw, exportProjection: { ...portableSession.raw.exportProjection as Record<string, unknown>, scope: 'document' } }
      : exportWordGraph(graph)
    : undefined;
  const local = graph && !whole && !portableSession ? projectWordResource(graph, projectionRoute, projectionOptions) as TextResource | null : undefined;
  const ownerRoute = route.slice(0, route.lastIndexOf('/'));
  const scoped = portableSession?.raw
    ?? (graph && (graph.objects.some(o => o.route === ownerRoute) || graph.stories.some(s => s.route === ownerRoute))
      ? exportWordGraph(graph, route) : undefined);
  const evidenceScope = portableSession?.raw ?? scoped ?? whole
    ?? (graph && ['issues.txt', 'diagnostics.json', 'source-map.json', 'review/changes.json'].includes(projectionRoute)
      ? graph : undefined);
  const plainText = resource.lines.join('\n');
  let mainData: Buffer = format === 'json'
    ? (portableSession && !route.endsWith('.json')
      ? Buffer.alloc(0)
      : jsonBytes(whole ?? (portableSession ? projectWordResource(graph!, projectionRoute, projectionOptions) as TextResource | null : local)?.raw ?? resource.raw ?? { text: resource.lines }))
    : portableSession
      ? Buffer.alloc(0)
      : Buffer.from(format === 'html'
        ? renderPlainHtmlDocument(plainText, title)
        : format === 'markdown'
          ? `${escapePortableMarkdown(plainText)}\n`
          : `${plainText}\n`);

  const evidenceFiles: ExportFile[] = [];
  const references = [...new Map((portableSession?.references ?? resource.references).map(ref => [ref.uri ?? ref.label, ref])).values()];
  const refs = references.filter(r => r.kind === 'image');
  const collector = new ExportAssetCollector(host.maxArtifactBytes, assetLinkPrefix);
  const links = new Map<string, string>();

  const evidenceRefs = includeEvidence && format !== 'json'
    ? references.filter(ref => ref.kind !== 'image' && ref.uri).map(ref => ({ ref, path: parseResourceUri(ref.uri!).route }))
    : [];
  const xmlOwners = new Set<string>();
  for (const { path } of evidenceRefs) {
    const owner = /^(.*)\/(?:data\.json|source\.xml|recovery\.txt)$/.exec(originalBinary ? host.binaryRoute(path) : path)?.[1];
    if (owner) xmlOwners.add(owner);
  }
  const dataOwner = includeEvidence && format === 'json' && projectionRoute.endsWith('/data.json')
    ? projectionRoute.slice(0, -'/data.json'.length) : undefined;
  if (dataOwner) xmlOwners.add(dataOwner);
  const recoveryOwner = includeEvidence && projectionRoute.endsWith('/recovery.txt')
    ? projectionRoute.slice(0, -'/recovery.txt'.length) : undefined;
  if (recoveryOwner) xmlOwners.add(recoveryOwner);
  const xmlObjects = new Map((graph && xmlOwners.size
    ? graph.objects.filter(object => xmlOwners.has(object.route) && hasSourceXml(object)) : []).map(object => [object.route, object]));
  const evidenceOptions = graph && xmlObjects.size
    ? await host.withSourceXml(state, graph, projectionOptions, [...xmlObjects.values()], bound.args.signal)
    : projectionOptions;
  const localXml = (owner: string) => { const object = xmlObjects.get(owner); return object && evidenceOptions.sourceXml?.get(object.sourceId); };
  const localEvidence = graph ? wordResourceProjector(graph, evidenceOptions) : undefined;
  const withSourceFile = (owner: string, data: unknown): unknown => {
    const xml = localXml(owner);
    if (xml === undefined || !data || typeof data !== 'object') return data;
    const relativePath = `objects/${owner}/source.xml`;
    if (!evidenceFiles.some(file => file.name === relativePath)) evidenceFiles.push({ name: relativePath, data: Buffer.from(xml), encoding: 'utf8' });
    return { ...data, sourceEvidence: { ...(data as { sourceEvidence?: Record<string, unknown> }).sourceEvidence, relativePath } };
  };
  if (dataOwner !== undefined && localXml(dataOwner) !== undefined) {
    mainData = jsonBytes(withSourceFile(dataOwner, JSON.parse(mainData.toString())));
  }
  if (recoveryOwner !== undefined) {
    const xml = localXml(recoveryOwner);
    if (xml !== undefined) {
      const relativePath = `objects/${recoveryOwner}/source.xml`;
      if (!evidenceFiles.some(file => file.name === relativePath)) {
        evidenceFiles.push({ name: relativePath, data: Buffer.from(xml), encoding: 'utf8' });
      }
    }
  }

  const assetsCoverage = await collectWordImageAssets(
    host, bound, state, graph, originalBinary, localEvidence, refs, evidenceScope, includeAssets, collector, links, alerts,
  );

  if (includeEvidence) {
    const bindingScope = portableSession?.raw ?? scoped ?? whole;
    await collectWordEvidenceFiles(
      host, bound, state, route, originalBinary, graph, graphArtifact, resource, whole, bindingScope, evidenceScope,
      evidenceRefs, evidenceLinkPrefix, localEvidence, xmlObjects, localXml, withSourceFile, evidenceFiles, links, alerts,
    );
  }

  const localUri = links.size ? (path: string) => links.get(projectionOptions.uri(path)) ?? projectionOptions.uri(path) : undefined;
  const localized = portableSession ? portableSession.render(targetFormat, localUri, title) : null;
  if (localized) {
    const jsonReading = format === 'json' && !route.endsWith('.json');
    if (includeEvidence) {
      evidenceFiles.push({
        name: 'source-map.json',
        data: Buffer.from(JSON.stringify({
          ...compactWordSourceMap(localized.sourceMap),
          textFile: jsonReading ? main : 'reading.txt',
          ...(jsonReading ? { textField: 'text' } : {}),
        }) + '\n'),
        encoding: 'utf8',
      });
      if (!jsonReading) {
        evidenceFiles.push({ name: 'reading.txt', data: Buffer.from(localized.text + '\n'), encoding: 'utf8' });
      }
    }
    if (jsonReading) {
      mainData = jsonBytes(wordReadingJson(localized, route));
    } else if (format !== 'json') {
      mainData = Buffer.from((format === 'html' ? localized.html : format === 'markdown' ? localized.markdown : localized.text) + '\n');
    }
  }
  if (format !== 'json') {
    let body = mainData.toString('utf8');
    if (route.startsWith('binary/fields/')) {
      const legacy = JSON.parse((await host.registryBytes(state, state.word!.legacyArtifact!)).toString()) as { fieldEvidence?: LegacyFieldInventory };
      const uri = (path: string) => host.pinnedUri(bound, path);
      const localFields = legacyFieldResource(legacy.fieldEvidence, route, uri, path => links.get(uri(path)) ?? uri(path));
      const content = localFields.lines.join('\n');
      body = format === 'html'
        ? renderPlainHtmlDocument(content, title)
        : format === 'markdown' ? `${escapePortableMarkdown(content)}\n` : content + '\n';
    }
    if (!localized) {
      for (const [uri, target] of links) body = body.replaceAll(uri, target);
    }
    mainData = Buffer.from(body, 'utf8');
  }

  if (includeEvidence) {
    const sourceIssues = evidenceFiles.find(file => file.name === 'issues.json');
    const failures = alerts.filter(item => ['WORD_PREVIEW_EXPORT_FAILED', 'WORD_EVIDENCE_EXPORT_FAILED', 'WORD_EMBEDDED_SOURCE_EXPORT_FAILED'].includes(item.code));
    if (sourceIssues && failures.length) {
      sourceIssues.data = jsonBytes([
        ...JSON.parse(sourceIssues.data.toString()),
        ...failures.map((item, index) => ({ id: `export-${index + 1}`, ...item, source: state.source.sourcePath })),
      ]);
    }
    if (!sourceIssues) {
      evidenceFiles.push({
        name: 'issues.json',
        data: jsonBytes(alerts.map((item, index) => ({ id: `export-${index + 1}`, ...item, source: state.source.sourcePath, selection: route }))),
        encoding: 'utf8',
      });
    }
    if (!evidenceFiles.some(file => file.name === 'coverage.json')) {
      evidenceFiles.push({
        name: 'coverage.json',
        data: jsonBytes({
          scope: route,
          representation: 'word-source-v1',
          sourceObjectAccounting: 'not-requested',
          semanticFidelity: 'not-proven',
        }),
        encoding: 'utf8',
      });
    }
    compactWordEvidence(evidenceFiles);
  }

  const assetFiles = collector.getFiles();
  const assetRecords = collector.getRecords();
  const totalBytes = mainData.length
    + assetFiles.reduce((n, f) => n + f.data.length, 0)
    + evidenceFiles.reduce((n, f) => n + f.data.length, 0);
  checkedExportBytes(totalBytes, host.maxArtifactBytes);
  await host.current(bound, 'export-return');
  const knownLoss = evidenceScope?.issues?.some(issue => issue.knownLoss)
    || evidenceScope?.coverage?.semanticQuality === 'known-loss'
    || alerts.some(a => a.code === 'KNOWN_LOSS');
  return {
    format,
    category: 'extract',
    source: host.sourceDto(state, bound.version),
    representation: 'word-source-v1',
    selection: route,
    defaultFileName: main,
    main,
    mainFiles: [{ name: main, data: mainData, encoding: 'utf8' }],
    assetFiles,
    assetRecords,
    evidenceFiles,
    coverage: {
      selectedProcessingComplete: true,
      projectionComplete: true,
      semanticQuality: knownLoss ? 'known-loss' : 'not-verified',
      assets: assetsCoverage,
    },
    alerts: distinctLeafAlerts(alerts),
  };
}
