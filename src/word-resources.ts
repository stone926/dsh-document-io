import type { DocumentResources } from './document-resources.js';
import type { BoundResource, ResourceState, TextResource, ResourceRenderResult, ResourceRenderBatchResult, ImageResource, ImageVariant, ResourceAlert, ResourceReference, PreparedExport, ExportFile } from './resource-types.js';
import type { ExtractExportFormat } from './export/types.js';
import { ExportAssetCollector, joinAssetLink } from './export/assets.js';
import { defaultMainFileName, safeExportStem } from './export/capabilities.js';
import type { TableIR } from './grid-types.js';
import { exportDelimited } from './grid.js';
import type { WindowCandidate } from './read-window-types.js';
import type { FrozenReading, ReadingProjection } from './reading-navigation.js';
import { diagnosticText } from './diagnostic-text.js';
import type { Source } from './service-types.js';
import { detectEmbeddedDocumentPayload, isStandaloneBiffChart } from './embedded-document-payload.js';
import { MAX_EMBEDDED_OFFICE_DEPTH } from './embedded-office-artifacts.js';
import { displayEmbeddedOfficeLinks, embeddedOfficeSource } from './embedded-office-resources.js';
import type { WordBoundEmbeddedDocument, WordEmbeddedDocumentInfo, WordEvidenceRoute, WordGraph, WordObject, WordProjectionOptions } from './word-types.js';
import { projectWordReading, projectWordMetadata, projectWordResource, wordResourceProjector, projectWordCoverage, exportWordGraph, prepareWordPortableExport } from './word-projector.js';
import { scanWord } from './word-scan.js';
import type { WordScan } from './word-scan.js';
import { decodeWordGraphStore, readWordMetadataHead } from './word-graph-store.js';
import type { WordProjectionLimits, WordReadingRequest } from './word-reader-types.js';
import { addWordSourceAlerts, hasOriginalFieldEquations, isBodyReading, isStoredWordLeaf, storedViewBytes, storedWordView } from './word-reading-view.js';
import type { StoredWordResource } from './word-reading-view.js';
import { isWordEvidenceRoute, WordEvidenceWindows } from './word-evidence-windows.js';
import { WordSourceEvidence, wordPackageArtifact, type WordEvidenceSource } from './word-source-evidence.js';
import { buildIsolatedDrawingDocx, pngDimensions, trimRenderedDrawingPng } from './word-drawing-render.js';
import { OFFICE_RENDER_MAX_DIMENSION, OFFICE_RENDER_MAX_PIXELS } from './office-host.js';
import { isPngOf } from './office-static-png.js';
import { WordBodyWindows } from './word-body-windows.js';
import { WordInventoryWindows, wordInventoryRoute } from './word-inventory-windows.js';
import { wordLayoutImagePage, wordLayoutImageRoute, wordLayoutPageIntro, wordLayoutTextPage, wordObjectImageRoute } from './word-image-routes.js';
import { hasSourceXml } from './word-source-xml.js';
import { hash, jsonBytes, parseResourceUri } from './resource-registry.js';
import { IMAGE_RESOURCE_LEAF, resourceUri } from './resource-uri.js';
import { DocumentError, aborted } from './errors.js';
import { readArtifact } from './cache.js';
import { checkedExportBytes } from './export-options.js';
import { resolvePages, type PageSelection } from './view/pages.js';
import { missingFontsAlert } from './office-export.js';
import { rm } from 'node:fs/promises';
import { compactWordSourceMap, wordReadingJson, wordAccounting, compactWordEvidence, wordOriginalFieldBindings } from './word-export.js';
import { legacyFieldResource, type LegacyFieldInventory, type LegacyFieldEvidence } from './word-legacy-fields.js';
import { distinctLeafAlerts, lineRange, publicAlerts } from './reading-facts.js';
import { pdfPageAlerts, type PdfTextDiagnostics } from './pdf-resources.js';
import { safeLines, split } from './resource-projection-utils.js';
import { escapePortableMarkdown, renderPlainHtmlDocument } from './portable-text.js';

function fail(code: string, message: string): never { throw new DocumentError(`DOCUMENT_${code}`, message); }
const alert = (message: string): ResourceAlert => ({ code: 'WORD_VISUAL_LIMITATION', message, severity: 'warning' });
const text = (lines: string[], raw?: unknown, alerts: ResourceAlert[] = []): TextResource => ({ type: 'text', lines, raw, references: [], alerts, sealed: true, processedUnits: 1, totalUnits: 1, representation: 'word-source-v1' });
interface WordLeaf { state: ResourceState; resource: TextResource; verifiedGraph?: WordGraph; verifiedMetadata?: true }
const printedReference = (label: string, kind: string, uri: string, line: number): ResourceReference =>
  ({ label, kind, status: 'available', uri, reason: null, inline: true, lines: [lineRange(line)] });
const navigationReference = (label: string, kind: string, uri: string): ResourceReference =>
  ({ label, kind, status: 'available', uri, reason: null, inline: false, scope: 'document', role: 'navigation' });
const failureSentence = (error: unknown, fallback: string): string => {
  const coded = error as { code?: unknown; message?: unknown } | null | undefined;
  return typeof coded?.code === 'string' && typeof coded.message === 'string' ? coded.message : fallback;
};
const failureCode = (error: unknown, fallback: string): string => {
  const code = (error as { code?: unknown } | null | undefined)?.code;
  return typeof code === 'string' ? code : fallback;
};
const escapeHtml = (value: string) => value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;');
interface LegacyObjectEvidence {sourceId:string;route:string;locator?:Record<string,unknown>;embeddedSources?:unknown[];embeddedMath?:{text?:string;path?:string;status?:string;code?:string;message?:string;diagnostics?:Record<string,unknown>[]}[]}

function parsedWeight(value: unknown, limit: number) {
  const pending = [value], seen = new WeakSet<object>();
  let bytes = 0;
  while (pending.length) {
    const item = pending.pop();
    if (typeof item === 'string') bytes += 24 + item.length * 2;
    else if (item && typeof item === 'object' && !seen.has(item)) {
      seen.add(item);
      if (Array.isArray(item)) {
        bytes += 32 + item.length * 8;
        if (bytes > limit) return bytes;
        for (const child of item) pending.push(child);
      } else {
        bytes += 64;
        for (const key of Object.keys(item)) {
          bytes += 24 + key.length * 2;
          pending.push((item as Record<string,unknown>)[key]);
        }
      }
    } else bytes += 8;
    if (bytes > limit) return bytes;
  }
  return bytes;
}

function freezeEvidence<T>(value: T): T {
  const pending: unknown[] = [value];
  while (pending.length) {
    const item = pending.pop();
    if (!item || typeof item !== 'object' || Object.isFrozen(item)) continue;
    Object.freeze(item);
    for (const key in item) pending.push((item as Record<string, unknown>)[key]);
  }
  return value;
}
interface ParsedEvidence { kind: 'graph' | 'projection'; value: WordGraph | TextResource; bytes: number }

export class WordResources {
  private parsed = new Map<string, ParsedEvidence>();
  private parsedBytes = 0;
  private accounting = new WeakMap<WordGraph, ReturnType<typeof wordAccounting>>();
  private readonly evidence = new WordSourceEvidence(this);
  private readonly bodyWindows = new WordBodyWindows(this);
  private readonly inventoryWindows = new WordInventoryWindows(this);
  private readonly evidenceWindows = new WordEvidenceWindows(this);
  constructor(readonly owner: DocumentResources) {}
  get service() { return this.owner.service; }
  get registry() { return this.owner.registry; }
  private projectionLimits(): WordProjectionLimits {
    const { config } = this.service;
    return { lineWidth: config.readMaxLineLength, maxOutputBytes: config.maxViewBytes, maxTableRowBytes: Math.floor(config.readMaxBytes / 2),
      grid: { ...config.grid, maxRangeCells: config.maxRangeCells } };
  }
  private pinnedUri(bound: BoundResource, route: string) {
    return resourceUri(bound.state.alias ?? bound.state.mount, route, bound.version);
  }
  private readingUri(bound: BoundResource, route: string) {
    return bound.useStableAlias ? resourceUri(bound.state.alias ?? bound.state.mount, route) : this.pinnedUri(bound, route);
  }
  private reportReading(bound: BoundResource, route: string, resource: TextResource): TextResource {
    const index = route === 'index.txt';
    const provenanceReport = bound.state.format === 'doc' && route === 'provenance.json';
    if (!index && !provenanceReport) return resource;
    const stable = resourceUri(bound.state.alias ?? bound.state.mount, '') + '/';
    const root = this.readingUri(bound, '') + '/';
    const lines = resource.lines.map(line => {
      if (!index && !/^\s*"(?:file_path|original)"\s*:/u.test(line)) return line;
      const start = line.indexOf(stable);
      return start < 0 ? line : line.slice(0, start) + root
        + line.slice(start + stable.length).replace(/^versions\/[1-9]\d*\//u, '');
    });
    return { ...resource, lines };
  }
  options(state: ResourceState): WordProjectionOptions { return { ...this.projectionLimits(), uri: (route: string) => this.registry.uri(state.mount, route) }; }
  readingRequest(state: ResourceState): WordReadingRequest {
    return { alias: this.registry.addressName(state.mount), format: state.format, limits: this.projectionLimits() };
  }
  private async scan(state: ResourceState, bound: BoundResource, signal: AbortSignal, originalBinary = false, evidence?: WordEvidenceRoute): Promise<WordScan> {
    const headinglessLines = !originalBinary && !evidence && state.format === 'docx'
      ? await this.bodyWindows.headinglessLines(state) : undefined;
    return scanWord(this.service, { registry: this.registry, state, reading: this.readingRequest(state), evidence, headinglessLines }, { ...bound.args, signal }, originalBinary);
  }
  private parsedKey(state: ResourceState, artifact: string) {
    return /^[0-9a-f]{64}\.jsonl?$/.test(artifact) ? `${state.mount}:${artifact}` : undefined;
  }
  private recall(state: ResourceState, artifact: string, kind: ParsedEvidence['kind']) {
    const key = this.parsedKey(state, artifact), entry = key ? this.parsed.get(key) : undefined;
    if (!key || entry?.kind !== kind) return undefined;
    this.parsed.delete(key); this.parsed.set(key, entry);
    return entry.value;
  }
  private remember(state: ResourceState, artifact: string, kind: ParsedEvidence['kind'], value: WordGraph | TextResource, bytes: number) {
    const key = this.parsedKey(state, artifact);
    const budget = Math.min(this.service.config.cacheMaxBytes, this.service.config.maxArtifactBytes);
    if (!key || bytes > budget) return value;
    bytes = Math.max(bytes, parsedWeight(value, budget));
    if (bytes > budget) return value;
    freezeEvidence(value);
    const previous = this.parsed.get(key);
    if (previous) { this.parsed.delete(key); this.parsedBytes -= previous.bytes; }
    this.parsed.set(key, {kind, value, bytes}); this.parsedBytes += bytes;
    while (this.parsed.size > 8 || this.parsedBytes > budget) {
      const oldest = this.parsed.keys().next().value!;
      this.parsedBytes -= this.parsed.get(oldest)!.bytes; this.parsed.delete(oldest);
    }
    return value;
  }
  private async projection(state: ResourceState, artifact: string): Promise<TextResource> {
    const bytes = await this.registry.bytes(state, artifact);
    const cached = this.recall(state, artifact, 'projection');
    if (cached) return cached as TextResource;
    return this.remember(state, artifact, 'projection', JSON.parse(bytes.toString()) as TextResource, bytes.length) as TextResource;
  }
  private graphLeaf(state: ResourceState, resource: TextResource, graph?: WordGraph): WordLeaf {
    return { state, resource, verifiedGraph: graph };
  }
  clear() {
    this.parsed.clear(); this.parsedBytes = 0;
    this.accounting = new WeakMap();
  }
  async current(bound: BoundResource, checkpoint: string, signal = bound.args.signal) {
    aborted(signal);
    const current = await bound.source.stat(signal);
    const versionEqual = !!current && current.version === bound.source.version;
    if (!current || !versionEqual) {
      const expectedVersionHash = bound.source.version === undefined ? null : hash(bound.source.version).slice(0, 12);
      const observedVersionHash = current?.version === undefined ? null : hash(current.version).slice(0, 12);
      const expectedSize = bound.source.size ?? null;
      const observedSize = current?.size ?? null;
      const sizeEqual = expectedSize === null || observedSize === null ? null : expectedSize === observedSize;
      const message = `Word source changed before publication (checkpoint=${checkpoint}; version_equal=${versionEqual}; expected_version_hash=${expectedVersionHash ?? 'unknown'}; observed_version_hash=${observedVersionHash ?? 'unknown'}; expected_size=${expectedSize ?? 'unknown'}; observed_size=${observedSize ?? 'unknown'}); read its source path again.`;
      throw new DocumentError('DOCUMENT_SOURCE_CHANGED', message, { stage: 'inspect', reason: 'source-changed', retryable: true, retryClass: 'changed-request',
        diagnostic: 'word-source-version-mismatch', checkpoint, versionEqual, expectedVersionHash, observedVersionHash, expectedSize, observedSize, sizeEqual });
    }
    if (bound.args.intent === 'image' && !bound.args.resourceUri) {
      await this.service.officeHost.assertCurrent({ capability: 'convert', generation: bound.state.recipe.officeGeneration ?? null }, signal);
    }
  }
  async graph(state: ResourceState, artifact = state.word?.graphArtifact): Promise<WordGraph> {
    if (!artifact) fail('RESOURCE_NOT_FOUND', 'Word source inventory is not available.');
    const bytes = await this.registry.bytes(state, artifact);
    const cached = this.recall(state, artifact, 'graph') as WordGraph | undefined;
    const graph = cached ?? decodeWordGraphStore(bytes);
    this.verifyGraphSource(state, graph);
    return cached ?? this.remember(state, artifact, 'graph', graph, bytes.length) as WordGraph;
  }
  private verifyGraphSource(state: ResourceState, graph: Pick<WordGraph, 'source'>) {
    if((state.format==='doc'?graph.source?.originalSha256:graph.source?.sha256)!==state.source.sourceHash)
      fail('RESOURCE_REPRODUCTION_MISMATCH','The persisted Word graph belongs to a different source snapshot.');
  }
  binaryOptions(state: ResourceState, uri = (route: string) => this.registry.uri(state.mount, route)) {
    return { ...this.options(state), uri: (route: string) =>
      uri(/^(?:binary\/|layout\/|original\.|provenance\.json)/.test(route) ? route : `binary/${route}`) };
  }
  binaryRoute(route: string) {
    return ['binary/reading.txt','binary/body/reading.txt','binary/data.json','binary/source-map.json','binary/index.txt','binary/objects/index.txt','binary/diagnostics.json','binary/issues.txt','binary/review/reading.txt','binary/review/changes.json'].includes(route) ? route.slice(7) : route;
  }
  async ensureBinaryGraph(bound: BoundResource) {
    if (bound.state.format!=='doc') fail('RESOURCE_UNAVAILABLE','Original binary reading requires a binary DOC source.');
    const state=await this.owner.flights.run(`${bound.state.mount}:word-original-binary`,async signal=>{
      let current=await this.registry.load(bound.state.mount);
      if (current.word?.binaryGraphArtifact) return current;
      let artifact: string | undefined;
      if (current.word?.graphArtifact && (await this.graph(current)).source?.origin==='original-binary') artifact=current.word.graphArtifact;
      else {
        const scan=await this.scan(current,bound,signal,true);
        if (scan.origin!=='original-binary') fail('WORKER_PROTOCOL','Original DOC reading returned a different source origin or identity.');
        artifact=scan.graphArtifact;
      }
      await this.current(bound,'original-binary-publish',signal);
      return this.registry.locked(current.mount,value=>{
        value.word??={generation:hash(value.key),projections:{}};
        value.word.binaryGraphArtifact??=artifact;
        return value;
      },signal);
    },bound.args.signal);
    const graph=await this.graph(state,state.word!.binaryGraphArtifact);
    if (graph.source?.origin !== 'original-binary') fail('WORKER_PROTOCOL','Original DOC reading refers to a different source origin.');
    return {state,graph};
  }
  async binaryResource(bound: BoundResource, route: string): Promise<WordLeaf> {
    const {state,graph}=await this.ensureBinaryGraph(bound);
    const selected = this.binaryRoute(route);
    const options = this.binaryOptions(state, bound.args.modelRead ? path => this.readingUri(bound, path) : undefined);
    const projected=selected==='reading.txt'||selected==='body/reading.txt' ? projectWordReading(graph,options) : projectWordResource(graph,selected,options);
    if (!projected || projected.type==='image') fail('RESOURCE_NOT_FOUND','This original DOC reading resource is unavailable.');
    const resource=projected as TextResource;
    if (selected === 'reading.txt' || selected === 'body/reading.txt') resource.alerts.unshift({code:'WORD_ORIGINAL_BINARY_SOURCE',severity:'warning',impact:'degraded',message:'Reading uses original DOC main-story text, admitted field equations and saved cached-image previews. Outside those fields, hidden/deleted text and formatting are not resolved; unmapped objects and other stories remain partial. This reading is independent of Office normalization.'});
    return this.graphLeaf(state, resource, graph);
  }
  async ensureGraph(bound: BoundResource, evidence?: WordEvidenceRoute): Promise<ResourceState> {
    if (bound.state.format === 'doc') await this.ensureLegacy(bound);
    const result = await this.owner.flights.run(`${bound.state.mount}:word-graph`, async signal => {
      const state = await this.registry.load(bound.state.mount);
      if (state.word?.graphArtifact) return { state };
      let scan: WordScan;
      try { scan = await this.scan(state, bound, signal, false, evidence); }
      catch (caught) {
        const error = caught as DocumentError;
        const structured = !!caught && typeof caught === 'object';
        if (state.format === 'doc' && !signal.aborted) {
          await this.registry.locked(state.mount, current => { current.failures.normalization = {unit:'original binary',code:failureCode(error,'DOCUMENT_CONVERSION_FAILED'),message:failureSentence(error,'Document normalization failed unexpectedly.'),stage:'normalize',committedUnits:0,recovery:{file_path:this.registry.uri(state.mount,'provenance.json')}}; },signal);
          if (structured) error.details = {...error.details,recovery:{file_path:this.registry.uri(state.mount,'provenance.json')}};
        }
        throw caught;
      }
      await this.current(bound, 'graph-publish', signal);
      let evidenceFailure: WordScan['evidenceFailure'];
      const published = await this.registry.locked(state.mount, current => {
        if (current.word?.graphArtifact) return current;
        const projections = current.word?.projections ?? {};
        if (scan.readingArtifact) projections['reading.txt'] = projections['body/reading.txt'] = scan.readingArtifact;
        if (scan.indexArtifact) projections['index.txt'] = scan.indexArtifact;
        current.word = { ...current.word, graphArtifact: scan.graphArtifact, generation: hash(jsonBytes([current.key,scan.graphArtifact,'word-v2'])), projections };
        if (scan.evidence) (current.word.evidence ??= {})[scan.evidence.route] = { identity: scan.evidence.identity, artifact: scan.evidence.artifact };
        if (scan.metadataKnownLoss !== undefined) current.word.metadataQuality = { graphArtifact: scan.graphArtifact, knownLoss: scan.metadataKnownLoss };
        else delete current.word.metadataQuality;
        if (scan.retryNormalization) current.word.retryNormalization = true;
        else delete current.word.retryNormalization;
        delete current.failures.normalization;
        evidenceFailure = scan.evidenceFailure;
        return current;
      }, signal);
      return { state: published, evidenceFailure };
    }, bound.args.signal);
    const failure = result.evidenceFailure;
    if (failure && failure.route === evidence) throw failure.error;
    return result.state;
  }
  private async loadGraph(bound: BoundResource): Promise<{ state: ResourceState; graph: WordGraph }> {
    const state = await this.ensureGraph(bound);
    return { state, graph: await this.graph(state) };
  }
  private async withSourceXml(state: ResourceState, graph: WordGraph, options: WordProjectionOptions, objects: readonly WordObject[], signal?: AbortSignal): Promise<WordProjectionOptions> {
    const sourceXml = await this.evidence.sourceXml(state, graph, objects, signal);
    return sourceXml.size ? { ...options, sourceXml } : options;
  }
  async ensureLegacy(bound: BoundResource) {
    return this.owner.flights.run(`${bound.state.mount}:word-legacy`,async signal=>{
      let state=await this.registry.load(bound.state.mount);
      if(state.word?.legacyArtifact)return state;
      const snapshot=await this.service.snapshot(bound.source,'doc',signal);
      try {
        const result=await this.service.officeWorker.request('word_legacy',{source:snapshot.file,format:'doc',outputDir:snapshot.outputDir,config:this.service.config},{signal,timeoutMs:this.service.config.metadataTimeoutMs});
        if(result.sourceSha256!==snapshot.hash)fail('WORKER_PROTOCOL','Original DOC inventory identity mismatch.');
        const bytes=await readArtifact(snapshot.outputDir!,result.artifacts?.inventory,this.service.config.maxArtifactBytes);
        const artifact=await this.registry.putBytes(state,bytes,'json');await this.current(bound,'legacy-inventory-publish',signal);
        return this.registry.locked(state.mount,current=>{current.word??={generation:hash(current.key),projections:{}};current.word.legacyArtifact??=artifact;return current;},signal);
      } finally {if(!this.service.officeWorker.cleanupFailure)await rm(snapshot.directory,{recursive:true,force:true});}
    },bound.args.signal);
  }
  private async bindEmbeddedDocuments(
    bound: BoundResource,
    state: ResourceState,
    graph: WordGraph,
  ): Promise<ReadonlyMap<string, WordBoundEmbeddedDocument> | undefined> {
    const candidates = graph.objects.filter(object => {
      const doc = object.attributes.embeddedDocument as WordEmbeddedDocumentInfo | undefined;
      return Boolean(doc && typeof doc.part === 'string' && typeof doc.format === 'string' && typeof doc.sha256 === 'string');
    });
    if (!candidates.length) return undefined;
    const parent = state.source;
    const depth = (parent.embedding?.depth ?? 0) + 1;
    const maxDepth = this.service.config.maxEmbeddedDepth ?? MAX_EMBEDDED_OFFICE_DEPTH;
    if (depth > maxDepth) return undefined;

    const signal = bound.args.signal;
    const partNames = [...new Set(candidates.map(object => (object.attributes.embeddedDocument as WordEmbeddedDocumentInfo).part))];
    const partBytes = await this.evidence.parts(state, graph, partNames, signal);
    const parentAlias = this.registry.addressName(state.mount);
    const { sourcePath, sourceIdentity, sourceHash, world } = parent.embedding?.root ?? parent;
    const boundByIdentity = new Map<string, string>();
    const result = new Map<string, WordBoundEmbeddedDocument>();
    let ordinal = 0;

    for (const object of candidates) {
      aborted(signal);
      const doc = object.attributes.embeddedDocument as WordEmbeddedDocumentInfo;
      const rawPart = partBytes.bytes.get(doc.part);
      if (!rawPart) continue;
      const address = doc.originalFilename ? ['filename', doc.originalFilename, doc.part] : ['part', doc.part];
      const identity = hash(jsonBytes([parent.sourceIdentity, parentAlias, doc.format, address]));
      let uri = boundByIdentity.get(identity);
      if (!uri) {
        const detected = await detectEmbeddedDocumentPayload(rawPart, this.service.config, signal);
        if (!detected || isStandaloneBiffChart(detected) || !detected.format) continue;
        const payload = detected.data;
        const source: import('./resource-types.js').ResourceSource = {
          sourcePath: `${parent.sourcePath} — ${doc.originalFilename ?? doc.semanticName}`,
          sourceIdentity: identity,
          sourceHash: doc.sha256,
          world: parent.world,
          scope: parent.scope,
          embedding: {
            root: { sourcePath, sourceIdentity, sourceHash, world },
            depth,
            bytes: payload.byteLength,
            parentAlias,
            ...(doc.originalFilename ? { filename: doc.originalFilename } : {}),
            semanticName: doc.semanticName,
          },
        };
        const registered = await this.owner.bind({
          source: embeddedOfficeSource(bound.source, source, async () => payload),
          format: doc.format,
          signal,
        });
        uri = resourceUri(this.registry.addressName(registered.state.mount), 'reading.txt', registered.version);
        boundByIdentity.set(identity, uri);
      }
      ordinal += 1;
      const hasPreview = object.representationIds.some(id => {
        const rep = graph.representations.find(item => item.id === id);
        return rep?.kind === 'static-image' || rep?.role === 'preview';
      });
      result.set(object.sourceId, {
        ...doc,
        uri,
        ordinal,
        ...(hasPreview ? { previewRoute: wordObjectImageRoute(object.route) } : {}),
      });
    }
    return result.size ? result : undefined;
  }

  async resource(bound: BoundResource, route: string): Promise<WordLeaf> {
    const uri = (path: string) => this.readingUri(bound, path);
    if (route.startsWith('binary/fields/') || route.startsWith('binary/storages/')) {
      if (bound.state.format !== 'doc') fail('RESOURCE_UNAVAILABLE', 'Original binary field and storage evidence requires a binary DOC source.');
      const state = await this.ensureLegacy(bound);
      const legacy = JSON.parse((await this.registry.bytes(state, state.word!.legacyArtifact!)).toString()) as { objects: LegacyObjectEvidence[]; fieldEvidence?: LegacyFieldInventory };
      if (route.startsWith('binary/fields/')) return { state, resource: legacyFieldResource(legacy.fieldEvidence, route, uri) };
      const match = /^binary\/storages\/([1-9]\d*)\/(data\.json|latex\.txt|recovery\.txt)$/.exec(route);
      const item = match ? legacy.objects[Number(match[1]) - 1] : undefined;
      if (!item) fail('RESOURCE_NOT_FOUND', 'This original DOC storage is not inventoried.');
      if (route.endsWith('/latex.txt')) {
        const math = item.embeddedMath ?? [];
        if (!math.length) throw new DocumentError('DOCUMENT_RESOURCE_UNAVAILABLE', 'This original DOC storage has no recognized formula stream; inspect its data and recovery resources.', { reason: 'legacy-math-unavailable' });
        const alerts: ResourceAlert[] = [{ code: 'DOC_STORAGE_MATH_EVIDENCE', severity: 'warning', message: 'Original storage equations are evidence only; live use and correspondence to body occurrences remain unverified.' }];
        const lines = ['% Original DOC storage evidence; live use and body position are unverified'];
        for (const entry of math) {
          lines.push(`% Stream: ${JSON.stringify(entry.path)}; status=${entry.status}`, entry.text ?? `% Conversion unavailable: ${entry.code}: ${entry.message}`);
          for (const diagnostic of entry.diagnostics ?? []) lines.push(`% ${diagnostic.code}: ${diagnostic.message}; decoder byte ${diagnostic.offset}; stream byte ${diagnostic.streamOffset ?? 'unknown'}`);
          if (entry.status === 'unavailable' || entry.diagnostics?.length) alerts.push({ code: 'DOC_STORAGE_MATH_PARTIAL', severity: 'warning', message: `${entry.path}: ${entry.message ?? entry.diagnostics?.map(d => d.message).join('; ')}` });
        }
        return { state, resource: text(lines, item, alerts) };
      }
      return { state, resource: route.endsWith('data.json') ? text(JSON.stringify(item, null, 2).split('\n'), item) : text(['Storage existence is known; live use and source instance correspondence are unknown', `Document layout discovery: read ${JSON.stringify({ file_path: uri('layout/index.txt') })}`], item) };
    }
    if (route.startsWith('binary/')) return this.binaryResource(bound, route);
    if (route === 'layout/recovery.txt') return this.layoutRecovery(bound);
    if (route.startsWith('layout/')) return this.layoutResource(bound, route);
    if (route === 'embedded-documents/index.txt' || route === 'embedded-documents/data.json') {
      const state = await this.ensureGraph(bound);
      const graph = await this.graph(state);
      const embeddedDocs = await this.bindEmbeddedDocuments(bound, state, graph);
      const items = embeddedDocs ? [...embeddedDocs.values()] : [];
      if (!items.length) fail('RESOURCE_NOT_FOUND', 'This Word document has no readable embedded documents.');
      if (route === 'embedded-documents/data.json') {
        const payload = items.map(item => ({
          ordinal: item.ordinal,
          format: item.format,
          relatedPart: item.part,
          sha256: item.sha256,
          bytes: item.bytes,
          uri: item.uri,
          semanticName: item.semanticName,
          ...(item.originalFilename ? { originalFilename: item.originalFilename } : {}),
          ...(item.documentTitle ? { documentTitle: item.documentTitle } : {}),
          ...(item.sheetNames?.length ? { sheetNames: item.sheetNames } : {}),
          ...(item.previewRoute ? { previewRoute: item.previewRoute } : {}),
        }));
        return { state, resource: text(JSON.stringify(payload, null, 2).split('\n'), payload) };
      }
      const lines = items.map(item => {
        const details: string[] = [];
        if (item.sheetNames?.length) {
          const shown = item.sheetNames.slice(0, 4).map(name => JSON.stringify(name)).join(', ');
          const more = item.sheetNames.length > 4 ? ` (+${item.sheetNames.length - 4} more)` : '';
          details.push(`sheets: ${shown}${more}`);
        }
        if (item.previewRoute) details.push(`preview ${item.previewRoute}`);
        const suffix = details.length ? ` (${details.join('; ')})` : '';
        return `Object ${item.ordinal} (${item.format.toUpperCase()}) ${item.uri}${suffix}`;
      });
      const res: TextResource = {
        type: 'text',
        lines,
        selection: 'embedded Office documents',
        representation: 'embedded-office-index-v1',
        references: [
          ...items.map((item, idx) => printedReference(`${item.format.toUpperCase()} document`, 'text', item.uri, idx + 1)),
          navigationReference('Embedded Office source evidence', 'data', uri('embedded-documents/data.json')),
        ],
        alerts: [],
        sealed: true,
        processedUnits: 1,
        totalUnits: 1,
      };
      return { state, resource: res };
    }
    if (route === `original.${bound.state.format}`) return { state: bound.state, resource: text(['Original source bytes; use export with format="original" to save the unchanged file']) };
    if (bound.state.format === 'doc' && ['index.txt', 'provenance.json'].includes(route)) {
      const state = await this.ensureLegacy(bound);
      const legacy = JSON.parse((await this.registry.bytes(state, state.word!.legacyArtifact!)).toString()) as { objects: LegacyObjectEvidence[]; fieldEvidence?: LegacyFieldInventory };
      if (route === 'index.txt') {
        const cachedIndex = state.word?.projections?.['index.txt'];
        const normalizedBase = cachedIndex
          ? await this.projection(state, cachedIndex)
          : state.word?.graphArtifact
            ? projectWordResource(await this.graph(state), 'index.txt', { ...this.options(state), uri }) as TextResource
            : null;
        if (normalizedBase) {
          const normalized = legacy.objects.length
            ? {
              ...normalizedBase,
              lines: [
                ...normalizedBase.lines,
                '[Original Binary Storages]',
                ...legacy.objects.map((o, i) => `- Storage ${i + 1}: ${o.route}/data.json`),
              ],
            }
            : normalizedBase;
          return { state, resource: normalized };
        }
        return {
          state,
          resource: text([
            '[Summary] DOC document (not yet normalized; original binary inventory ready)',
            '[Explore & Provenance]',
            '- Original unconverted DOC binary: binary/reading.txt | provenance.json',
            ...(legacy.fieldEvidence ? ['- Original main-story field equations: binary/fields/reading.txt | binary/fields/index.txt'] : []),
            '- Rendered page images & visual fallback: layout/index.txt',
            `- Original bytes handle: original.doc`,
            ...(legacy.objects.length ? ['[Original Binary Storages]', ...legacy.objects.map((o, i) => `- Storage ${i + 1}: ${o.route}/data.json`)] : []),
          ]),
        };
      }
      const graph = state.word?.graphArtifact ? await this.graph(state) : undefined;
      const value = {
        format: 'doc',
        originalSha256: state.source.sourceHash,
        originalRoute: 'original.doc',
        binaryReadingRoute: 'binary/reading.txt',
        normalization: graph?.normalization ?? { execution: state.failures.normalization ? 'blocked-or-failed' : 'not-requested', failure: state.failures.normalization ?? null },
        mapping: 'unknown',
        recovery: { call: { file_path: uri('layout/index.txt') }, scope: 'document', mapping: 'unknown', state: state.failures.layout ? 'failed' : state.word?.layout ? 'ready' : 'not-requested' },
        original: uri('original.doc'),
        legacy,
      };
      return { state, resource: text(JSON.stringify(value, null, 2).split('\n'), value) };
    }
    const prior = await this.registry.load(bound.state.mount);
    const cached = prior.word?.projections[route];
    if (cached) return { state: prior, resource: await this.projection(prior, cached) };
    const state = await this.ensureGraph(bound);
    const scanned = state.word?.projections[route];
    if (scanned) return { state, resource: await this.projection(state, scanned) };
    const graphArtifact = state.word?.graphArtifact, quality = state.word?.metadataQuality;
    if (state.format === 'docx' && route === 'provenance.json' && graphArtifact && quality?.graphArtifact === graphArtifact) {
      const head = await readWordMetadataHead(observe => this.registry.verifyBytes(state, graphArtifact, observe));
      this.verifyGraphSource(state, head);
      return { ...this.graphLeaf(state, projectWordMetadata(head, { ...this.options(state), uri }, quality.knownLoss)),
        verifiedMetadata: true };
    }
    const graph = await this.graph(state);
    const embeddedDocuments = await this.bindEmbeddedDocuments(bound, state, graph);
    let published: string | undefined;
    let options = isStoredWordLeaf(route) ? this.options(state) : { ...this.options(state), uri };
    if (embeddedDocuments) options = { ...options, embeddedDocuments };
    if (route.endsWith('/source.xml')) {
      const owner = route.slice(0, -'/source.xml'.length), object = graph.objects.find(item => item.route === owner);
      if (object) options = await this.withSourceXml(state, graph, options, [object], bound.args.signal);
    }
    let resource = isBodyReading(route) ? projectWordReading(graph, options) : projectWordResource(graph, route, options);
    if (!resource) fail('RESOURCE_NOT_FOUND', 'This Word object or representation does not exist; use index.txt or objects/index.txt.');
    if (resource.type === 'image') fail('RESOURCE_TYPE_MISMATCH', 'Use image reading for this Word preview.');
    if (resource.type && resource.type !== 'text') fail('RESOURCE_TYPE_MISMATCH', 'This Word resource has no text representation.');
    if (embeddedDocuments?.size && isBodyReading(route)) {
      resource.references.push(navigationReference('Embedded Office documents', 'data', uri('embedded-documents/index.txt')));
    }
    addWordSourceAlerts(resource, graph, state.format, route, options.uri);
    if (route === 'diagnostics.json' && resource.raw && typeof resource.raw === 'object') {
      const merged = {
        ...(resource.raw as Record<string, unknown>),
        failures: Object.values(state.failures).map(f => ({ stage: f.stage, code: f.code, message: f.message })),
        layoutWarnings: state.word?.layout?.warnings ?? [],
      };
      resource.raw = merged;
      resource.lines = JSON.stringify(merged, null, 2).split('\n');
    }
    if (isStoredWordLeaf(route)) {
      const view = storedWordView(resource, graph, state.format, state.word?.graphArtifact);
      const bytes = storedViewBytes(view, this.service.config.maxArtifactBytes);
      const artifact = await this.registry.putBytes(state, bytes, 'json');
      await this.current(bound, 'projection-publish');
      published = await this.registry.locked(state.mount, current => {
        if(current.word?.graphArtifact!==state.word?.graphArtifact)fail('RESOURCE_SOURCE_CHANGED','The Word source representation changed while projecting; read this resource again.');
        return current.word!.projections[route] ??= artifact;
      }, bound.args.signal);
      resource = published === artifact ? this.remember(state, artifact, 'projection', view, bytes.length) as TextResource
        : await this.projection(state, published);
    }
    if (published) return { state, resource: resource as TextResource };
    return this.graphLeaf(state, resource as TextResource, graph);
  }
  private async readingLeaf(bound: BoundResource, route: string): Promise<WordLeaf> {
    if (!(bound.state.format === 'doc' && ['index.txt', 'provenance.json'].includes(route))
      && route !== 'diagnostics.json') return this.resource(bound, route);
    const signal = bound.args.signal;
    const state = await this.registry.load(bound.state.mount, signal);
    const saved = state.word?.projections[route];
    if (saved) return { state, resource: await this.projection(state, saved) };
    const result = await this.resource({ ...bound, useStableAlias: undefined }, route);
    const artifact = await this.registry.putBytes(result.state, jsonBytes(result.resource), 'json');
    await this.current(bound, 'report-publish', signal);
    const committed = await this.registry.locked(state.mount, current => {
      current.word ??= { generation: hash(current.key), projections: {} };
      return current.word.projections[route] ??= artifact;
    }, signal);
    const resource = committed === artifact ? result.resource : await this.projection(result.state, committed);
    return { ...result, resource };
  }
  async read<Value extends FrozenReading | WindowCandidate>(
    bound: BoundResource, route: string, project: ReadingProjection<Value>,
    window?: { offset: number; limit: number; maxBytes: number },
  ): Promise<Value> {
    const indexed = window && isWordEvidenceRoute(route) ? await this.evidenceWindows.open(bound, route) : undefined;
    const inventory = window && bound.state.format === 'docx' && wordInventoryRoute(route)
      ? await this.inventoryWindows.read(bound, route, window) : undefined;
    const body = bound.state.format === 'docx' && bound.state.word?.bodyIndex !== false && isBodyReading(route)
      ? await this.bodyWindows.read(bound, this.readingRequest(bound.state), window) : undefined;
    const leaf: WordLeaf = body ?? (inventory ? { ...this.graphLeaf(inventory.state, inventory.resource, undefined), verifiedMetadata: true }
      : indexed ? this.graphLeaf(indexed.state, indexed.index.view, undefined)
      : await this.readingLeaf(bound, route));
    const { state } = leaf;
    const resource = indexed ? await this.evidenceWindows.read(indexed, window!, bound.args.signal) : leaf.resource;
    const readingUri=route.startsWith('binary/') ? this.binaryOptions(state).uri : (path:string)=>this.registry.uri(state.mount,path);
    let hasOriginalFields = indexed?.index.hasOriginalFields ?? false;
    const graphArtifact=route.startsWith('binary/') ? state.word?.binaryGraphArtifact : state.word?.graphArtifact;
    let accounting: ReturnType<typeof wordAccounting> | undefined = body?.accounting;
    const bodyReading = /^(?:binary\/)?(?:body\/)?reading\.txt$/.test(route);
    if (graphArtifact && !body && !indexed && !leaf.verifiedMetadata && !route.startsWith('binary/fields/') && !route.startsWith('binary/storages/')) {
      const saved = (resource as StoredWordResource).wordReadSummary;
      if (saved?.graphArtifact === graphArtifact) {
        if (saved.sourceHash !== state.source.sourceHash) fail('RESOURCE_REPRODUCTION_MISMATCH', 'The persisted Word reading belongs to a different source snapshot.');
        await this.registry.verifyBytes(state, graphArtifact);
        accounting = saved.accounting;
        hasOriginalFields = saved.hasOriginalFields;
      } else {
        const graph = leaf.verifiedGraph ?? await this.graph(state,graphArtifact);
        if (bodyReading) {
          const cached = this.accounting.get(graph);
          accounting = cached ?? freezeEvidence(wordAccounting(graph));
          if (!cached) this.accounting.set(graph, accounting);
        }
        hasOriginalFields = hasOriginalFieldEquations(graph);
      }
    }
    const reported = this.reportReading(bound, route, resource);
    const linked = bound.useStableAlias ? await displayEmbeddedOfficeLinks(this.registry, bound, reported) : reported;
    const enriched: TextResource = accounting && bodyReading
      ? {
        ...linked,
        sourceAccounting: {
          ...accounting,
          issuesUri: readingUri('issues.txt'),
          coverageUri: readingUri('diagnostics.json'),
        },
      }
      : linked;
    const result = project(state, route, enriched);
    if (accounting) {
      if (bodyReading && accounting.knownLossCount > 0) result.facts.quality = 'known-loss';
      if (bodyReading && accounting.drawingsNotExtracted) result.facts.drawingsNotExtracted = accounting.drawingsNotExtracted;
      if (bodyReading && accounting.visualOnlyObjectCount) result.facts.visualOnlyObjectCount = accounting.visualOnlyObjectCount;
      if (bodyReading && accounting.externalStoryCount) {
        result.alerts.push({
          code: 'WORD_EXTERNAL_STORIES',
          message: 'The source has reading material in stories outside the document body.',
          severity: 'info',
          count: accounting.externalStoryCount,
          params: { characters: accounting.externalStoryCharacterCount },
        });
      }
    }
    const navigation = route.startsWith('binary/fields/') ? [
      ['binary/fields/index.txt', 'Original DOC field index'], ['binary/fields/data.json', 'Complete original DOC field evidence']]
      : route.startsWith('binary/storages/') ? [['index.txt', 'Word inventory'], ['provenance.json', 'Original DOC inventory and normalization status']]
      : [['index.txt', 'Word inventory'], ['issues.txt', 'Complete Word issue ledger'], ['source-map.json', 'All source objects for reading windows']];
    const entryRefs = navigation.map(([path, label]) => navigationReference(label!, path!.endsWith('.json') ? 'data' : 'text', readingUri(path!)));
    if (hasOriginalFields) {
      entryRefs.push(navigationReference('Original DOC field equations', 'text', this.registry.uri(state.mount, 'binary/fields/reading.txt')));
      if (!route.startsWith('binary/')) entryRefs.push(navigationReference('Original DOC main-story reading', 'text', this.registry.uri(state.mount, 'binary/reading.txt')));
    }
    if (result.references) {
      const existing = new Set(result.references.map(reference => reference.uri));
      result.references.unshift(...entryRefs.filter(reference => !existing.has(reference.uri)));
    }
    await this.current(bound, 'window-return');
    return result;
  }
  pdfSource(bound: BoundResource, bytes: Buffer): Source {
    return { ...bound.source, open: async function* (signal) { aborted(signal); yield bytes; }, stat: async signal => {
      const current = await bound.source.stat(signal); return current && {...current, size: bytes.length};
    }};
  }
  async ensureLayout(bound: BoundResource) {
    return this.owner.flights.run(`${bound.state.mount}:word-layout`, async signal => {
      let state = await this.registry.load(bound.state.mount);
      if (state.word?.layout) return state;
      const pdf = await this.service.officePdf.convert({ source: bound.source, format: state.format, signal });
      if (!(pdf.pdf instanceof Uint8Array) || !Buffer.from(pdf.pdf).subarray(0, 5).equals(Buffer.from('%PDF-'))) fail('WORKER_PROTOCOL', 'Office provider returned invalid layout PDF.');
      const bytes = Buffer.from(pdf.pdf);
      const source = this.pdfSource(bound, bytes);
      const snapshot = await this.service.snapshot(source, 'pdf', signal);
      let inspected;
      try { inspected = await this.service.rendererWorker.request('inspect', {source: snapshot.file, format: 'pdf', pageLimit: false, config: this.service.config}, {signal, timeoutMs: this.service.config.pdfPageRenderTimeoutMs}); }
      finally { if (!this.service.rendererWorker.cleanupFailure) await rm(snapshot.directory, {recursive: true, force: true}); }
      const count = inspected.pageCount;
      if (!Number.isSafeInteger(count) || !count || count < 1) fail('WORKER_PROTOCOL', 'Office layout page count is invalid.');
      const warnings = [...new Set([...(pdf.inspection?.warnings ?? []), ...(pdf.missingFonts?.length ? [`Missing fonts: ${pdf.missingFonts.join(', ')}.`] : []),
        'Source-object mapping unknown. Visual fidelity unverified.',
        'Field evaluation is renderer-dependent; Word reading preserves stored results independently.',
        ...(state.format === 'doc' ? ['Original binary Word font coverage and normalization fidelity are unverified.'] : [])])];
      const pdfArtifact = await this.registry.putBytes(state, bytes, 'pdf');
      const { containerPreparation, docFieldVisibilityPreparation } = pdf.inspection ?? {};
      await this.current(bound, 'layout-publish', signal);
      return this.registry.locked(state.mount, current => {
        current.word ??= { generation: hash(current.key), projections: {} };
        current.word.layout ??= { pdfArtifact, pageCount: count, warnings, fingerprint: hash(bytes),
          ...(containerPreparation && { containerPreparation }), ...(docFieldVisibilityPreparation && { docFieldVisibilityPreparation }) };
        delete current.failures.layout;
        return current;
      }, signal);
    }, bound.args.signal).catch(async (caught:unknown)=>{
      const error=caught as DocumentError;
      const structured=!!caught&&typeof caught==='object';
      if(!bound.args.signal?.aborted&&failureCode(caught,'')!=='FS_ABORTED'){
        const recovery={file_path:this.registry.uri(bound.state.mount,'layout/recovery.txt')};
        await this.registry.locked(bound.state.mount,current=>{current.failures.layout={unit:'document layout',code:failureCode(error,'DOCUMENT_RENDER_FAILED'),message:failureSentence(error,'Document layout rendering failed unexpectedly.'),stage:'render',committedUnits:0,recovery};}).catch(()=>{});
        if(structured)error.details={...error.details,recovery};
      }
      throw caught;
    });
  }
  async layoutRecovery(bound: BoundResource): Promise<WordLeaf> {
    const state = await this.registry.load(bound.state.mount);
    const uri = (route: string) => this.readingUri(bound, route);
    const failure = state.failures.layout;
    const lines = [failure ? `Layout failed: ${failure.code}: ${diagnosticText(failure.message)}` : 'Layout has not failed or has not been requested',
      `Source: ${state.source.sourcePath}`,
      `Saved source: export ${JSON.stringify({file_path:uri(`original.${state.format}`),format:'original'})}`,
      'The original is downloadable source evidence. It is not an image resource',
      `Text and object recovery: ${uri('reading.txt')}`,
      `Complete source issues: ${uri('issues.txt')}`];
    const references: TextResource['references'] = [];
    const graph = state.word?.graphArtifact ? await this.graph(state) : undefined;
    if (graph) {
      const project = wordResourceProjector(graph, this.options(state));
      for (const object of graph.objects) {
        if (!['picture','object','ole','equation'].includes(object.kind)) continue;
        const route = wordObjectImageRoute(object.route);
        const preview = project(route);
        if (preview?.type !== 'image') continue;
        const address = uri(route);
        lines.push(`Saved preview (${object.sourceId}; ${object.route}): ${address}`);
        references.push(printedReference(`Saved preview ${object.route}`,'image',address,lines.length));
      }
    }
    if (!references.length) lines.push('No saved static previews are currently available. Export the original for a local document reader; no image recovery is claimed');
    const resource = {...text(lines, {failure:failure ?? null}, failure ? [{code:failure.code,severity:'warning',message:failure.message}] : []), references};
    return this.graphLeaf(state, resource, graph);
  }
  async layoutResource(bound: BoundResource, route: string): Promise<WordLeaf> {
    const state = await this.ensureLayout(bound), layout = state.word!.layout!;
    // Layout-wide caveats are disclosed once with the link to layout/meta.json.
    const alerts: ResourceAlert[] = layout.warnings.map(message => ({ code: 'WORD_LAYOUT_WARNING', message, severity: 'warning' }));
    const uri = (path: string) => this.readingUri(bound, path);
    const display = (path: string) => bound.args.modelRead ? path : uri(path);
    if (route === 'layout/index.txt') {
      const lines = [`Office layout, ${layout.pageCount} rendered page${layout.pageCount === 1 ? '' : 's'}`, ...layout.warnings.map(diagnosticText)];
      const references: ResourceReference[] = [];
      for (let page = 1; page <= layout.pageCount; page++) {
        const image = wordLayoutImageRoute(page), reading = `layout/pages/${page}/reading.txt`;
        lines.push(`Page ${page} — ${display(image)} | ${display(reading)}`);
        references.push(printedReference(`Rendered page ${page}`, 'image', uri(image), lines.length),
          printedReference(`Derived page ${page} reading`, 'text', uri(reading), lines.length));
      }
      return { state, resource: { ...text(lines, undefined, alerts), references } };
    }
    if (route === 'layout/meta.json') {
      const { pageCount, warnings, containerPreparation, docFieldVisibilityPreparation } = layout;
      const metadata = { pageCount, warnings, fieldEvaluation: state.format === 'docx' ? 'saved-results' : 'renderer-dependent',
        mapping: 'unknown', visualMatch: 'not-verified', containerPreparation, docFieldVisibilityPreparation };
      return { state, resource: text(JSON.stringify(metadata, null, 2).split('\n'), layout, alerts) };
    }
    const target = wordLayoutTextPage(route);
    if (!target) fail('RESOURCE_TYPE_MISMATCH', 'This layout resource is an image.');
    const { page, native } = target;
    if (page > layout.pageCount) fail('PAGE_OUT_OF_RANGE', 'Requested layout page does not exist.');
    const imageRoute = wordLayoutImageRoute(page);
    const imageUri = uri(imageRoute);
    const imageRecovery = `Image recovery: ${display(imageRoute)}`;
    const intro = bound.args.modelRead
      ? `[page ${page}${native ? ', native text in extractor order' : ''}]`
      : wordLayoutPageIntro(page, native);
    const withPageContext = (resource: TextResource): TextResource => target.diagnostics ? resource : ({
      ...resource,
      lines: [intro, ...resource.lines.slice(1, -1), imageRecovery],
      references: [printedReference(`Rendered page ${page}`, 'image', imageUri, resource.lines.length)],
    });
    const existing = state.word!.projections[route];
    if (existing) return { state, resource: withPageContext(await this.projection(state, existing)) };
    const source = this.pdfSource(bound, await this.registry.bytes(state, layout.pdfArtifact));
    try {
      const result = await this.service.derivePdfDocumentText({ source, format: 'pdf', page, signal: bound.args.signal });
      if (result.metadata.pageCount !== layout.pageCount) fail('PAGE_MAPPING_UNAVAILABLE', 'The extracted PDF page count differs from the frozen Word layout.');
      const diagnostics = JSON.parse(result.artifacts['diagnostics.json']!.toString('utf8')) as PdfTextDiagnostics;
      const detail = diagnostics.pages[0]!;
      const warnings = result.metadata.warnings ?? [];
      if (target.diagnostics) {
        const data = { ...detail, warnings };
        return { state, resource: text(JSON.stringify(data, null, 2).split('\n'), data) };
      }
      const raw = native ? (JSON.parse(result.artifacts['raw.json']!.toString('utf8')) as { pages: { page: number; text: string; nativeText?: string }[] }).pages[0] : undefined;
      const body = raw ? safeLines(split((raw.nativeText ?? raw.text).replace(/\r\n?/g, '\n').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f؜‎‏‪-‮⁦-⁩￾￿]/gu, character =>
        `\\u${character.charCodeAt(0).toString(16).padStart(4, '0')}`)), this.service.config.readMaxLineLength).lines
        : split(result.artifacts['reading.txt']!.toString('utf8')).slice(1);
      const pageAlerts = pdfPageAlerts(detail.alerts, page);
      const resource = text([wordLayoutPageIntro(page, native), ...body, `Image recovery: ${imageRoute}`],
        raw, [...alerts, ...warnings.map(alert), ...pageAlerts]);
      resource.representation = native ? 'word-layout-native-text-v1' : 'word-layout-page-reading-v1';
      resource.selection = `rendered Word page ${page}`;
      resource.semanticQuality = diagnostics.semanticQuality;
      resource.references.push(printedReference(`Rendered page ${page}`, 'image', this.registry.uri(state.mount, imageRoute), resource.lines.length));
      const artifact = await this.registry.putBytes(state, jsonBytes(resource), 'json');
      await this.current(bound, 'layout-page-text-publish');
      const published = await this.registry.locked(state.mount, current => current.word!.projections[route] ??= artifact, bound.args.signal);
      return { state, resource: withPageContext(published === artifact ? resource : await this.projection(state, published)) };
    } catch (caught) {
      if (target.diagnostics || bound.args.signal?.aborted || ['FS_ABORTED', 'DOCUMENT_SOURCE_CHANGED', 'DOCUMENT_RESOURCE_SOURCE_CHANGED'].includes(failureCode(caught, ''))) throw caught;
      const failure = `${failureCode(caught, 'DOCUMENT_PARSE_FAILED')}: ${failureSentence(caught, 'Document parsing failed unexpectedly.')}`;
      return { state, resource: { ...text([`Page text extraction failed: ${diagnosticText(failure)}`, `Source: ${state.source.sourcePath}; rendered page ${page}`, imageRecovery], undefined, [alert(`Page ${page}: ${failure}`)]),
        references: [printedReference(`Rendered page ${page}`, 'image', imageUri, 3)] } };
    }
  }
  private async renderDrawing(bound: BoundResource, ownerRoute: string, route: string): Promise<ResourceRenderResult> {
    const { state, graph } = await this.loadGraph(bound);
    const object = graph.objects.find(item => item.route === ownerRoute && item.kind === 'drawing');
    if (!object) fail('RESOURCE_NOT_FOUND', 'This Word drawing object does not exist.');
    if (!object.attributes.drawingLocator || !hasSourceXml(object)) {
      fail('RESOURCE_UNAVAILABLE', 'This Word drawing object has no renderable drawing XML.');
    }
    const dpi = bound.args.dpi ?? state.recipe.renderDpi;
    const binding = await this.service.officeHost.bind('renderImages', bound.args.signal);
    const cacheKey = hash(JSON.stringify(['word-drawing-render-v2', ownerRoute, dpi, binding.generation, state.word?.graphArtifact ?? '']));
    let stored = state.word?.previews?.[cacheKey];
    let width = 0, height = 0, missingFonts: string[] = [];
    let pngBytes: Buffer;
    if (stored) {
      pngBytes = await this.registry.bytes(state, stored);
      const dims = pngDimensions(pngBytes);
      width = dims.width;
      height = dims.height;
    } else {
      const rendered = await this.owner.flights.run(`${state.mount}:word-drawing:${cacheKey}`, async signal => {
        const drawingTarget = object.attributes.drawingLocator && typeof object.attributes.drawingLocator === 'object'
          ? { ...object, locator: object.attributes.drawingLocator as Record<string, unknown> }
          : object;
        const xmlMap = await this.evidence.sourceXml(state, graph, [drawingTarget], signal);
        const drawingXml = xmlMap.get(object.sourceId);
        if (!drawingXml) fail('RESOURCE_UNAVAILABLE', 'Source XML for this Word drawing is unavailable.');
        const pkgArtifact = wordPackageArtifact(graph);
        if (!pkgArtifact) fail('RESOURCE_UNAVAILABLE', 'Source Word package is unavailable for drawing rendering.');
        const packageBytes = await this.registry.bytes(state, pkgArtifact);
        const isolated = buildIsolatedDrawingDocx(packageBytes, drawingXml, this.service.config.maxInputBytes);
        const isolatedVersion = hash(isolated);
        const result = await binding.provider.renderImages({
          extension: 'docx',
          pages: [1],
          dpi,
          maxImages: 1,
          maxPixels: Math.min(this.service.config.maxImagePixels, OFFICE_RENDER_MAX_PIXELS),
          maxDimension: Math.min(this.service.config.maxImageDimension, OFFICE_RENDER_MAX_DIMENSION),
          maxBytes: this.service.config.maxImageBytes,
          source: {
            key: `word-drawing:${state.mount}:${cacheKey}`,
            version: isolatedVersion,
            bytes: isolated.length,
            read: async () => ({ bytes: isolated, version: isolatedVersion }),
          },
        }, signal);
        const first = result.images[0];
        if (!first?.png?.length) fail('RENDER_FAILED', 'Office converter returned no image for this Word drawing.');
        const trimmed = await trimRenderedDrawingPng(Buffer.from(first.png));
        const artifact = await this.registry.putBytes(state, trimmed.image, 'png');
        await this.current(bound, 'drawing-render-publish', signal);
        await this.registry.locked(state.mount, current => {
          if (current.word) (current.word.previews ??= {})[cacheKey] ??= artifact;
          return current;
        }, signal);
        return { artifact, image: trimmed.image, width: trimmed.width, height: trimmed.height, missingFonts: result.missingFonts ?? [] };
      }, bound.args.signal);
      stored = rendered.artifact;
      pngBytes = rendered.image;
      width = rendered.width;
      height = rendered.height;
      missingFonts = rendered.missingFonts;
    }
    await this.current(bound, 'drawing-render-return');
    const fontAlert = missingFonts.length ? missingFontsAlert(missingFonts) : undefined;
    return {
      width,
      height,
      dpi,
      mimeType: 'image/png',
      renderer: 'dsh-office-kit',
      warnings: [],
      pageKind: 'rendered-page',
      image: pngBytes,
      source: this.owner.sourceDto(state),
      mount: state.mount,
      resourceUri: this.registry.uri(state.mount, route),
      representation: 'word-drawing-image-v1',
      selectionLabel: `rendered Word drawing ${ownerRoute}`,
      evidenceKind: 'rendered-page',
      label: { format: state.format, evidence: 'rendered page' },
      alerts: fontAlert ? [fontAlert] : [],
    };
  }
  async render(bound: BoundResource, route?: string, output = bound.args.imageOutput ?? 'png'): Promise<ResourceRenderResult> {
    let state = bound.state;
    if (route && !route.startsWith('layout/')) {
      const binary = route.startsWith('binary/');
      const drawingMatch = !binary ? /^(.+\/drawings\/[1-9]\d*)\/image\.png$/u.exec(route) : null;
      if (drawingMatch) {
        return this.renderDrawing(bound, drawingMatch[1]!, route);
      }
      const preview = !binary ? await this.bodyWindows.preview(state, route) : undefined;
      if (preview) return this.savedPreview(bound, state, { source: { origin: 'original' } }, route, preview, output);
      const selected = binary ? await this.ensureBinaryGraph(bound) : await this.loadGraph(bound); state = selected.state;
      const recipe = projectWordResource(selected.graph, binary ? this.binaryRoute(route) : route, binary ? this.binaryOptions(state) : this.options(state));
      return this.savedPreview(bound,state,selected.graph,route,recipe,output);
    }
    state = await this.ensureLayout(bound);
    const layout = state.word!.layout!;
    const page = route ? wordLayoutImagePage(route) : bound.args.page ?? (layout.pageCount === 1 ? 1 : undefined);
    if (!page) fail('PAGE_REQUIRED', `Choose a rendered page using ${this.registry.uri(state.mount, 'layout/index.txt')}.`);
    if (!Number.isSafeInteger(page) || page < 1 || page > layout.pageCount) fail('PAGE_OUT_OF_RANGE', 'Requested layout page does not exist.');
    const dpi = bound.args.dpi ?? state.recipe.renderDpi;
    const dpiKey = String(dpi);
    const defaultRoute = wordLayoutImageRoute(page);
    route = route ?? defaultRoute;
    const existing = state.resources[route] as ImageResource | undefined;
    let matchedVariant = existing?.type === 'image'
      ? (existing.variants?.[dpiKey] ?? (existing.artifact && existing.metadata && (existing.metadata.dpi ?? state.recipe.renderDpi) === dpi
        ? { artifact: existing.artifact, imageHash: existing.imageHash!, renderIdentity: existing.renderIdentity ?? '', metadata: existing.metadata }
        : undefined))
      : undefined;
    if (!matchedVariant) {
      const source = this.pdfSource(bound, await this.registry.bytes(state, layout.pdfArtifact));
      const rendered = await this.service.derive('render_page', { source, format: 'pdf', page, dpi,
        signal: bound.args.signal, derivation: { wordLayout: layout.fingerprint } });
      const artifact = await this.registry.putBytes(state, rendered.image, 'png');
      const { image, ...metadata } = rendered;
      const imageHash = hash(image);
      const renderIdentity = hash(jsonBytes({ fingerprint: rendered.renderFingerprint, dpi, width: rendered.width, height: rendered.height }));
      const variantMetadata = { ...metadata, dpi, warnings: [...layout.warnings, ...(metadata.warnings ?? [])], pageKind: 'rendered-page' };
      const variant = { artifact, imageHash, renderIdentity, ...(rendered.renderFingerprint ? { renderFingerprint: rendered.renderFingerprint } : {}), metadata: variantMetadata };
      await this.current(bound, 'rendered-page-publish');
      let committedVariant: ImageVariant = variant;
      await this.registry.locked(state.mount, current => {
        const previous = current.resources[defaultRoute] as ImageResource | undefined;
        const existingVariant = previous?.variants?.[dpiKey]
          ?? (previous?.artifact && previous.metadata && (previous.metadata.dpi ?? state.recipe.renderDpi) === dpi
            ? { artifact: previous.artifact, imageHash: previous.imageHash!, renderIdentity: previous.renderIdentity ?? '', metadata: previous.metadata }
            : undefined);
        if (existingVariant) {
          committedVariant = existingVariant;
          return current;
        }
        const variants = { ...(previous?.variants ?? {}), [dpiKey]: variant };
        const keepPrimary = Boolean(previous?.artifact && previous.metadata?.dpi !== dpi);
        const next: ImageResource = {
          ...(previous ?? { type: 'image', page, selection: `rendered Word page ${page}`, evidenceKind: 'rendered-page' }),
          ...(keepPrimary ? {} : { artifact, imageHash, renderIdentity, metadata: variantMetadata }),
          variants,
        };
        delete next.digest;
        this.registry.publish(current, defaultRoute, next, true);
        return current;
      }, bound.args.signal);
      route = defaultRoute;
      matchedVariant = committedVariant;
    }
    const bytes = await this.registry.bytes(state, matchedVariant.artifact);
    if (hash(bytes) !== matchedVariant.imageHash) fail('RESOURCE_REPRODUCTION_MISMATCH', 'Word layout image integrity failed.');
    await this.current(bound, 'rendered-page-return');
    return {
      ...matchedVariant.metadata,
      dpi: matchedVariant.metadata.dpi ?? dpi,
      image: bytes,
      source: this.owner.sourceDto(state),
      mount: state.mount,
      resourceUri: this.registry.uri(state.mount, route!),
      representation: 'word-layout-image-v1',
      selectionLabel: `rendered Word page ${page}`,
      ...(layout.docFieldVisibilityPreparation && { docFieldVisibilityPreparation: layout.docFieldVisibilityPreparation }),
      evidenceKind: 'rendered-page',
      label: { format: state.format, unitKind: 'page', index: page, total: layout.pageCount, evidence: 'rendered page' },
      alerts: (matchedVariant.metadata.warnings ?? []).map(alert),
    };
  }
  async renderBatch(bound: BoundResource, requestedPages: PageSelection): Promise<ResourceRenderBatchResult> {
    const parsedUri = bound.args.resourceUri ? parseResourceUri(bound.args.resourceUri, { preferImage: true }) : undefined;
    if (parsedUri && parsedUri.nodeLevel !== 'A') {
      const single = await this.render(bound, parsedUri.route, bound.args.imageOutput ?? 'attachment');
      const source = this.owner.sourceDto(bound.state, bound.version, bound.useStableAlias);
      return {
        items: [single],
        root: source.versionRoot ?? resourceUri(source.mount, ''),
        source,
        ...(single.dpi !== undefined ? { dpi: single.dpi } : {}),
        ...(single.label.total !== undefined ? { unitTotal: single.label.total } : {}),
        alerts: single.alerts ?? [],
      };
    }
    const state = await this.ensureLayout(bound);
    const layout = state.word!.layout!;
    const dpi = bound.args.dpi ?? state.recipe.renderDpi;
    const baseMaxImages = bound.args.modelRead
      ? this.service.config.maxReadImages
      : (typeof bound.args.maxImages === 'number'
        ? Math.min(this.service.config.maxDocumentPages, bound.args.maxImages)
        : this.service.config.maxReadImages);
    const maxImages = Math.min(
      baseMaxImages,
      bound.args.maxImages ?? baseMaxImages,
      bound.args.imageLimits?.maxImagesPerMessage ?? baseMaxImages,
    );
    const stage = bound.args.modelRead ? 'render' : 'export';
    const pages = resolvePages(requestedPages, layout.pageCount, maxImages, stage);
    if (!pages.length) fail('INVALID_ARGUMENT', 'pages must select at least one page.');
    if (pages.length > maxImages) {
      throw new DocumentError('DOCUMENT_TOO_LARGE',
        `Selected ${pages.length} pages, exceeding the ${maxImages}-image limit per read. Specify fewer pages.`,
        { stage: 'render', pageCount: layout.pageCount, maxDocumentPages: maxImages });
    }
    const outOfRange = pages.find(page => !Number.isSafeInteger(page) || page < 1 || page > layout.pageCount);
    if (outOfRange !== undefined) fail('PAGE_OUT_OF_RANGE', `Page must be from 1 to ${layout.pageCount}.`);
    const dpiKey = String(dpi);
    const cachedByPage = new Map<number, { route: string; metadata: import('./resource-types.js').ImageMetadata; selection: string; bytes: Buffer }>();
    const missing: number[] = [];
    for (const page of pages) {
      const route = wordLayoutImageRoute(page);
      const existing = state.resources[route];
      if (existing?.type === 'image') {
        this.registry.verify(existing);
        const variant = existing.variants?.[dpiKey]
          ?? (existing.artifact && existing.metadata && (existing.metadata.dpi ?? state.recipe.renderDpi) === dpi
            ? { artifact: existing.artifact, imageHash: existing.imageHash!, metadata: existing.metadata }
            : undefined);
        if (variant) {
          const bytes = await this.registry.bytes(state, variant.artifact);
          if (hash(bytes) !== variant.imageHash) fail('RESOURCE_REPRODUCTION_MISMATCH', 'Word layout image integrity failed.');
          cachedByPage.set(page, { route, metadata: variant.metadata, selection: existing.selection, bytes });
          continue;
        }
      }
      missing.push(page);
    }
    if (missing.length) {
      const pdfBytes = await this.registry.bytes(state, layout.pdfArtifact);
      const batch = await this.service.renderPdfPages({
        source: this.pdfSource(bound, pdfBytes),
        format: 'pdf',
        pages: missing,
        dpi,
        maxImages,
        maxTotalImageBytes: bound.args.maxTotalImageBytes,
        imageLimits: bound.args.imageLimits,
        signal: bound.args.signal,
        derivation: { wordLayout: layout.fingerprint },
      });
      const staged: { page: number; imageHash: string; renderIdentity: string; variant: import('./resource-types.js').ImageVariant; bytes: Buffer }[] = [];
      for (const rendered of batch.items) {
        const artifact = await this.registry.putBytes(state, rendered.image, 'png');
        const { image, ...metadata } = rendered;
        const page = rendered.page!;
        const imageHash = hash(image);
        const renderIdentity = hash(jsonBytes({ fingerprint: rendered.renderFingerprint, dpi, width: rendered.width, height: rendered.height }));
        staged.push({
          page,
          imageHash,
          renderIdentity,
          bytes: image,
          variant: {
            artifact,
            imageHash,
            renderIdentity,
            ...(rendered.renderFingerprint ? { renderFingerprint: rendered.renderFingerprint } : {}),
            metadata: { ...metadata, dpi, warnings: [...layout.warnings, ...(metadata.warnings ?? [])], pageKind: 'rendered-page' },
          },
        });
      }
      await this.current(bound, 'rendered-page-publish');
      const committed = new Map<number, ImageVariant>();
      await this.registry.locked(state.mount, current => {
        for (const item of staged) {
          const target = wordLayoutImageRoute(item.page);
          const previous = current.resources[target] as ImageResource | undefined;
          const existingVariant = previous?.variants?.[dpiKey]
            ?? (previous?.artifact && previous.metadata && (previous.metadata.dpi ?? state.recipe.renderDpi) === dpi
              ? { artifact: previous.artifact, imageHash: previous.imageHash!, renderIdentity: previous.renderIdentity ?? '', metadata: previous.metadata }
              : undefined);
          if (existingVariant) {
            committed.set(item.page, existingVariant);
            continue;
          }
          const variants = { ...(previous?.variants ?? {}), [dpiKey]: item.variant };
          const keepPrimary = Boolean(previous?.artifact && previous.metadata?.dpi !== dpi);
          const next: ImageResource = {
            ...(previous ?? { type: 'image', page: item.page, selection: `rendered Word page ${item.page}`, evidenceKind: 'rendered-page' }),
            ...(keepPrimary ? {} : { artifact: item.variant.artifact, imageHash: item.imageHash, renderIdentity: item.renderIdentity, metadata: item.variant.metadata }),
            variants,
          };
          delete next.digest;
          this.registry.publish(current, target, next, true);
          committed.set(item.page, item.variant);
        }
        return current;
      }, bound.args.signal);
      for (const item of staged) {
        const chosen = committed.get(item.page) ?? item.variant;
        const bytes = chosen === item.variant ? item.bytes : await this.registry.bytes(state, chosen.artifact);
        cachedByPage.set(item.page, { route: wordLayoutImageRoute(item.page), metadata: chosen.metadata, selection: `rendered Word page ${item.page}`, bytes });
      }
    }
    await this.current(bound, 'rendered-page-return');
    const source = this.owner.sourceDto(state, bound.version, bound.useStableAlias);
    const items: ResourceRenderResult[] = pages.map(page => {
      const entry = cachedByPage.get(page)!;
      const metadata = entry.metadata;
      return {
        ...metadata,
        dpi: metadata.dpi ?? dpi,
        image: entry.bytes,
        source,
        mount: state.mount,
        resourceUri: this.registry.uri(state.mount, entry.route),
        representation: 'word-layout-image-v1',
        selectionLabel: entry.selection,
        ...(layout.docFieldVisibilityPreparation ? { docFieldVisibilityPreparation: layout.docFieldVisibilityPreparation } : {}),
        evidenceKind: 'rendered-page',
        label: { format: state.format, unitKind: 'page', index: page, total: layout.pageCount, evidence: 'rendered page' },
        alerts: (metadata.warnings ?? []).map(alert),
      };
    });
    const missingFontMatch = layout.warnings
      .map(text => /^Office export reports missing fonts \(([^)]+)\)/u.exec(text)?.[1])
      .filter((value): value is string => Boolean(value));
    const alerts = [
      ...(missingFontMatch.length ? [missingFontsAlert(missingFontMatch.flatMap(list => list.split(/,\s*/u).filter(Boolean)))!] : []),
      ...items.flatMap(item => item.alerts ?? []),
    ];
    return {
      items,
      root: source.versionRoot ?? resourceUri(source.mount, ''),
      source,
      dpi,
      unitTotal: layout.pageCount,
      alerts: distinctLeafAlerts(alerts),
    };
  }
  private async savedPreview(bound: BoundResource, state: ResourceState, evidence: WordEvidenceSource, route: string, projected: ReturnType<typeof projectWordResource>,
    output: 'attachment' | 'png'): Promise<ResourceRenderResult> {
    if (!projected || projected.type !== 'image' || !projected.artifact && !projected.wordPreview) fail('UNSUPPORTED_REPRESENTATION', 'A verified static preview is unavailable; read the object recovery resource.');
    const original = output === 'attachment' ? await this.evidence.original(state, evidence, projected, bound.args.signal) : undefined;
    const pixels = original ?? await this.savedPng(bound, state, evidence, projected);
    await this.current(bound, 'saved-preview-return');
    return {
      ...projected.metadata,
      ...pixels,
      source: this.owner.sourceDto(state),
      mount: state.mount,
      resourceUri: this.registry.uri(state.mount, route),
      representation: 'word-static-preview-v1',
      evidenceKind: 'saved-preview',
      label: { format: state.format, evidence: 'saved preview' },
      selectionLabel: projected.selection,
      alerts: [alert('Saved media/preview; object content and original page appearance are not independently verified.')],
    };
  }
  private async savedPng(bound: BoundResource, state: ResourceState, evidence: WordEvidenceSource, projected: ImageResource) {
    const recipe: ImageResource = projected.artifact ? projected : await this.evidence.preview(bound, state, evidence, projected);
    const bytes = await this.registry.bytes(state, recipe.artifact!);
    if (hash(bytes) !== recipe.imageHash) fail('RESOURCE_REPRODUCTION_MISMATCH', 'Word preview bytes failed integrity verification.');
    const width = recipe.metadata?.width, height = recipe.metadata?.height;
    if (!width || !height) fail('WORKER_PROTOCOL', 'Word preview dimensions are missing.');
    if (!isPngOf(bytes, width, height)) fail('RESOURCE_REPRODUCTION_MISMATCH', 'Word preview PNG differs from its recorded dimensions.');
    return { image: bytes, mimeType: 'image/png' as const, width, height };
  }
  async readNormalizedSource(bound: BoundResource): Promise<{ bytes: Buffer; alerts: ResourceAlert[] }> {
    const state = await this.ensureGraph(bound);
    const graph = await this.graph(state);
    const artifact = (graph.normalization as { sourceArtifact?: string } | undefined)?.sourceArtifact;
    if (!artifact) fail('RESOURCE_NOT_FOUND', 'No normalized source artifact exists.');
    const bytes = await this.registry.bytes(state, artifact);
    return {
      bytes,
      alerts: [{ code: 'WORD_NORMALIZED_SOURCE', severity: 'warning', message: 'Normalized Office evidence; original binary fidelity is unverified.' }],
    };
  }
  async exportObjectXml(bound: BoundResource, route: string): Promise<{ xml: string; selection: string; alerts: ResourceAlert[] }> {
    const selected = await this.loadGraph(bound);
    const state = selected.state;
    const ownerRoute = route.endsWith('/source.xml')
      ? route.slice(0, -'/source.xml'.length)
      : route.replace(/\/(?:reading\.txt|grid\.txt|data\.json|recovery\.txt|table\.html|latex\.txt|candidate\.txt)$/, '');
    const node = selected.graph.objects.find(object => object.route === ownerRoute);
    const xml = node && (await this.evidence.sourceXml(state, selected.graph, [node], bound.args.signal)).get(node.sourceId);
    if (!node || xml === undefined) {
      fail('RESOURCE_NOT_FOUND', 'The selected Word object has no source XML fragment; pass a Word object URI such as .../source.xml or .../tables/1/grid.txt.');
    }
    return {
      xml,
      selection: `${node.route}/source.xml`,
      alerts: [{
        code: 'WORD_RESERIALIZED_SOURCE',
        severity: 'info',
        message: node.attributes.sourceXmlKind === 'reserialized-bookmark-range'
          ? 'This XML contains source bookmark boundaries in a generated wrapper; original EQ instruction evidence is in the object data. It is not an original XML subtree or byte slice.'
          : 'This namespace-complete XML subtree is reserialized evidence, not an original byte slice.',
      }],
    };
  }
  async exportContent(
    bound: BoundResource,
    route: string,
    options: { format: ExtractExportFormat; includeAssets: boolean; includeEvidence: boolean; assetLinkPrefix: string; evidenceLinkPrefix?: string },
  ): Promise<PreparedExport> {
    const { format, includeAssets, includeEvidence, assetLinkPrefix, evidenceLinkPrefix = 'evidence' } = options;
    let state = bound.state;
    const selected = await this.resource(bound, route);
    state = selected.state;
    const resource = selected.resource;
    const alerts: ResourceAlert[] = [...resource.alerts];
    const originalBinary = route.startsWith('binary/');
    const graphArtifact = originalBinary ? state.word?.binaryGraphArtifact : state.word?.graphArtifact;
    const graph = graphArtifact ? selected.verifiedGraph ?? await this.graph(state, graphArtifact) : undefined;
    const projectionRoute = originalBinary ? this.binaryRoute(route) : route;
    const projectionOptions = originalBinary ? this.binaryOptions(state) : this.options(state);
    const sourceName = state.source.embedding?.filename ?? bound.source.path;
    const title = safeExportStem(sourceName);
    const main = defaultMainFileName(format, sourceName, state.format);

    if (format === 'csv' || format === 'tsv') {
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
      const output = exportDelimited(sizedTable, format === 'csv' ? ',' : '\t', { maxExportBytes: this.service.config.maxArtifactBytes });
      const evidenceFiles: ExportFile[] = includeEvidence
        ? [{ name: 'semantics.json', data: output.semanticsBytes ?? jsonBytes(output.metadata), encoding: 'utf8' }]
        : [];
      checkedExportBytes(output.bytes.length + evidenceFiles.reduce((n, f) => n + f.data.length, 0), this.service.config.maxArtifactBytes);
      await this.current(bound, 'export-return');
      return {
        format,
        category: 'extract',
        source: this.owner.sourceDto(state, bound.version),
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
    const collector = new ExportAssetCollector(this.service.config.maxArtifactBytes, assetLinkPrefix);
    const links = new Map<string, string>();
    let assetsCoverage: PreparedExport['coverage']['assets'] = refs.length ? (includeAssets ? 'complete' : 'not-requested') : 'not-applicable';

    const evidenceRefs = includeEvidence && format !== 'json'
      ? references.filter(ref => ref.kind !== 'image' && ref.uri).map(ref => ({ ref, path: parseResourceUri(ref.uri!).route }))
      : [];
    const xmlOwners = new Set<string>();
    for (const { path } of evidenceRefs) {
      const owner = /^(.*)\/(?:data\.json|source\.xml|recovery\.txt)$/.exec(originalBinary ? this.binaryRoute(path) : path)?.[1];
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
      ? await this.withSourceXml(state, graph, projectionOptions, [...xmlObjects.values()], bound.args.signal)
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
            ? await this.savedPreview(bound, state, graph!, imageRoute, localEvidence(originalBinary ? this.binaryRoute(imageRoute) : imageRoute), 'attachment')
            : await this.render(bound, imageRoute, 'attachment');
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

    if (includeEvidence) {
      const bindingScope = portableSession?.raw ?? scoped ?? whole;
      const fieldBindings = bindingScope && wordOriginalFieldBindings(bindingScope, route);
      if (fieldBindings) evidenceFiles.push({ name: 'original-field-bindings.json', data: jsonBytes(fieldBindings), encoding: 'utf8' });
      if (graphArtifact || route.startsWith('binary/storages/') || route.startsWith('binary/fields/')) {
        const accounting = evidenceScope
          ? evidenceScope.coverage?.accountingBasis === 'projected-source-responsibility'
            ? evidenceScope.coverage : projectWordCoverage(evidenceScope, this.options(state))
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
        const legacy = whole?.legacy as { objects?: LegacyObjectEvidence[]; fieldEvidence?: LegacyFieldInventory; originalSha256?: string } | undefined;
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
          const raw = resource.raw as LegacyObjectEvidence;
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
          ? await this.evidence.parts(state, graph, sourceObjects.flatMap(object => Array.isArray(object.attributes.embeddedSources)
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
            ? (await this.resource(bound, path)).resource
            : localEvidence?.(originalBinary ? this.binaryRoute(path) : path) ?? null;
          if (!item || item.type === 'image') throw new Error('No local text evidence exists for this reference.');
          let data: Buffer;
          const selectedRoute = originalBinary ? this.binaryRoute(path) : path;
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
        const legacy = JSON.parse((await this.registry.bytes(state, state.word!.legacyArtifact!)).toString()) as { fieldEvidence?: LegacyFieldInventory };
        const uri = (path: string) => this.pinnedUri(bound, path);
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
    checkedExportBytes(totalBytes, this.service.config.maxArtifactBytes);
    await this.current(bound, 'export-return');
    const knownLoss = evidenceScope?.issues?.some(issue => issue.knownLoss)
      || evidenceScope?.coverage?.semanticQuality === 'known-loss'
      || alerts.some(a => a.code === 'KNOWN_LOSS');
    return {
      format,
      category: 'extract',
      source: this.owner.sourceDto(state, bound.version),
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
}
