import type { DocumentResources } from './document-resources.js';
import type { BoundResource, ResourceState, TextResource, ResourceRenderResult, ResourceRenderBatchResult, ImageResource, ResourceAlert, ResourceReference, PreparedBundleExport, ExportFile } from './resource-types.js';
import type { WindowCandidate } from './read-window-types.js';
import type { FrozenReading, ReadingProjection } from './reading-navigation.js';
import type { Source } from './service-types.js';
import type { WordEvidenceRoute, WordGraph, WordObject, WordProjectionOptions } from './word-types.js';
import { projectWordReading, projectWordMetadata, projectWordResource, wordResourceProjector, projectWordCoverage, exportWordGraph, prepareWordPortableExport } from './word-projector.js';
import { scanWord } from './word-scan.js';
import type { WordScan } from './word-scan.js';
import { decodeWordGraphStore, readWordMetadataHead } from './word-graph-store.js';
import type { WordProjectionLimits, WordReadingRequest } from './word-reader-types.js';
import { addWordSourceAlerts, hasOriginalFieldEquations, isBodyReading, isStoredWordLeaf, storedViewBytes, storedWordView } from './word-reading-view.js';
import type { StoredWordResource } from './word-reading-view.js';
import { isWordEvidenceRoute, WordEvidenceWindows } from './word-evidence-windows.js';
import { WordSourceEvidence, type WordEvidenceSource } from './word-source-evidence.js';
import { isPngOf } from './office-static-png.js';
import { WordBodyWindows } from './word-body-windows.js';
import { WordInventoryWindows, wordInventoryRoute } from './word-inventory-windows.js';
import { wordLayoutImagePage, wordLayoutImageRoute, wordObjectImageRoute } from './word-image-routes.js';
import { hasSourceXml } from './word-source-xml.js';
import { hash, jsonBytes, parseResourceUri } from './resource-registry.js';
import { IMAGE_RESOURCE_LEAF, resourceUri } from './resource-uri.js';
import { DocumentError, aborted } from './errors.js';
import { readArtifact } from './cache.js';
import { allImagePages, checkedExportBytes, parsePages } from './export-options.js';
import { missingFontsAlert } from './office-export.js';
import { rm } from 'node:fs/promises';
import { compactWordSourceMap, wordReadingJson, wordAccounting, compactWordEvidence, wordOriginalFieldBindings } from './word-export.js';
import { legacyFieldResource, type LegacyFieldInventory, type LegacyFieldEvidence } from './word-legacy-fields.js';
import { distinctLeafAlerts, lineRange, publicAlerts } from './reading-facts.js';
import { pdfPageAlerts, type PdfTextDiagnostics } from './pdf-resources.js';
import { safeLines, split } from './resource-projection-utils.js';
import { imageExtension } from './image-delivery.js';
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
    const legacyReport = bound.state.format === 'doc' && ['meta.json', 'normalization/report.json'].includes(route);
    if (!index && !legacyReport) return resource;
    const stable = resourceUri(bound.state.alias ?? bound.state.mount, '');
    const root = this.readingUri(bound, '');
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
  private scan(state: ResourceState, bound: BoundResource, signal: AbortSignal, originalBinary = false, evidence?: WordEvidenceRoute): Promise<WordScan> {
    return scanWord(this.service, { registry: this.registry, state, reading: this.readingRequest(state), evidence }, { ...bound.args, signal }, originalBinary);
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
      uri(/^(?:binary\/|layout\/|legacy\/|original\.)/.test(route) ? route : `binary/${route}`) };
  }
  binaryRoute(route: string) {
    return ['binary/reading.txt','binary/body/reading.txt','binary/data.json','binary/source-map.json','binary/index.txt','binary/diagnostics.txt','binary/coverage.json','binary/issues.txt','binary/issues.jsonl','binary/meta.json','binary/review/reading.txt','binary/review/changes.json'].includes(route) ? route.slice(7) : route;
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
    resource.alerts.unshift({code:'WORD_ORIGINAL_BINARY_SOURCE',severity:'warning',impact:'degraded',message:'Reading uses original DOC main-story text, admitted field equations and saved cached-image previews. Outside those fields, hidden/deleted text and formatting are not resolved; unmapped objects and other stories remain partial. This reading is independent of Office normalization.'});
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
          await this.registry.locked(state.mount, current => { current.failures.normalization = {unit:'original binary',code:failureCode(error,'DOCUMENT_CONVERSION_FAILED'),message:failureSentence(error,'Document normalization failed unexpectedly.'),stage:'normalize',committedUnits:0,recovery:{file_path:this.registry.uri(state.mount,'normalization/report.json')}}; },signal);
          if (structured) error.details = {...error.details,recovery:{file_path:this.registry.uri(state.mount,'normalization/report.json')}};
        }
        throw caught;
      }
      await this.current(bound, 'graph-publish', signal);
      let evidenceFailure: WordScan['evidenceFailure'];
      const published = await this.registry.locked(state.mount, current => {
        if (current.word?.graphArtifact) return current;
        const projections = current.word?.projections ?? {};
        if (scan.readingArtifact) projections['reading.txt'] = projections['body/reading.txt'] = scan.readingArtifact;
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
  async resource(bound: BoundResource, route: string): Promise<WordLeaf> {
    const uri = (path: string) => this.readingUri(bound, path);
    if (route.startsWith('binary/')) return this.binaryResource(bound,route);
    if (route === 'layout/recovery.txt') return this.layoutRecovery(bound);
    if (route.startsWith('layout/')) return this.layoutResource(bound, route);
    if (route === `original.${bound.state.format}`) return { state: bound.state, resource: text(['Original source bytes; use export with format=source to save the unchanged file.']) };
    if(route==='normalization/source.docx'){
      const state=await this.ensureGraph(bound), graph=await this.graph(state);
      if(!(graph.normalization as {sourceArtifact?:string}|undefined)?.sourceArtifact)throw new DocumentError('DOCUMENT_RESOURCE_UNAVAILABLE','No normalized DOCX was produced. Read normalization/report.json for the failure and original binary fallback.',{reason:'normalization-unavailable',recovery:{file_path:uri('normalization/report.json')}});
      return { state, resource: text(['Normalized DOCX evidence, not the original binary Word source. Use export format=source on this resource.']) };
    }
    if (bound.state.format==='doc' && (route.startsWith('legacy/')||['index.txt','meta.json','normalization/report.json'].includes(route))) {
      const state=await this.ensureLegacy(bound);
      const legacy=JSON.parse((await this.registry.bytes(state,state.word!.legacyArtifact!)).toString()) as {objects:LegacyObjectEvidence[];fieldEvidence?:LegacyFieldInventory};
      if (route.startsWith('legacy/fields/')) return { state, resource: legacyFieldResource(legacy.fieldEvidence,route,uri) };
      if(route==='index.txt'){
        const graph=state.word?.graphArtifact?await this.graph(state):undefined;
        const normalized=graph?projectWordResource(graph,'index.txt',{ ...this.options(state), uri }) as TextResource:null;
        return { state, resource: text([...(normalized?.lines??[`Body (normalized when requested): ${uri('reading.txt')}`]),
        'Original binary inventory: partial; normalized correspondence unknown.',
        ...(legacy.fieldEvidence ? [`Original main-story field equations: ${uri('legacy/fields/reading.txt')}`,
          `Original field identity index: ${uri('legacy/fields/index.txt')}`] : []),
        `Original main-story reading: ${uri('binary/body/reading.txt')}`,
        `Provenance: ${uri('normalization/report.json')}`,`Layout discovery: ${uri('layout/index.txt')}`,
        `Original bytes: ${uri('original.doc')}`,...((graph?.normalization as {sourceArtifact?:string}|undefined)?.sourceArtifact?[`Normalized bytes: ${uri('normalization/source.docx')}`]:[]),...legacy.objects.map(o=>`Storage evidence: ${uri(`${o.route}/data.json`)}`)]) };
      }
      if(route==='meta.json'||route==='normalization/report.json'){
        const graph=state.word?.graphArtifact?await this.graph(state):undefined;
        const value={source:state.source,normalization:graph?.normalization??{execution:state.failures.normalization?'blocked-or-failed':'not-requested',failure:state.failures.normalization??null},mapping:'unknown',
          recovery:{call:{file_path:uri('layout/index.txt')},scope:'document',mapping:'unknown',state:state.failures.layout?'failed':state.word?.layout?'ready':'not-requested'},original:uri('original.doc'),legacy};
        return { state, resource: text(JSON.stringify(value,null,2).split('\n'),value) };
      }
      const match=/^legacy\/objects\/([1-9]\d*)\/(data\.json|latex\.txt|recovery\.txt)$/.exec(route),item=match?legacy.objects[Number(match[1])-1]:undefined;
      if(!item)fail('RESOURCE_NOT_FOUND','This original DOC storage is not inventoried.');
      if(route.endsWith('/latex.txt')){
        const math=item.embeddedMath??[];
        if(!math.length)throw new DocumentError('DOCUMENT_RESOURCE_UNAVAILABLE','This original DOC storage has no recognized formula stream; inspect its data and recovery resources.',{reason:'legacy-math-unavailable'});
        const alerts:ResourceAlert[]=[{code:'DOC_STORAGE_MATH_EVIDENCE',severity:'warning',message:'Original storage equations are evidence only; live use and correspondence to body occurrences remain unverified.'}];
        const lines=['% Original DOC storage evidence; live use and body position are unverified.'];
        for(const entry of math){
          lines.push(`% Stream: ${JSON.stringify(entry.path)}; status=${entry.status}`,entry.text??`% Conversion unavailable: ${entry.code}: ${entry.message}`);
          for(const diagnostic of entry.diagnostics??[])lines.push(`% ${diagnostic.code}: ${diagnostic.message}; decoder byte ${diagnostic.offset}; stream byte ${diagnostic.streamOffset??'unknown'}`);
          if(entry.status==='unavailable'||entry.diagnostics?.length)alerts.push({code:'DOC_STORAGE_MATH_PARTIAL',severity:'warning',message:`${entry.path}: ${entry.message??entry.diagnostics?.map(d=>d.message).join('; ')}`});
        }
        return { state, resource: text(lines,item,alerts) };
      }
      return { state, resource: route.endsWith('data.json')?text(JSON.stringify(item,null,2).split('\n'),item):text(['Storage existence is known; live use and source instance correspondence are unknown.',`Document layout discovery: read ${JSON.stringify({file_path:uri('layout/index.txt')})}`],item) };
    }
    const prior = await this.registry.load(bound.state.mount);
    const cached = prior.word?.projections[route];
    if (cached) return { state: prior, resource: await this.projection(prior, cached) };
    const state = await this.ensureGraph(bound);
    const scanned = state.word?.projections[route];
    if (scanned) return { state, resource: await this.projection(state, scanned) };
    const graphArtifact = state.word?.graphArtifact, quality = state.word?.metadataQuality;
    if (state.format === 'docx' && route === 'meta.json' && graphArtifact && quality?.graphArtifact === graphArtifact) {
      const head = await readWordMetadataHead(observe => this.registry.verifyBytes(state, graphArtifact, observe));
      this.verifyGraphSource(state, head);
      return { ...this.graphLeaf(state, projectWordMetadata(head, { ...this.options(state), uri }, quality.knownLoss)),
        verifiedMetadata: true };
    }
    const graph = await this.graph(state);
    let published: string | undefined;
    if (route === 'normalization/report.json') return { state, resource: text(JSON.stringify({normalization: graph.normalization, legacy: graph.legacy, mapping: 'unknown'}, null, 2).split('\n'), {normalization: graph.normalization, legacy: graph.legacy, mapping: 'unknown'}) };
    const legacyMatch = /^legacy\/objects\/([1-9]\d*)\/(data\.json|recovery\.txt)$/.exec(route);
    if (legacyMatch) {
      const record = (graph.legacy as {objects?: unknown[]} | undefined)?.objects?.[Number(legacyMatch[1])-1];
      if (!record) fail('RESOURCE_NOT_FOUND', 'Original DOC storage was not inventoried.');
      return { state, resource: legacyMatch[2] === 'data.json' ? text(JSON.stringify(record,null,2).split('\n'), record) : text(['Original DOC storage activity and normalized object correspondence are unknown.', `Document-level visual discovery: read ${JSON.stringify({file_path:uri('layout/index.txt')})}`, 'This does not establish the storage as a visible object.'], record) };
    }
    let options = isStoredWordLeaf(route) ? this.options(state) : { ...this.options(state), uri };
    if (route.endsWith('/source.xml')) {
      const owner = route.slice(0, -'/source.xml'.length), object = graph.objects.find(item => item.route === owner);
      if (object) options = await this.withSourceXml(state, graph, options, [object], bound.args.signal);
    }
    let resource = isBodyReading(route) ? projectWordReading(graph, options) : projectWordResource(graph, route, options);
    if (!resource) fail('RESOURCE_NOT_FOUND', 'This Word object or representation does not exist; use its index or recovery resource.');
    if (resource.type === 'image') fail('RESOURCE_TYPE_MISMATCH', 'Use image reading for this Word preview.');
    if (resource.type && resource.type !== 'text') fail('RESOURCE_TYPE_MISMATCH', 'This Word resource has no text representation.');
    addWordSourceAlerts(resource, graph, state.format, route, options.uri);
    if (route === 'index.txt') {
      resource.lines.push(`Original source: ${uri(`original.${state.format}`)}`, `Layout page discovery: ${uri('layout/index.txt')}`);
      if (state.format === 'doc') resource.lines.push(`Original/normalized provenance: ${uri('normalization/report.json')}`,
        ...((graph.legacy as {objects?: {route:string}[]} | undefined)?.objects ?? []).map(o=>`Original DOC storage (live use unknown): ${uri(`${o.route}/data.json`)}`));
    }
    if(route==='diagnostics.txt')resource.lines.push(...Object.values(state.failures).map(f=>`${f.stage}: ${f.code}: ${f.message}`),...(state.word?.layout?.warnings??[]));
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
    if (!(bound.state.format === 'doc' && ['index.txt', 'meta.json', 'normalization/report.json'].includes(route))
      && route !== 'diagnostics.txt') return this.resource(bound, route);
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
    const result = project(state, route, this.reportReading(bound, route, resource));
    const readingUri=route.startsWith('binary/') ? this.binaryOptions(state).uri : (path:string)=>this.registry.uri(state.mount,path);
    let hasOriginalFields = indexed?.index.hasOriginalFields ?? false;
    const graphArtifact=route.startsWith('binary/') ? state.word?.binaryGraphArtifact : state.word?.graphArtifact;
    let accounting: ReturnType<typeof wordAccounting> | undefined = body?.accounting;
    const bodyReading = /^(?:binary\/)?(?:body\/)?reading\.txt$/.test(route);
    if (graphArtifact && !body && !indexed && !leaf.verifiedMetadata && !route.startsWith('legacy/')) {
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
    const navigation = route.startsWith('legacy/fields/') ? [
      ['legacy/fields/index.txt','Original DOC field index'],['legacy/fields/data.json','Complete original DOC field evidence']]
      : route.startsWith('legacy/') ? [['index.txt','Word inventory'],['normalization/report.json','Original DOC inventory and normalization status']]
      : [['index.txt','Word inventory'],['issues.txt','Complete Word issue ledger'],['source-map.json','All source objects for reading windows']];
    const entryRefs = navigation.map(([path,label]) => navigationReference(label!, path!.endsWith('.json')?'data':'text', readingUri(path!)));
    if (hasOriginalFields) {
      entryRefs.push(navigationReference('Original DOC field equations','text',this.registry.uri(state.mount,'legacy/fields/reading.txt')));
      if (!route.startsWith('binary/')) entryRefs.push(navigationReference('Original DOC main-story reading','text',this.registry.uri(state.mount,'binary/body/reading.txt')));
    }
    if ('references' in result) {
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
        'Office layout is a renderer view; source-object to page mapping is unknown and visual fidelity is unverified.',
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
    const lines = [failure ? `Layout failed: ${failure.code}: ${failure.message}` : 'Layout has not failed or has not been requested.',
      `Source: ${state.source.sourcePath}`,
      `Saved source: export ${JSON.stringify({file_path:uri(`original.${state.format}`),format:'source'})}`,
      'The original is downloadable source evidence. It is not an image resource.',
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
    if (!references.length) lines.push('No saved static previews are currently available. Export the original for a local document reader; no image recovery is claimed.');
    const resource = {...text(lines, {failure:failure ?? null}, failure ? [{code:failure.code,severity:'warning',message:failure.message}] : []), references};
    return this.graphLeaf(state, resource, graph);
  }
  async layoutResource(bound: BoundResource, route: string): Promise<WordLeaf> {
    const state = await this.ensureLayout(bound), layout = state.word!.layout!;
    const alerts = layout.warnings.map(alert);
    const uri = (path: string) => this.readingUri(bound, path);
    if (route === 'layout/index.txt') {
      const refs = Array.from({length: layout.pageCount}, (_, i) => printedReference(`Rendered page ${i+1}`, 'image', uri(wordLayoutImageRoute(i + 1)), layout.warnings.length + 2 + 2 * i));
      return { state, resource: {...text([`Layout: ${layout.pageCount} rendered pages. Object-to-page mapping: unknown.`, ...layout.warnings, ...refs.flatMap((r,i) => [`${r.label}: ${r.uri}`, `Derived page reading: ${uri(`layout/pages/${i+1}/reading.txt`)}`])], undefined, alerts), references: refs} };
    }
    if (route === 'layout/meta.json') {
      const { pageCount, warnings, containerPreparation, docFieldVisibilityPreparation } = layout;
      const metadata = { pageCount, warnings, fieldEvaluation: state.format === 'docx' ? 'saved-results' : 'renderer-dependent',
        mapping: 'unknown', visualMatch: 'not-verified', containerPreparation, docFieldVisibilityPreparation };
      return { state, resource: text(JSON.stringify(metadata, null, 2).split('\n'), layout, alerts) };
    }
    const match = /^layout\/pages\/([1-9]\d*)\/(native|reading)\.txt$/.exec(route);
    if (!match) fail('RESOURCE_TYPE_MISMATCH', 'This layout resource is an image.');
    const page = Number(match[1]);
    if (page > layout.pageCount) fail('PAGE_OUT_OF_RANGE', 'Requested layout page does not exist.');
    const imageRoute = wordLayoutImageRoute(page);
    const imageUri = uri(imageRoute);
    const imageRecovery = `Image recovery: ${imageUri}`;
    const withImageRecovery = (resource: TextResource): TextResource => ({
      ...resource,
      lines: [...resource.lines.slice(0, -1), imageRecovery],
      references: [printedReference(`Rendered page ${page}`, 'image', imageUri, resource.lines.length)],
    });
    const existing = state.word!.projections[route];
    if (existing) return { state, resource: withImageRecovery(await this.projection(state, existing)) };
    const source = this.pdfSource(bound, await this.registry.bytes(state, layout.pdfArtifact));
    try {
      const result = await this.service.derivePdfDocumentText({ source, format: 'pdf', page, signal: bound.args.signal });
      if (result.metadata.pageCount !== layout.pageCount) fail('PAGE_MAPPING_UNAVAILABLE', 'The extracted PDF page count differs from the frozen Word layout.');
      const native = match[2] === 'native';
      const raw = native ? (JSON.parse(result.artifacts['raw.json']!.toString('utf8')) as { pages: { page: number; text: string; nativeText?: string }[] }).pages[0] : undefined;
      const body = raw ? safeLines(split((raw.nativeText ?? raw.text).replace(/\r\n?/g, '\n').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069\ufffe\uffff]/gu, character =>
        `\\u${character.charCodeAt(0).toString(16).padStart(4, '0')}`)), this.service.config.readMaxLineLength).lines
        : split(result.artifacts['reading.txt']!.toString('utf8')).slice(1);
      const diagnostics = JSON.parse(result.artifacts['diagnostics.json']!.toString('utf8')) as PdfTextDiagnostics;
      const pageAlerts = pdfPageAlerts(diagnostics.pages[0]!.alerts, page);
      const layer = native ? 'native text in extractor order' : 'text layer of the rendered page';
      const resource = text([`Derived Office layout page ${page}; ${layer}; source-object mapping unknown.`, ...body, `Image recovery: ${imageRoute}`],
        raw, [...alerts, ...(result.metadata.warnings ?? []).map(alert), ...pageAlerts]);
      resource.representation = native ? 'word-layout-native-text-v1' : 'word-layout-page-reading-v1';
      resource.selection = `rendered Word page ${page}`;
      resource.semanticQuality = diagnostics.semanticQuality;
      resource.references.push(printedReference(`Rendered page ${page}`, 'image', this.registry.uri(state.mount, imageRoute), resource.lines.length));
      const artifact = await this.registry.putBytes(state, jsonBytes(resource), 'json');
      await this.current(bound, 'layout-page-text-publish');
      const published = await this.registry.locked(state.mount, current => current.word!.projections[route] ??= artifact, bound.args.signal);
      return { state, resource: withImageRecovery(published === artifact ? resource : await this.projection(state, published)) };
    } catch (caught) {
      if (bound.args.signal?.aborted || ['FS_ABORTED', 'DOCUMENT_SOURCE_CHANGED', 'DOCUMENT_RESOURCE_SOURCE_CHANGED'].includes(failureCode(caught, ''))) throw caught;
      const failure = `${failureCode(caught, 'DOCUMENT_PARSE_FAILED')}: ${failureSentence(caught, 'Document parsing failed unexpectedly.')}`;
      return { state, resource: { ...text([`Page text extraction failed: ${failure}`, `Source: ${state.source.sourcePath}; rendered page ${page}`, `Image recovery: ${imageUri}`], undefined, [alert(`Page ${page}: ${failure}`)]),
        references: [printedReference(`Rendered page ${page}`, 'image', imageUri, 3)] } };
    }
  }
  async render(bound: BoundResource, route?: string, output = bound.args.imageOutput ?? 'png'): Promise<ResourceRenderResult> {
    let state = bound.state;
    if (route && !route.startsWith('layout/')) {
      const binary = route.startsWith('binary/');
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
    const defaultRoute = wordLayoutImageRoute(page);
    route = route ?? (dpi === state.recipe.renderDpi ? defaultRoute : undefined);
    let recipe = route ? state.resources[route] : undefined;
    if (!recipe) {
      const source = this.pdfSource(bound, await this.registry.bytes(state, layout.pdfArtifact));
      const rendered = await this.service.derive('render_page', { source, format: 'pdf', page, dpi,
        signal: bound.args.signal, derivation: { wordLayout: layout.fingerprint } });
      const artifact = await this.registry.putBytes(state, rendered.image, 'png');
      const {image, ...metadata} = rendered;
      const imageHash = hash(image);
      const renderIdentity = hash(jsonBytes({ fingerprint: rendered.renderFingerprint, dpi, width: rendered.width, height: rendered.height }));
      const candidate: ImageResource = {type: 'image', page, artifact, imageHash, renderIdentity, metadata: {...metadata, dpi, warnings: [...layout.warnings, ...(metadata.warnings ?? [])], pageKind: 'rendered-page'}, selection: `rendered Word page ${page}`, evidenceKind: 'rendered-page'};
      await this.current(bound, 'rendered-page-publish');
      const published = await this.registry.locked(state.mount, current => {
        let target = route ?? defaultRoute;
        if (!route) {
          for (let revision = 2; current.resources[target]; revision++) {
            const existing = current.resources[target] as ImageResource;
            if (!existing.artifact) break;
            if (existing.imageHash === imageHash && existing.renderIdentity === renderIdentity) break;
            target = `layout/pages/${page}/renders/${revision}/${IMAGE_RESOURCE_LEAF}`;
          }
        }
        if (!current.resources[target]) this.registry.publish(current, target, candidate);
        return { route: target, recipe: current.resources[target]! };
      }, bound.args.signal);
      route = published.route;
      recipe = published.recipe;
    }
    this.registry.verify(recipe);
    if (recipe.type !== 'image' || !recipe.artifact || !recipe.metadata) fail('WORKER_PROTOCOL', 'Published Word layout image metadata is incomplete.');
    const bytes = await this.registry.bytes(state, recipe.artifact);
    if (hash(bytes) !== recipe.imageHash) fail('RESOURCE_REPRODUCTION_MISMATCH', 'Word layout image integrity failed.');
    await this.current(bound, 'rendered-page-return');
    return {
      ...recipe.metadata,
      dpi: recipe.metadata.dpi ?? dpi,
      image: bytes,
      source: this.owner.sourceDto(state),
      mount: state.mount,
      resourceUri: this.registry.uri(state.mount, route!),
      representation: 'word-layout-image-v1',
      selectionLabel: recipe.selection,
      ...(layout.docFieldVisibilityPreparation && { docFieldVisibilityPreparation: layout.docFieldVisibilityPreparation }),
      evidenceKind: 'rendered-page',
      label: { format: state.format, unitKind: 'page', index: page, total: layout.pageCount, evidence: 'rendered page' },
      alerts: (recipe.metadata?.warnings ?? []).map(alert),
    };
  }
  async renderBatch(bound: BoundResource, requestedPages: readonly number[] | 'all'): Promise<ResourceRenderBatchResult> {
    if (bound.args.resourceUri) {
      const single = await this.render(bound, parseResourceUri(bound.args.resourceUri).route, bound.args.imageOutput ?? 'attachment');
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
    const maxImages = Math.min(
      this.service.config.maxReadImages,
      bound.args.maxImages ?? this.service.config.maxReadImages,
      bound.args.imageLimits?.maxImagesPerMessage ?? this.service.config.maxReadImages,
    );
    const pages = requestedPages === 'all' ? allImagePages(layout.pageCount, maxImages, 'render') : [...requestedPages];
    if (!pages.length) fail('INVALID_ARGUMENT', 'pages must select at least one page.');
    if (pages.length > maxImages) {
      throw new DocumentError('DOCUMENT_TOO_LARGE',
        `Selected ${pages.length} pages, exceeding the ${maxImages}-image limit per read. Specify fewer pages.`,
        { stage: 'render', pageCount: layout.pageCount, maxDocumentPages: maxImages });
    }
    const outOfRange = pages.find(page => !Number.isSafeInteger(page) || page < 1 || page > layout.pageCount);
    if (outOfRange !== undefined) fail('PAGE_OUT_OF_RANGE', `Page must be from 1 to ${layout.pageCount}.`);
    const useDefaultRoute = dpi === state.recipe.renderDpi;
    const cachedByPage = new Map<number, { route: string; recipe: ImageResource; bytes: Buffer }>();
    const missing: number[] = [];
    for (const page of pages) {
      const route = wordLayoutImageRoute(page);
      const existing = useDefaultRoute ? state.resources[route] : undefined;
      if (existing?.type === 'image' && existing.artifact && existing.metadata) {
        this.registry.verify(existing);
        const bytes = await this.registry.bytes(state, existing.artifact);
        if (hash(bytes) !== existing.imageHash) fail('RESOURCE_REPRODUCTION_MISMATCH', 'Word layout image integrity failed.');
        cachedByPage.set(page, { route, recipe: existing, bytes });
      } else {
        missing.push(page);
      }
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
      const staged: { page: number; imageHash: string; renderIdentity: string; candidate: ImageResource; bytes: Buffer }[] = [];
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
          candidate: {
            type: 'image',
            page,
            artifact,
            imageHash,
            renderIdentity,
            metadata: { ...metadata, dpi, warnings: [...layout.warnings, ...(metadata.warnings ?? [])], pageKind: 'rendered-page' },
            selection: `rendered Word page ${page}`,
            evidenceKind: 'rendered-page',
          },
        });
      }
      await this.current(bound, 'rendered-page-publish');
      const published = await this.registry.locked(state.mount, current => {
        const routes = new Map<number, { route: string; recipe: ImageResource }>();
        for (const item of staged) {
          let target = wordLayoutImageRoute(item.page);
          for (let revision = 2; current.resources[target]; revision++) {
            const existing = current.resources[target] as ImageResource;
            if (!existing.artifact) break;
            if (existing.imageHash === item.imageHash && existing.renderIdentity === item.renderIdentity) break;
            target = `layout/pages/${item.page}/renders/${revision}/${IMAGE_RESOURCE_LEAF}`;
          }
          if (!current.resources[target]) this.registry.publish(current, target, item.candidate);
          routes.set(item.page, { route: target, recipe: current.resources[target] as ImageResource });
        }
        return routes;
      }, bound.args.signal);
      for (const item of staged) {
        const entry = published.get(item.page)!;
        cachedByPage.set(item.page, { route: entry.route, recipe: entry.recipe, bytes: item.bytes });
      }
    }
    await this.current(bound, 'rendered-page-return');
    const source = this.owner.sourceDto(state, bound.version, bound.useStableAlias);
    const items: ResourceRenderResult[] = pages.map(page => {
      const entry = cachedByPage.get(page)!;
      const metadata = entry.recipe.metadata!;
      return {
        ...metadata,
        dpi: metadata.dpi ?? dpi,
        image: entry.bytes,
        source,
        mount: state.mount,
        resourceUri: this.registry.uri(state.mount, entry.route),
        representation: 'word-layout-image-v1',
        selectionLabel: entry.recipe.selection,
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
  async export(bound: BoundResource, route: string): Promise<PreparedBundleExport> {
    const format = bound.args.exportFormat!;
    let state = bound.state;
    const files: ExportFile[] = [];
    let alerts: ResourceAlert[] = [], main: string | null = null;
    let selection = route, representation = 'word-source-v1';
    let assets: PreparedBundleExport['coverage']['assets'] = 'not-applicable';
    if (format === 'source') {
      if (!bound.args.resourceUri || route === `original.${state.format}`) {
        main = `original.${state.format}`;
        selection = main;
        files.push({name: main, data: await this.registry.bytes(state, 'source.bin')});
      } else if (route==='normalization/source.docx') {
        state=await this.ensureGraph(bound);const graph=await this.graph(state),artifact=(graph.normalization as {sourceArtifact?:string}|undefined)?.sourceArtifact;
        if(!artifact)fail('RESOURCE_NOT_FOUND','No normalized source artifact exists.');
        main='normalized.docx';files.push({name:main,data:await this.registry.bytes(state,artifact)});
        alerts.push({code:'WORD_NORMALIZED_SOURCE',severity:'warning',message:'Normalized Office evidence; original binary fidelity is unverified.'});
      } else if (route.endsWith('/source.xml')) {
        const selected = await this.loadGraph(bound); state = selected.state;
        const node = selected.graph.objects.find(object => object.route === route.slice(0,-'/source.xml'.length));
        const xml = node && (await this.evidence.sourceXml(state, selected.graph, [node], bound.args.signal)).get(node.sourceId);
        if (!node || xml === undefined) fail('RESOURCE_NOT_FOUND', 'The selected source fragment is unavailable.');
        main = 'source.xml';files.push({name:main,data:Buffer.from(xml)});
        alerts.push({code:'WORD_RESERIALIZED_SOURCE',severity:'info',message:node.attributes.sourceXmlKind==='reserialized-bookmark-range'
          ? 'This XML contains source bookmark boundaries in a generated wrapper; original EQ instruction evidence is in the object data. It is not an original XML subtree or byte slice.'
          : 'This namespace-complete XML subtree is reserialized evidence, not an original byte slice.'});
      } else fail('RESOURCE_TYPE_MISMATCH', 'Source export requires original.doc/docx or a source.xml resource.');
    } else if (format === 'png') {
      let routes: string[];
      if (bound.args.resourceUri) routes = [route];
      else {
        if (!bound.args.pages) fail('PAGE_REQUIRED', 'PNG document export requires pages selection.');
        state = await this.ensureLayout(bound);
        const selected = bound.args.pages === 'all' ? allImagePages(state.word!.layout!.pageCount, this.service.config.maxDocumentPages)
          : parsePages(bound.args.pages, this.service.config.maxDocumentPages)!;
        routes = selected.map(wordLayoutImageRoute);
      }
      let imageBytes = 0;
      for (const [index, path] of routes.entries()) {
        if (imageBytes === this.service.config.maxArtifactBytes) {
          fail('TOO_LARGE', 'The export byte budget is already full before the next Word image.');
        }
        const page = !bound.args.resourceUri && bound.args.dpi !== undefined ? wordLayoutImagePage(path) : undefined;
        const target = page !== undefined ? { ...bound, args: { ...bound.args, page } } : bound;
        const image = await this.render(target, page !== undefined ? undefined : path, 'png');
        imageBytes = checkedExportBytes(imageBytes + image.image.length, this.service.config.maxArtifactBytes);
        files.push({name: `image-${String(index+1).padStart(4, '0')}.png`, data: image.image, width: image.width, height: image.height, page: image.page});
        alerts.push(...(image.alerts ?? []));
      }
      main = files[0]?.name ?? null;
      state = await this.registry.load(state.mount);
      selection = routes.join(', ');
      representation = routes.every(path => path.startsWith('layout/')) ? 'word-layout-image-v1' : 'word-static-preview-v1';
      assets = 'complete';
    } else {
      if (!['text', 'markdown', 'html', 'json'].includes(format)) fail('UNSUPPORTED_REPRESENTATION', 'Word exports support text, markdown, html, json, png, and explicit source.');
      const selected = await this.resource(bound, route); state = selected.state;
      const resource = selected.resource;
      alerts = [...resource.alerts];
      main = ({text: 'reading.txt', markdown: 'document.md', html: 'document.html', json: 'data.json'} as Record<string, string>)[format]!;
      const originalBinary=route.startsWith('binary/');
      const graphArtifact=originalBinary ? state.word?.binaryGraphArtifact : state.word?.graphArtifact;
      const graph = graphArtifact ? selected.verifiedGraph ?? await this.graph(state,graphArtifact) : undefined;
      const projectionRoute=originalBinary ? this.binaryRoute(route) : route;
      const projectionOptions=originalBinary ? this.binaryOptions(state) : this.options(state);
      const targetFormat = format === 'html' || format === 'markdown' ? format : 'text';
      const portableSession = graph ? prepareWordPortableExport(graph, projectionRoute, projectionOptions) : null;
      const whole = graph && ['reading.txt','body/reading.txt','data.json'].includes(projectionRoute)
        ? portableSession ? {...portableSession.raw, exportProjection: {...portableSession.raw.exportProjection as Record<string, unknown>, scope: 'document'}} : exportWordGraph(graph) : undefined;
      const local = graph && !whole && !portableSession ? projectWordResource(graph, projectionRoute, projectionOptions) as TextResource | null : undefined;
      const ownerRoute=route.slice(0,route.lastIndexOf('/'));
      const scoped=portableSession?.raw??(graph&&(graph.objects.some(o=>o.route===ownerRoute)||graph.stories.some(s=>s.route===ownerRoute))?exportWordGraph(graph,route):undefined);
      const evidence=portableSession?.raw??scoped??whole??(graph&&['issues.txt','issues.jsonl','coverage.json','diagnostics.txt','source-map.json','review/changes.json'].includes(projectionRoute)?graph:undefined);
      const plainText = resource.lines.join('\n');
      const content = format === 'json'
        ? (portableSession && !route.endsWith('.json') ? Buffer.alloc(0) : jsonBytes(whole ?? (portableSession ? projectWordResource(graph!, projectionRoute, projectionOptions) as TextResource | null : local)?.raw ?? resource.raw ?? {text: resource.lines}))
        : portableSession ? Buffer.alloc(0)
        : Buffer.from(format === 'html' ? renderPlainHtmlDocument(plainText, 'Document') : format === 'markdown' ? `${escapePortableMarkdown(plainText)}\n` : `${plainText}\n`);
      files.push({name: main, data: content});
      if (portableSession) files.push({name:'source-map.json',data:Buffer.alloc(0)});
      const bindingScope = portableSession?.raw ?? scoped ?? whole;
      const fieldBindings = bindingScope && wordOriginalFieldBindings(bindingScope, route);
      if (fieldBindings) files.push({name:'original-field-bindings.json',data:jsonBytes(fieldBindings)});
      if (graphArtifact || route.startsWith('legacy/objects/') || route.startsWith('legacy/fields/')) {
        const accounting = evidence ? evidence.coverage?.accountingBasis === 'projected-source-responsibility' ? evidence.coverage : projectWordCoverage(evidence, this.options(state)) : {scope:route,unit:'resource',semanticFidelity:'not-proven'};
        files.push({name: 'issues.json', data: jsonBytes(evidence?.issues ?? publicAlerts(resource.alerts))}, {name: 'coverage.json', data: jsonBytes(accounting)});
        const embeddedSources: Record<string,unknown>[]=[];
        const embeddedPayloads = new Map<string, string>();
        const sourceObjects=(evidence?.objects??[]).map(object=>({sourceId:object.sourceId,route:object.route,locator:object.locator,attributes:object.attributes}));
        const legacy=whole?.legacy as {objects?:LegacyObjectEvidence[];fieldEvidence?:LegacyFieldInventory;originalSha256?:string}|undefined;
        if (legacy?.fieldEvidence) files.push({name:'legacy-field-evidence.json',data:jsonBytes(legacy.fieldEvidence)});
        if(legacy?.objects?.some(object=>object.embeddedMath?.length)){
          files.push({name:'legacy-storage-evidence.json',data:jsonBytes({scope:'original-doc-storage-evidence',originalSha256:legacy.originalSha256,liveUsage:'unverified',bodyMapping:'unknown',
            objects:legacy.objects.map(object=>({...object,embeddedSources:object.embeddedSources?.map(source=>{const {data,...metadata}=source as Record<string,unknown>;return metadata;})}))})});
          for(const object of legacy.objects)sourceObjects.push({sourceId:object.sourceId,route:object.route,locator:object.locator??{},attributes:{embeddedSources:object.embeddedSources??[]}});
        }
        if(route.startsWith('legacy/objects/') && resource.raw && typeof resource.raw==='object'){
          const raw=resource.raw as LegacyObjectEvidence;
          if(raw.sourceId && raw.route && Array.isArray(raw.embeddedSources))sourceObjects.push({sourceId:raw.sourceId,route:raw.route,locator:raw.locator??{},attributes:{embeddedSources:raw.embeddedSources}});
        }
        if (route.startsWith('legacy/fields/') && resource.raw && typeof resource.raw==='object') {
          const raw=resource.raw as LegacyFieldEvidence & Partial<LegacyFieldInventory>;
          for (const field of Array.isArray(raw.entries) ? raw.entries : [raw]) if (field.sourceId && field.route && Array.isArray(field.embeddedSources)) {
            sourceObjects.push({sourceId:field.sourceId,route:field.route,locator:field.locator??{},attributes:{embeddedSources:field.embeddedSources}});
          }
        }
        const packageParts = graph ? await this.evidence.parts(state, graph, sourceObjects.flatMap(object => Array.isArray(object.attributes.embeddedSources)
          ? object.attributes.embeddedSources.flatMap(source => source?.encoding === 'package-part' && typeof source.part === 'string' ? [source.part as string] : []) : []), bound.args.signal) : undefined;
        for (const object of sourceObjects) {
          const sources=object.attributes.embeddedSources;
          if (!Array.isArray(sources)) continue;
          for (const [index,source] of sources.entries()) {
            if (!source || typeof source !== 'object') continue;
            const {data,...metadata}=source as Record<string,unknown>;
            const item:Record<string,unknown>={sourceId:object.sourceId,route:object.route,locator:object.locator,...metadata};
            embeddedSources.push(item);
            try {
              let payload:Buffer;
              if(metadata.encoding==='base64' && typeof data==='string'){
                payload=Buffer.from(data,'base64');
                if(payload.toString('base64')!==data)throw new Error('Embedded source base64 is invalid.');
              }else if(metadata.encoding==='package-part' && typeof metadata.part==='string'){
                const part=metadata.packageSha256===packageParts?.sha256 ? packageParts?.bytes.get(metadata.part) : undefined;
                if(!part)throw new Error('The embedded part cannot be read from the stored source package.');
                payload=part;
              }else throw new Error(String(metadata.reason ?? 'Exact embedded bytes are available only in the identified source package.'));
              if(payload.length!==metadata.bytes || hash(payload)!==metadata.sha256)throw new Error('Embedded source bytes do not match their declared size or SHA-256.');
              let name=embeddedPayloads.get(String(metadata.sha256));
              if (!name) {
                name=`evidence/${object.route}/embedded-${index+1}.bin`;
                files.push({name,data:payload,encoding:'binary'});
                embeddedPayloads.set(String(metadata.sha256), name);
              }
              item.relativePath=name;item.status='available';
            } catch(caught) {
              item.status='unavailable';item.error=(caught as Error).message;
              alerts.push({code:'WORD_EMBEDDED_SOURCE_EXPORT_FAILED',severity:'warning',message:`${object.route}: ${String(metadata.part??metadata.path)}: ${String(item.error)}; see embedded-sources.json.`});
            }
          }
        }
        if(embeddedSources.length)files.push({name:'embedded-sources.json',data:jsonBytes(embeddedSources)});
      }
      const references = [...new Map((portableSession?.references ?? resource.references).map(ref => [ref.uri ?? ref.label, ref])).values()];
      const refs = references.filter(r => r.kind === 'image');
      const includeAssets=bound.args.include_assets??['text','html','markdown'].includes(format);
      assets = refs.length ? includeAssets ? 'complete' : 'not-requested' : 'not-applicable';
      const mappings = [];
      const links = new Map<string, string>();
      const previewPayloads = new Map<string, string>();
      const evidenceRefs = format === 'json' ? [] : references.filter(ref => ref.kind !== 'image' && ref.uri)
        .map(ref => ({ ref, path: parseResourceUri(ref.uri!).route }));
      const xmlOwners = new Set<string>();
      for (const { path } of evidenceRefs) {
        const owner = /^(.*)\/(?:data\.json|source\.xml|recovery\.txt)$/.exec(originalBinary ? this.binaryRoute(path) : path)?.[1];
        if (owner) xmlOwners.add(owner);
      }
      const dataOwner = format === 'json' && projectionRoute.endsWith('/data.json') ? projectionRoute.slice(0, -'/data.json'.length) : undefined;
      if (dataOwner) xmlOwners.add(dataOwner);
      const xmlObjects = new Map((graph && xmlOwners.size ? graph.objects.filter(object => xmlOwners.has(object.route) && hasSourceXml(object)) : []).map(object => [object.route, object]));
      const evidenceOptions = graph && xmlObjects.size ? await this.withSourceXml(state, graph, projectionOptions, [...xmlObjects.values()], bound.args.signal) : projectionOptions;
      const localXml = (owner: string) => { const object = xmlObjects.get(owner); return object && evidenceOptions.sourceXml?.get(object.sourceId); };
      const localEvidence = graph ? wordResourceProjector(graph, evidenceOptions) : undefined;
      const withSourceFile = (owner: string, data: unknown): unknown => {
        const xml = localXml(owner);
        if (xml === undefined || !data || typeof data !== 'object') return data;
        const relativePath = `evidence/${owner}/source.xml`;
        if (!files.some(file => file.name === relativePath)) files.push({name: relativePath, data: Buffer.from(xml)});
        return {...data, sourceEvidence: {...(data as { sourceEvidence?: Record<string, unknown> }).sourceEvidence, relativePath}};
      };
      if (dataOwner !== undefined && localXml(dataOwner) !== undefined) files[0]!.data = jsonBytes(withSourceFile(dataOwner, JSON.parse(files[0]!.data.toString())));
      if (assets === 'complete') for (const [i, ref] of refs.entries()) {
        if (!ref.uri) { assets = 'partial'; mappings.push({label: ref.label, status: 'unavailable', reason: ref.reason}); continue; }
        try {
          const imageRoute = parseResourceUri(ref.uri).route;
          const rendered = localEvidence && !imageRoute.startsWith('layout/')
            ? await this.savedPreview(bound,state,graph!,imageRoute,localEvidence(originalBinary ? this.binaryRoute(imageRoute) : imageRoute), 'attachment')
            : await this.render(bound, imageRoute, 'attachment');
          const digest = hash(rendered.image);
          let name = previewPayloads.get(digest);
          if (!name) {
            name = `assets/image-${i+1}.${imageExtension(rendered.mimeType ?? 'image/png')}`;
            files.push({name, data: rendered.image, encoding:'binary'});
            previewPayloads.set(digest, name);
          }
          mappings.push({uri: ref.uri, relativePath: name, label: ref.label, sourceRoute: parseResourceUri(ref.uri).route, evidenceKind: rendered.evidenceKind, status:'available'});
          links.set(ref.uri, name);
          alerts.push(...(rendered.alerts ?? []));
        } catch (error) {
          if (bound.args.signal?.aborted) throw error;
          const failure = error as DocumentError, name = `assets/image-${i+1}-unavailable.txt`;
          assets = 'partial'; mappings.push({uri: ref.uri, status: 'unavailable', relativePath: name, reason: failure.code, message: failure.message});
          files.push({name, data:Buffer.from(`Preview unavailable: ${failure.code ?? 'DOCUMENT_RENDER_FAILED'}: ${failure.message}\nSource resource: ${ref.uri}\nRecovery: export the original source or read its object recovery resource.\n`)});
          links.set(ref.uri, name);
          alerts.push({code:'WORD_PREVIEW_EXPORT_FAILED',severity:'warning',message:`${ref.uri}: ${failure.code ?? 'DOCUMENT_RENDER_FAILED'}: ${failure.message}; details: ${name}`});
        }
      }
      const missingPreviews = evidence?.objects?.filter(object => ['picture','object','ole'].includes(object.kind) && object.attributes.excludedFromDefault !== true
        && !evidence.representations.some(rep => (rep.ownerId ?? rep.sourceId) === object.sourceId && rep.admission === 'accepted' && (rep.kind === 'static-image' || rep.role === 'preview'))) ?? [];
      if (missingPreviews.length) {
        assets = includeAssets ? 'partial' : 'not-requested';
        for (const object of missingPreviews) mappings.push({sourceId:object.sourceId,sourceRoute:object.route,locator:object.locator,status:'unavailable',relativePath:null,reason:'No static preview was extracted.',recovery:this.registry.uri(state.mount,`${object.route}/recovery.txt`)});
        alerts.push({code:'WORD_SOURCE_PREVIEW_UNAVAILABLE',severity:'warning',message:`${missingPreviews.length} source image/object previews could not be extracted; assets.json records their source locations and recovery resources.`});
      }
      for (const { ref, path } of evidenceRefs) {
        const name = `evidence/${path}`;
        try {
          const item = path.startsWith('legacy/') ? (await this.resource(bound,path)).resource
            : localEvidence?.(originalBinary ? this.binaryRoute(path) : path) ?? null;
          if (!item || item.type === 'image') throw new Error('No local text evidence exists for this reference.');
          let data: Buffer;
          const selected = originalBinary ? this.binaryRoute(path) : path;
          if (path.endsWith('.json')) data=jsonBytes(selected.endsWith('/data.json') ? withSourceFile(selected.slice(0,-'/data.json'.length), item.raw ?? {lines:item.lines}) : item.raw ?? {lines:item.lines});
          else if (path.endsWith('.xml')) {
            const raw = item.raw as {text?:unknown} | undefined;
            if (typeof raw?.text !== 'string') throw new Error('The source XML fragment is unavailable.');
            data=Buffer.from(raw.text);
          } else data=Buffer.from(item.lines.join('\n')+'\n');
          if (path.endsWith('/recovery.txt')) {
            const object = xmlObjects.get(selected.slice(0,-'/recovery.txt'.length)), xml = object && localXml(object.route);
            if (object && xml !== undefined) {
              const sourceName = `evidence/${object.route}/source.xml`;
              if (!files.some(file => file.name === sourceName)) files.push({name:sourceName,data:Buffer.from(xml)});
              data = Buffer.concat([Buffer.from(`Local source fragment: source.xml (reserialized XML; original location: ${JSON.stringify(object.locator)})\n`),data]);
            }
          }
          if (!files.some(file => file.name === name)) files.push({name,data});
          links.set(ref.uri!, name);
        } catch (caught) {
          const failure = caught as Error;
          const diagnostic={status:'unavailable',message:failure.message,sourceResource:ref.uri,source:state.source.sourcePath};
          const data=path.endsWith('.json')?jsonBytes(diagnostic):Buffer.from(path.endsWith('.xml')?`<docio-diagnostic status="unavailable"><message>${escapeHtml(failure.message)}</message><source>${escapeHtml(ref.uri!)}</source></docio-diagnostic>\n`:`Evidence export failed: ${failure.message}\nOriginal resource: ${ref.uri}\nSource: ${state.source.sourcePath}\n`);
          files.push({name,data});
          links.set(ref.uri!,name);
          alerts.push({code:'WORD_EVIDENCE_EXPORT_FAILED',severity:'warning',message:`${ref.uri}: ${failure.message}; details: ${name}`});
        }
      }
      const localUri = links.size ? (path: string) => links.get(projectionOptions.uri(path)) ?? projectionOptions.uri(path) : undefined;
      const localized = portableSession ? portableSession.render(targetFormat, localUri) : null;
      if (localized) {
        const map = files.find(file=>file.name==='source-map.json')!;
        const jsonReading = format==='json'&&!route.endsWith('.json');
        map.data = Buffer.from(JSON.stringify({...compactWordSourceMap(localized.sourceMap),textFile:jsonReading?main:'reading.txt',...(jsonReading?{textField:'text'}:{})})+'\n');
        if (format==='markdown'||format==='html'||format==='json'&&!jsonReading) files.push({name:'reading.txt',data:Buffer.from(localized.text+'\n')});
        if (format==='json'&&!route.endsWith('.json')) files[0]!.data=jsonBytes({...wordReadingJson(localized,route),...(mappings.length?{assets:'assets.json'}:{})});
        else if(format!=='json') files[0]!.data=Buffer.from((format==='html'?localized.html:format==='markdown'?localized.markdown:localized.text)+'\n');
      }
      let body = files[0]!.data.toString();
      if (format !== 'json' && route.startsWith('legacy/fields/')) {
        const legacy=JSON.parse((await this.registry.bytes(state,state.word!.legacyArtifact!)).toString()) as {fieldEvidence?:LegacyFieldInventory};
        const uri=(path:string)=>this.pinnedUri(bound,path);
        const localFields=legacyFieldResource(legacy.fieldEvidence,route,uri,path=>links.get(uri(path)) ?? uri(path));
        const content=localFields.lines.join('\n');
        body=format==='html' ? renderPlainHtmlDocument(content, 'Document')
          : format==='markdown' ? `${escapePortableMarkdown(content)}\n` : content+'\n';
      }
      if(format==='json' && files.some(file=>file.name==='legacy-storage-evidence.json'))files[0]!.data=jsonBytes({...JSON.parse(body),legacyStorageEvidence:'legacy-storage-evidence.json',embeddedSources:'embedded-sources.json'});
      if(format==='json' && files.some(file=>file.name==='legacy-field-evidence.json'))files[0]!.data=jsonBytes({...JSON.parse(files[0]!.data.toString()),legacyFieldEvidence:'legacy-field-evidence.json'});
      if(format==='json' && fieldBindings)files[0]!.data=jsonBytes({...JSON.parse(files[0]!.data.toString()),originalFieldBindings:'original-field-bindings.json'});
      if (format !== 'json') {
        if (!localized) for (const [uri, name] of links) body = body.replaceAll(uri, name);
        body = body.replace(/<img\b[^>]*src="(assets\/image-\d+-unavailable\.txt)"[^>]*>/g, '<a href="$1">[Preview unavailable; open diagnostic]</a>')
          .replace(/!\[([^\]]*)\]\((assets\/image-\d+-unavailable\.txt)\)/g, '[$1 — preview unavailable]($2)');
        const count = evidence?.issues?.length ?? 0;
        const diagnostics = `Diagnostics: ${count} source issues; assets=${assets}; see issues.json and coverage.json. Processing completion does not establish semantic completeness.${files.some(file=>file.name==='embedded-sources.json') ? ' Embedded payload bytes and source identities: embedded-sources.json.' : ''}${missingPreviews.length ? ` ${missingPreviews.length} source previews are unavailable; see assets.json and object recovery.` : ''}${assets==='not-requested' ? ' Preview assets were not requested; image links require the original DSH source.' : ''}`;
        const failures = alerts.filter(item => ['WORD_PREVIEW_EXPORT_FAILED','WORD_EVIDENCE_EXPORT_FAILED','WORD_EMBEDDED_SOURCE_EXPORT_FAILED'].includes(item.code)).map(item => item.message);
        const legacyEvidence=files.some(file=>file.name==='legacy-storage-evidence.json');
        const appendix = [diagnostics,...(legacyEvidence ? ['Original DOC storage equations and diagnostics: legacy-storage-evidence.json; live use and body correspondence are unverified.'] : []),
          ...(files.some(file=>file.name==='legacy-field-evidence.json') ? ['Original DOC field positions, visibility and equations: legacy-field-evidence.json; correspondence outside explicit bindings remains unverified.'] : []),
          ...(fieldBindings ? ['Original DOC field bookmark bindings for this selection: original-field-bindings.json; overall fidelity remains unverified.'] : []),...failures].join('\n');
        if (count || failures.length || assets === 'not-requested' || legacyEvidence || fieldBindings) body = format === 'html' ? body.replace('</body>', `<aside><pre>${escapeHtml(appendix)}</pre></aside></body>`) : `${body}\n${appendix}\n`;
        files[0]!.data = Buffer.from(body);
      }
      if (mappings.length) files.push({name: 'assets.json', data: jsonBytes(mappings)});
    }
    const sourceIssues = files.find(file => file.name === 'issues.json');
    if (sourceIssues) {
      const failures = alerts.filter(item => ['WORD_PREVIEW_EXPORT_FAILED','WORD_EVIDENCE_EXPORT_FAILED','WORD_EMBEDDED_SOURCE_EXPORT_FAILED'].includes(item.code));
      if (failures.length) sourceIssues.data = jsonBytes([...JSON.parse(sourceIssues.data.toString()), ...failures.map((item,index) => ({id:`export-${index+1}`,...item,source:state.source.sourcePath}))]);
    }
    if (!files.some(file => file.name === 'issues.json')) files.push({name:'issues.json', data:jsonBytes(alerts.map((item,index) => ({id:`export-${index+1}`, ...item, source:state.source.sourcePath, selection})))});
    if (!files.some(file => file.name === 'coverage.json')) files.push({name:'coverage.json',data:jsonBytes({scope:selection,representation,sourceObjectAccounting:'not-requested',semanticFidelity:'not-proven',objectToPageMapping:format==='png'?'unknown':undefined,originalBytesPreserved:format==='source'&&selection===`original.${state.format}`})});
    compactWordEvidence(files);
    checkedExportBytes(files.reduce((n, f) => n + f.data.length, 0), this.service.config.maxArtifactBytes);
    await this.current(bound, 'export-return');
    return {format, main, files, source: this.owner.sourceDto(state, bound.version), representation, selection,
      coverage: {selectedProcessingComplete: true, projectionComplete: true, semanticQuality: files.some(f=>f.name==='issues.json'&&JSON.parse(f.data.toString()).some((i:{knownLoss?:boolean})=>i.knownLoss) || f.name==='coverage.json' && JSON.parse(f.data.toString()).semanticQuality === 'known-loss') || alerts.some(a => a.code === 'KNOWN_LOSS') ? 'known-loss' : 'not-verified', assets}, alerts: distinctLeafAlerts(alerts)};
  }
}
