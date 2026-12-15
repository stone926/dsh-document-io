import { mkdir, rm, open } from 'node:fs/promises';
import { join } from 'node:path';
import type { DocumentService } from '../document-service.js';
import type { ResourceRegistry } from '../resource-registry.js';
import type { ResourceState } from '../resource-types.js';
import type { ServiceArgs, SourceSnapshot } from '../service-types.js';
import type { WordEvidenceRoute, WordGraph } from './word-types.js';
import { addressedName } from '../addressed-files.js';
import { readArtifact } from '../cache.js';
import { hash } from '../resource-registry.js';
import { DocumentError, MEMORY_EXHAUSTED, aborted } from '../errors.js';
import { encodeWordGraphStore, WORD_GRAPH_SUFFIX } from './word-graph-store.js';
import { publishWordEvidence, wordEvidenceIdentity } from './word-evidence-output.js';
import type { WordReadingRequest } from './word-reader-types.js';

function validateWordGraph(value: unknown): asserts value is WordGraph {
  const graph = value as WordGraph;
  if (!graph || graph.schemaVersion !== 'word-graph-v1' || !Array.isArray(graph.objects) || !Array.isArray(graph.stories) || !Array.isArray(graph.representations) || !Array.isArray(graph.issues)) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid Word graph schema.');
  const ids = new Set(graph.objects.map(o => o.sourceId));
  const reps = new Set(graph.representations.map(r => r.id));
  const issues = new Set(graph.issues.map(i => i.id));
  if (ids.size !== graph.objects.length || reps.size !== graph.representations.length || issues.size !== graph.issues.length) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Duplicate Word evidence identity.');
  for (const object of graph.objects) {
    if (!object.locator || !object.route || !Array.isArray(object.childIds) || object.childIds.some(id => !ids.has(id)) ||
        object.representationIds.some(id => !reps.has(id)) || object.issueIds.some(id => !issues.has(id))) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Word graph contains a dangling evidence reference.');
  }
  for (const story of graph.stories) if (story.rootIds.some(id => !ids.has(id))) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Word story has a missing source object.');
  for (const representation of graph.representations) {
    if (representation.admission === 'accepted' && (representation.correctness === 'known-error' || representation.execution === 'failed')) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'A failed or known-error Word representation cannot be accepted.');
  }
}

export interface WordScan {
  graphArtifact: string;
  readingArtifact?: string;
  indexArtifact?: string;
  evidence?: { route: WordEvidenceRoute; identity: string; artifact: string };
  evidenceFailure?: { route: WordEvidenceRoute; error: unknown };
  metadataKnownLoss?: boolean;
  origin: string;
  retryNormalization?: boolean;
}

export interface WordScanTarget { registry: ResourceRegistry; state: ResourceState; reading: WordReadingRequest; evidence?: WordEvidenceRoute; headinglessLines?: number }

async function collectBinary(service: DocumentService, directory: string, manifestPath: string | undefined) {
  const manifest = JSON.parse((await readArtifact(directory, manifestPath, service.config.maxArtifactBytes)).toString()) as { schemaVersion: string; files: {path: string; bytes: number; sha256: string}[] };
  if (manifest.schemaVersion !== 'word-manifest-v1' || !Array.isArray(manifest.files)) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid Word artifact manifest.');
  const artifacts: Record<string, Buffer> = {};
  let total = 0;
  for (const file of manifest.files) {
    if (artifacts[file.path]) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Duplicate Word artifact.');
    const bytes = await readArtifact(directory, file.path, service.config.maxArtifactBytes);
    total += bytes.length;
    if (bytes.length !== file.bytes || hash(bytes) !== file.sha256) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Word artifact failed integrity verification.');
    if (total > service.config.maxArtifactBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Word artifact set exceeds its byte budget.');
    artifacts[file.path] = bytes;
  }
  if (!artifacts['word-graph.json']) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Word manifest omitted its graph.');
  const graph: unknown = JSON.parse(artifacts['word-graph.json'].toString());
  validateWordGraph(graph);
  delete artifacts['word-graph.json'];
  return { graph, artifacts };
}

async function publishBinaryAssets({ registry, state }: WordScanTarget, graph: WordGraph, artifacts: Record<string, Buffer>) {
  const published = new Map<string, string>();
  for (const representation of graph.representations) {
    const artifact = representation.artifact;
    if (!artifact || typeof artifact.path !== 'string') continue;
    const bytes = artifacts[artifact.path];
    if (!bytes || bytes.length !== artifact.bytes || hash(bytes) !== artifact.sha256) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Word representation asset was omitted or changed.');
    const original = artifact.path;
    const stored = published.get(original) ?? await registry.putBytes(state, bytes, 'png');
    representation.artifact = { ...artifact, path: stored };
    published.set(original, stored);
  }
  for (const object of graph.objects) {
    for (const key of ['image', 'preview']) {
      const artifact = object.attributes[key] as { path?: string } | undefined;
      if (artifact?.path && published.has(artifact.path)) {
        object.attributes = { ...object.attributes, [key]: { ...artifact, path: published.get(artifact.path)! } };
      }
    }
  }
}

export async function scanWord(service: DocumentService, target: WordScanTarget, args: ServiceArgs, originalBinary = false): Promise<WordScan> {
  const { registry, state } = target;
  const snapshot = await service.snapshot(args.source, args.format, args.signal);
  try {
    let normalized:Awaited<ReturnType<DocumentService['normalize']>>|null=null, failure:Record<string,unknown>|undefined;
    let fieldPreparation: {path:string;metadata:Record<string,unknown>;snapshot:SourceSnapshot}|undefined;
    let preparationFailure:Record<string,unknown>|undefined;
    if (args.format === 'doc' && !originalBinary) {
      try {
        const engine = await service.officeFiles.health('normalize', args.signal);
        if (state.recipe.normalizationGeneration !== undefined && engine.generation !== state.recipe.normalizationGeneration) {
          throw new DocumentError('DOCUMENT_BACKEND_CHANGED', 'The Office converter changed after the source was bound. Read it again.', { stage: 'normalize', retryable: true });
        }
        try { fieldPreparation = await prepareOriginalFields(service, snapshot, args.signal); }
        catch (caught) {
          aborted(args.signal);
          const error = caught as DocumentError;
          if (error.reason === MEMORY_EXHAUSTED || !normalizationFallback(error) && !['DOCUMENT_TOO_LARGE','DOCUMENT_TYPE_MISMATCH'].includes(error.code)) throw error;
          preparationFailure = { status: 'preparation-failed', originalSha256: snapshot.hash, code: error.code, message: error.message };
        }
        try { normalized = await service.normalize(fieldPreparation?.snapshot ?? snapshot, args.source, args.format, args.signal, engine); }
        catch (caught) {
          aborted(args.signal);
          const error = caught as DocumentError;
          if (!fieldPreparation?.metadata.changed || !normalizationFallback(error)) throw error;
          preparationFailure = { status: 'normalization-failed', originalSha256: snapshot.hash, code: error.code, message: error.message };
          fieldPreparation = undefined;
          normalized = await service.normalize(snapshot, args.source, args.format, args.signal, engine);
        }
      } catch (caught) {
        aborted(args.signal);
        const error = caught as DocumentError;
        if (error.reason === MEMORY_EXHAUSTED || !normalizationFallback(error)) throw error;
        failure = { code: error.code, message: error.message, stage: error.stage, details: error.details,
          retryable: /^DOCUMENT_(?:BACKEND_UNAVAILABLE|TIMEOUT|CONVERSION_FAILED|INVALID_OUTPUT|RENDER_FAILED|OPERATION_FAILED)$/.test(error.code) };
      }
    }
    const mismatch = () => new DocumentError('DOCUMENT_WORKER_PROTOCOL','Word source graph does not belong to its verified input snapshot.');
    let scan: WordScan;
    if (failure || originalBinary) {
      const result = await service.officeWorker.request('word_binary', { source: snapshot.file, format: 'doc', outputDir: snapshot.outputDir,
        ...(failure ? {failure} : {}), config: service.config }, { signal: args.signal, timeoutMs: service.config.totalTimeoutMs });
      const { graph, artifacts } = await collectBinary(service, snapshot.outputDir!, result.artifacts?.manifest);
      if (graph.source?.sha256 !== snapshot.hash || graph.source.originalSha256 !== snapshot.hash) throw mismatch();
      if (failure) graph.normalization = {execution:'blocked-or-failed',failure,fallback:'original-binary-static',mapping:'unknown'};
      await publishBinaryAssets(target, graph, artifacts);
      const retry = failure?.retryable === true && (failure.code !== 'DOCUMENT_BACKEND_UNAVAILABLE' || state.recipe.normalizationGeneration !== null);
      scan = { graphArtifact: await registry.putBytes(state, encodeWordGraphStore(graph, service.config.maxArtifactBytes), WORD_GRAPH_SUFFIX),
        origin: String(graph.source?.origin), ...(retry && { retryNormalization: true }) };
    } else {
      let normalization: Record<string, unknown> | undefined, converted: Buffer | undefined;
      if (normalized) {
        if (normalized.manifest.sourceSha256 !== (fieldPreparation?.snapshot.hash ?? snapshot.hash))
          throw new DocumentError('DOCUMENT_WORKER_PROTOCOL','Normalized Word provenance does not match the conversion input.');
        converted = await readArtifact(snapshot.directory,'normalized.docx',service.config.maxArtifactBytes);
        if (hash(converted) !== normalized.hash) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL','Normalized Word source identity changed.');
        normalization = {...normalized.manifest,sourceSha256:snapshot.hash,sourceArtifact:addressedName(converted,'docx'),
          ...(fieldPreparation ? {fieldPreparation:fieldPreparation.metadata} : preparationFailure ? {fieldPreparation:preparationFailure} : {})};
      }
      const legacy = normalized ? state.word?.legacyArtifact : undefined;
      if (normalized && !legacy) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'The inventory of the original document is not stored.');
      const evidenceRoute = service.wordReader.evidence ? target.evidence : undefined;
      const built = await service.wordReader.build({ source: normalized?.file ?? snapshot.file, outputDir: snapshot.outputDir!,
        origin: normalized ? 'normalized' : 'original', reading: target.reading,
        ...(evidenceRoute && { evidence: evidenceRoute }),
        ...(target.headinglessLines !== undefined && { headinglessLines: target.headinglessLines }),
        ...((evidenceRoute || state.word?.bodyIndex) && { skipReading: true }),
        ...(state.format === 'docx' && service.wordReader.body && state.word?.bodyIndex === undefined && { deferLargeBody: true }),
        ...(legacy && { original: { legacy: await registry.storedFile(state, legacy),
          ...(fieldPreparation && { preparation: fieldPreparation.metadata }) } }),
        ...(normalization && { normalization }) }, args.signal);
      if (built.sourceSha256 !== (normalized?.hash ?? snapshot.hash) || normalized && built.originalSha256 !== snapshot.hash) throw mismatch();
      if (converted) await registry.putBytes(state, converted, 'docx');
      const graphArtifact = await registry.putFile(state, snapshot.outputDir!, built.graph.file, built.graph.sha256, WORD_GRAPH_SUFFIX);
      scan = { graphArtifact, origin: normalized ? 'normalized' : 'original',
        ...(typeof built.metadataKnownLoss === 'boolean' && { metadataKnownLoss: built.metadataKnownLoss }),
        ...(built.reading && { readingArtifact: await registry.putFile(state, snapshot.outputDir!, built.reading.file, built.reading.sha256, 'json') }),
        ...(built.index && { indexArtifact: await registry.putFile(state, snapshot.outputDir!, built.index.file, built.index.sha256, 'json') }) };
      if (evidenceRoute) {
        try {
          if (built.evidenceError) throw built.evidenceError;
          if (built.evidence) scan.evidence = {
            route: evidenceRoute, identity: wordEvidenceIdentity(graphArtifact, evidenceRoute, target.reading),
            artifact: await publishWordEvidence(registry, state, snapshot.outputDir!, built.evidence, args.signal),
          };
        } catch (error) {
          aborted(args.signal);
          if (error instanceof DocumentError && error.code === 'FS_ABORTED') throw error;
          scan.evidenceFailure = { route: evidenceRoute, error };
        }
      }
    }
    aborted(args.signal);
    const current = await args.source.stat(args.signal);
    if (!current || current.version !== snapshot.version) throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Word source changed during inventory.');
    return scan;
  } finally { if (!service.officeWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true }); }
}

function normalizationFallback(error: DocumentError) {
  return /^DOCUMENT_(?:UNSUPPORTED_|BACKEND_UNAVAILABLE|CORRUPT|INVALID_FORMAT|INVALID_OUTPUT|RENDER_FAILED|CONVERSION_FAILED|TIMEOUT|OPERATION_FAILED)/.test(error.code ?? '');
}

async function prepareOriginalFields(service: DocumentService, snapshot: SourceSnapshot, signal?: AbortSignal) {
  const source=await open(snapshot.file,'r');
  const header=Buffer.alloc(8);
  try { await source.read(header,0,8,0); } finally { await source.close(); }
  if (!header.equals(Buffer.from('d0cf11e0a1b11ae1','hex'))) return undefined;
  const directory=join(snapshot.directory,'field-preparation');
  await mkdir(directory,{mode:0o700});
  const result=await service.officeWorker.request('word_prepare_doc',{source:snapshot.file,format:'doc',outputDir:directory,
    config:service.config,originalDocSha256:snapshot.hash},
    {signal,timeoutMs:service.config.totalTimeoutMs});
  const bytes=await readArtifact(directory,result.artifacts?.preparation,service.config.maxArtifactBytes);
  const {preparedPath:_preparedPath,normalizationPath:_normalizationPath,...metadata}=JSON.parse(bytes.toString()) as Record<string,unknown>;
  if (metadata.schema!=='doc-field-bookmarks-v1' || result.sourceSha256!==snapshot.hash || metadata.originalSha256!==snapshot.hash || metadata.changed!==result.modified
      || !['prepared','unavailable','not-needed'].includes(String(metadata.status))) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL','Original field preparation metadata does not match its source.');
  const path=join(directory,result.artifacts!.preparation!);
  if (!result.modified) return {path,metadata,snapshot};
  const prepared=await readArtifact(directory,result.artifacts?.source,service.config.maxInputBytes);
  if (metadata.status!=='prepared' || metadata.preparedSha256!==result.preparedSha256 || hash(prepared)!==result.preparedSha256)
    throw new DocumentError('DOCUMENT_WORKER_PROTOCOL','Original field preparation failed its source-copy integrity check.');
  return {path,metadata,snapshot:{...snapshot,file:join(directory,result.artifacts!.source!),hash:result.preparedSha256!}};
}
