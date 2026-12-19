import { rm } from 'node:fs/promises';
import type { DocumentService } from '../document-service.js';
import type { ResourceRegistry } from '../resource-registry.js';
import type { ResourceState } from '../resource-types.js';
import type { ServiceArgs } from '../service-types.js';
import type { WordEmbeddedDocumentInfo, WordEvidenceRoute, WordGraph } from './word-types.js';
import { readArtifact } from '../cache.js';
import { hash } from '../resource-registry.js';
import { DocumentError, aborted } from '../errors.js';
import { decodeWordGraphStore, WORD_GRAPH_FILE, WORD_GRAPH_SUFFIX } from './word-graph-store.js';
import { publishWordEvidence, wordEvidenceIdentity } from './word-evidence-output.js';
import type { WordReadingRequest } from './word-reader-types.js';

function validateWordGraph(value: unknown): asserts value is WordGraph {
  const graph = value as WordGraph;
  if (!graph || !Array.isArray(graph.objects) || !Array.isArray(graph.stories) || !Array.isArray(graph.representations) || !Array.isArray(graph.issues)) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid Word graph schema.');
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
}

export interface WordScanTarget {
  registry: ResourceRegistry;
  state: ResourceState;
  reading: WordReadingRequest;
  evidence?: WordEvidenceRoute;
  headinglessLines?: number;
  cacheGraph?: (artifact: string, graph: WordGraph, size: number) => void;
}

async function collectBinary(service: DocumentService, target: WordScanTarget, directory: string, manifestPath: string | undefined, expected: string) {
  const { registry, state } = target;
  const manifest = JSON.parse((await readArtifact(directory, manifestPath, service.config.maxArtifactBytes)).toString()) as { files: {path: string; bytes: number; sha256: string}[] };
  if (!manifest || !Array.isArray(manifest.files)) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid Word artifact manifest.');
  const files = new Map(manifest.files.map(file => [file.path, file]));
  if (files.size !== manifest.files.length) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Duplicate Word artifact.');
  let total = 0;
  for (const file of files.values()) {
    if (!Number.isSafeInteger(file.bytes) || file.bytes < 0 || !/^[a-f0-9]{64}$/u.test(file.sha256)) {
      throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid Word artifact identity.');
    }
    total += file.bytes;
    if (total > service.config.maxArtifactBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Word artifact set exceeds its byte budget.');
  }
  const file = files.get(WORD_GRAPH_FILE);
  if (!file) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Word manifest omitted its graph.');
  const bytes = await readArtifact(directory, file.path, service.config.maxArtifactBytes);
  if (bytes.length !== file.bytes || hash(bytes) !== file.sha256) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Word graph failed integrity verification.');
  const graph = decodeWordGraphStore(bytes);
  validateWordGraph(graph);
  if (graph.source?.origin !== 'original-binary' || graph.source.format !== 'doc'
      || graph.source.sha256 !== expected || graph.source.originalSha256 !== expected) {
    throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Binary Word graph does not belong to the input snapshot.');
  }
  // The worker uses the same digest-addressed names as the registry.
  // Verify all references before accepting its graph store byte-for-byte.
  const published = new Set<string>();
  const publish = async (name: string, digest: unknown, size: unknown, extension: 'bin' | 'png') => {
    const media = files.get(name);
    if (!media || media.sha256 !== digest || media.bytes !== size || name !== media.sha256 + '.' + extension) {
      throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Word representation asset was omitted or changed.');
    }
    if (published.has(name)) return;
    const value = await readArtifact(directory, name, service.config.maxArtifactBytes);
    if (value.length !== media.bytes || hash(value) !== media.sha256) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Word asset failed integrity verification.');
    await registry.putBytes(state, value, extension);
    published.add(name);
  };
  for (const rep of graph.representations) {
    const image = rep.artifact;
    if (!image) continue;
    const source = image.source as { part?: string } | undefined;
    if (source?.part) await publish(source.part, image.sourceSha256, image.sourceBytes, 'bin');
    else if (typeof image.path === 'string') await publish(image.path, image.sha256, image.bytes, 'png');
  }
  for (const object of graph.objects) {
    const child = object.attributes.embeddedDocument as WordEmbeddedDocumentInfo | undefined;
    if (child) await publish(child.sha256 + '.bin', child.sha256, child.bytes, 'bin');
  }
  if (published.size !== files.size - 1) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Word manifest contains unbound assets.');
  for (const object of graph.objects) for (const key of ['image', 'preview']) {
    const artifact = object.attributes[key] as { path?: string } | undefined;
    if (artifact?.path && !published.has(artifact.path)) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Word preview is not bound to a verified asset.');
  }
  return { graph, bytes };
}

export async function scanWord(service: DocumentService, target: WordScanTarget, args: ServiceArgs): Promise<WordScan> {
  const { registry, state } = target;
  const snapshot = await service.snapshot(args.source, args.format, args.signal);
  try {
    const mismatch = () => new DocumentError('DOCUMENT_WORKER_PROTOCOL','Word source graph does not belong to its verified input snapshot.');
    let scan: WordScan;
    let binary: Awaited<ReturnType<typeof collectBinary>> | undefined;
    if (args.format === 'doc') {
      const result = await service.officeWorker.request('word_binary', { source: snapshot.file, format: 'doc', outputDir: snapshot.outputDir,
        embeddedDepth: state.source?.embedding?.depth ?? 0, config: service.config }, { signal: args.signal, timeoutMs: service.config.totalTimeoutMs });
      binary = await collectBinary(service, target, snapshot.outputDir!, result.artifacts?.manifest, snapshot.hash);
      scan = { graphArtifact: await registry.putBytes(state, binary.bytes, WORD_GRAPH_SUFFIX),
        origin: 'original-binary' };
    } else {
      const evidenceRoute = service.wordReader.evidence ? target.evidence : undefined;
      const built = await service.wordReader.build({ source: snapshot.file, outputDir: snapshot.outputDir!,
        origin: 'original', reading: target.reading,
        ...(evidenceRoute && { evidence: evidenceRoute }),
        ...(target.headinglessLines !== undefined && { headinglessLines: target.headinglessLines }),
        ...((evidenceRoute || state.word?.bodyIndex) && { skipReading: true }),
        ...(service.wordReader.body && state.word?.bodyIndex === undefined && { deferLargeBody: true }) }, args.signal);
      if (built.sourceSha256 !== snapshot.hash) throw mismatch();
      const graphArtifact = await registry.putFile(state, snapshot.outputDir!, built.graph.file, built.graph.sha256, WORD_GRAPH_SUFFIX);
      scan = { graphArtifact, origin: 'original',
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
    if (binary) target.cacheGraph?.(scan.graphArtifact, binary.graph, binary.bytes.length);
    return scan;
  } finally { if (!service.officeWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true }); }
}
